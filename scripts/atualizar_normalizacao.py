"""
Atualiza (Power Query / conexões) os Excel da pasta 1.Normalização de cada país,
usando o próprio Microsoft Excel instalado no computador — equivale a abrir o arquivo,
clicar em Dados > Atualizar Tudo, esperar terminar, salvar e fechar.

Só atualiza os arquivos cujo nome é igual ao da pasta do NCM:
    <País>\\1.Normalização\\<NCM>\\<NCM>.xlsx

ANTES de atualizar, espera o OneDrive terminar de sincronizar os arquivos das pastas de ano
(<País>\\<ano>\\...), porque o Power Query lê esses dados pelo SharePoint. O estado de
sincronização é lido localmente no Windows (o mesmo da coluna "Status" do Explorador),
sem conectar ao SharePoint.

Requer: Windows + Excel instalado + pacote pywin32  (pip install pywin32)
"""
import os
from pathlib import Path
import time
import unicodedata

# Backup da última execução (permite "Desfazer última execução" no painel)
try:
    from backup_execucao import proteger
except Exception:                       # sem o módulo, segue sem backup
    def proteger(caminho):
        pass

# ===================== CONFIGURAÇÃO =====================
# Pasta dos scripts e pasta Importações: se os scripts estiverem em Importações\.scripts,
# a base é a pasta de cima; se estiverem soltos em Importações, é a própria pasta.
PASTA_SCRIPTS = Path(__file__).resolve().parent
PASTA_BASE = PASTA_SCRIPTS.parent if PASTA_SCRIPTS.name.lower() in (".scripts", "scripts") else PASTA_SCRIPTS
if os.environ.get("IMPORTACOES_BASE"):          # permite apontar para outra pasta (ex.: dados de demonstração)
    PASTA_BASE = Path(os.environ["IMPORTACOES_BASE"]).resolve()
PAISES = ["Brasil", "Argentina"]
SUBPASTA = "1.Normalização"

ESPERAR_SINCRONIZACAO = True      # espera o OneDrive subir os arquivos das pastas de ano
INTERVALO_VERIFICACAO = 20        # segundos entre uma verificação e outra
TEMPO_MAXIMO_ESPERA = 20 * 60     # desiste após 20 min (e NÃO atualiza, para não gravar dado velho)
MARGEM_APOS_SINCRONIZAR = 60      # segundos extras para o SharePoint disponibilizar os arquivos
# ========================================================


# ---------- Estado de sincronização do OneDrive (Windows Cloud Files API, local) ----------
_cf = None


def _carregar_cfapi():
    """Carrega as funções do Windows que informam o estado de sincronização (cldapi.dll)."""
    global _cf
    if _cf is not None:
        return _cf
    import ctypes
    from ctypes import wintypes

    class BasicInfo(ctypes.Structure):          # CF_PLACEHOLDER_BASIC_INFO
        _fields_ = [("PinState", ctypes.c_int), ("InSyncState", ctypes.c_int),
                    ("FileId", ctypes.c_longlong), ("SyncRootFileId", ctypes.c_longlong),
                    ("FileIdentityLength", ctypes.c_ulong), ("FileIdentity", ctypes.c_byte * 4096)]

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    cld = ctypes.WinDLL("cldapi.dll")
    cld.CfGetPlaceholderInfo.restype = ctypes.c_long
    cld.CfGetPlaceholderInfo.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p,
                                         wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]
    _cf = (ctypes, wintypes, k32, cld, BasicInfo)
    return _cf


def estado_sincronizacao(caminho: Path) -> str:
    """'sincronizado' | 'pendente' | 'fora do onedrive' | 'desconhecido'.

    Só lê atributos (FILE_READ_ATTRIBUTES): não baixa nem abre o conteúdo do arquivo.
    """
    try:
        ctypes, wintypes, k32, cld, BasicInfo = _carregar_cfapi()
    except Exception:
        return "desconhecido"                       # não é Windows ou API indisponível
    FILE_READ_ATTRIBUTES, SHARE_ALL, OPEN_EXISTING, BACKUP_SEMANTICS = 0x80, 0x7, 3, 0x02000000
    h = k32.CreateFileW(str(caminho), FILE_READ_ATTRIBUTES, SHARE_ALL, None,
                        OPEN_EXISTING, BACKUP_SEMANTICS, None)
    if h in (None, wintypes.HANDLE(-1).value):
        return "desconhecido"
    try:
        info, devolvido = BasicInfo(), wintypes.DWORD(0)
        hr = cld.CfGetPlaceholderInfo(h, 0, ctypes.byref(info), ctypes.sizeof(info), ctypes.byref(devolvido))
        hr &= 0xFFFFFFFF
        if hr in (0, 0x800700EA):                   # S_OK ou "mais dados" (cabeçalho já lido)
            return "sincronizado" if info.InSyncState == 1 else "pendente"
        if hr == 0x80070178:                        # ERROR_NOT_A_CLOUD_FILE: ainda não virou arquivo do OneDrive
            return "fora do onedrive"
        return "desconhecido"
    finally:
        k32.CloseHandle(h)


def arquivos_das_pastas_de_ano(pais: str) -> list[Path]:
    """Excel em <País>\\<ano>\\... (pastas com nome de 4 dígitos), ignorando a 1.Normalização."""
    raiz = PASTA_BASE / pais
    if not raiz.exists():
        return []
    anos = [p for p in raiz.iterdir() if p.is_dir() and p.name.isdigit() and len(p.name) == 4]
    return sorted(a for ano in anos for a in ano.rglob("*.xls*") if not a.name.startswith("~$"))


def esperar_sincronizacao() -> bool:
    """Espera todos os arquivos das pastas de ano ficarem sincronizados. True = pode atualizar."""
    arquivos = [a for pais in PAISES for a in arquivos_das_pastas_de_ano(pais)]
    if not arquivos:
        print("Nenhum arquivo nas pastas de ano — nada a esperar.")
        return True

    inicio = time.time()
    while True:
        estados = {a: estado_sincronizacao(a) for a in arquivos}
        contagem = {}
        for e in estados.values():
            contagem[e] = contagem.get(e, 0) + 1

        if contagem.get("desconhecido", 0) == len(arquivos):
            print("  ! Não foi possível ler o estado de sincronização (Windows/OneDrive). "
                  "Seguindo sem esperar.")
            return True
        if contagem.get("fora do onedrive", 0) == len(arquivos):
            print("  ! Nenhum arquivo das pastas de ano está no OneDrive — seguindo sem esperar.")
            return True

        faltando = [a for a, e in estados.items() if e in ("pendente", "fora do onedrive")]
        decorrido = time.time() - inicio
        if not faltando:
            print(f"Sincronização OK: {len(arquivos)} arquivo(s) sincronizados "
                  f"({decorrido:.0f}s). Aguardando {MARGEM_APOS_SINCRONIZAR}s de margem...")
            time.sleep(MARGEM_APOS_SINCRONIZAR)
            return True
        if decorrido > TEMPO_MAXIMO_ESPERA:
            print(f"  ! Tempo máximo de espera atingido: {len(faltando)} arquivo(s) ainda não "
                  f"sincronizados. A 1.Normalização NÃO foi atualizada. Exemplos:")
            for a in faltando[:10]:
                print(f"      - {a.relative_to(PASTA_BASE)}")
            return False
        print(f"Aguardando OneDrive: {len(faltando)} de {len(arquivos)} arquivo(s) ainda sincronizando "
              f"({decorrido:.0f}s)...")
        time.sleep(INTERVALO_VERIFICACAO)


def normaliza(txt: str) -> str:
    txt = unicodedata.normalize("NFKD", txt.strip().lower())
    return "".join(c for c in txt if not unicodedata.combining(c))


def listar_arquivos(pais: str) -> list[Path]:
    raiz = PASTA_BASE / pais / SUBPASTA
    if not raiz.exists():
        print(f"  ! {raiz} não encontrada — {pais} foi pulado.")
        return []
    return sorted(
        a for a in raiz.rglob("*.xls*")
        if not a.name.startswith("~$") and normaliza(a.stem) == normaliza(a.parent.name)
    )


def desligar_atualizacao_em_segundo_plano(wb):
    """Força as conexões a atualizarem 'em primeiro plano', para o Excel só seguir quando terminar."""
    for conn in wb.Connections:
        for tipo in ("OLEDBConnection", "ODBCConnection"):
            try:
                getattr(conn, tipo).BackgroundQuery = False
            except Exception:
                pass


# Códigos do Excel "ocupado": RPC_E_CALL_REJECTED e RPC_E_SERVERCALL_RETRYLATER
_EXCEL_OCUPADO = {-2147418111, -2147417846}


def com(func, *args, tentativas: int = 120, espera: float = 0.5, **kwargs):
    """Chama um comando do Excel repetindo enquanto ele responder 'ocupado' (até ~60 s)."""
    import pywintypes
    for n in range(tentativas):
        try:
            return func(*args, **kwargs)
        except pywintypes.com_error as e:
            if e.args and e.args[0] in _EXCEL_OCUPADO and n < tentativas - 1:
                time.sleep(espera)
                continue
            raise


def esperar_excel_livre(excel, limite: float = 300):
    """Espera o Excel terminar o que estiver fazendo (Ready = True), até `limite` segundos."""
    inicio = time.time()
    while time.time() - inicio < limite:
        try:
            if excel.Ready:
                return True
        except Exception:
            pass
        time.sleep(0.5)
    return False


def fechar_excel(excel):
    """Fecha a instância do Excel criada pelo script; se ela não responder, encerra só esse processo."""
    pid = None
    try:
        import win32process
        pid = win32process.GetWindowThreadProcessId(excel.Hwnd)[1]
    except Exception:
        pass
    try:
        esperar_excel_livre(excel, limite=60)
        com(excel.Quit)
        return
    except Exception as e:
        print(f"  ! O Excel não fechou normalmente ({e}).")
    if pid:
        try:
            import subprocess
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
            print(f"  ! Instância do Excel usada pelo script (PID {pid}) foi encerrada.")
        except Exception:
            pass


def arquivo_em_uso(arq: Path) -> bool:
    """True se o arquivo está aberto/travado por outro programa (ex.: alguém com ele aberto no Excel)."""
    try:
        with open(arq, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def copiar_com_tentativas(origem: Path, destino: Path, tentativas: int = 10, espera: float = 3):
    """Copia o conteúdo; se o OneDrive estiver segurando o arquivo, tenta de novo algumas vezes."""
    import shutil
    ultimo = None
    for _ in range(tentativas):
        try:
            shutil.copyfile(origem, destino)
            return
        except (PermissionError, OSError) as e:
            ultimo = e
            time.sleep(espera)
    raise RuntimeError(f"não foi possível copiar {origem.name} ({ultimo})")


def atualizar_copia_local(excel, arq: Path) -> None:
    """Copia o arquivo para uma pasta temporária local, atualiza lá no Excel e devolve o conteúdo.

    O Excel nunca abre nem salva direto na pasta do OneDrive (evita 'Documento não salvo'
    e 'não pode acessar o arquivo'). O original recebe o conteúdo por cópia, então continua
    sendo o mesmo arquivo para o OneDrive/SharePoint (histórico de versões preservado).
    """
    import shutil
    import tempfile
    pasta_tmp = Path(tempfile.mkdtemp(prefix="normalizacao_"))
    tmp = pasta_tmp / arq.name
    wb = None
    try:
        copiar_com_tentativas(arq, tmp)                       # baixa o arquivo se estiver só online
        wb = com(excel.Workbooks.Open, str(tmp), UpdateLinks=0, ReadOnly=False)
        desligar_atualizacao_em_segundo_plano(wb)
        com(wb.RefreshAll)
        com(excel.CalculateUntilAsyncQueriesDone)
        esperar_excel_livre(excel)
        com(wb.Save)
        esperar_excel_livre(excel, limite=60)
        com(wb.Close, SaveChanges=False)
        wb = None
        proteger(arq)                                         # guarda a versão anterior (desfazer)
        copiar_com_tentativas(tmp, arq)                       # grava o resultado no original
        shutil.rmtree(pasta_tmp, ignore_errors=True)
    except Exception:
        if wb is not None:
            try:
                com(wb.Close, SaveChanges=False)
            except Exception:
                pass
        if tmp.exists():
            print(f"      (a cópia de trabalho ficou em {tmp})")
        raise


def atualizar_todos():
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError:
        raise SystemExit("Pacote pywin32 não instalado. Rode:  pip install pywin32")

    if ESPERAR_SINCRONIZACAO:
        print("Verificando a sincronização do OneDrive nas pastas de ano...")
        if not esperar_sincronizacao():
            return {"erro": "sincronização não concluída"}

    arquivos = {pais: listar_arquivos(pais) for pais in PAISES}
    total = sum(len(v) for v in arquivos.values())
    print(f"{total} arquivo(s) para atualizar: " +
          ", ".join(f"{p}: {len(v)}" for p, v in arquivos.items()))
    if not total:
        return {}

    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")     # instância separada, não mexe no Excel aberto
    for prop, valor in (("Visible", False), ("DisplayAlerts", False),
                        ("AskToUpdateLinks", False), ("ScreenUpdating", False)):
        try:
            com(setattr, excel, prop, valor)
        except Exception:
            pass

    status = {"ok": 0, "erro": 0, "em uso": 0}
    try:
        for pais, lista in arquivos.items():
            if not lista:
                continue
            print(f"\n{'=' * 15} {pais.upper()} {'=' * 15}")
            for i, arq in enumerate(lista, 1):
                inicio = time.time()
                if arquivo_em_uso(arq):
                    print(f"  [{i}/{len(lista)}] {arq.name}: EM USO (aberto em outro programa) — pulado")
                    status["em uso"] += 1
                    continue
                try:
                    atualizar_copia_local(excel, arq)
                    print(f"  [{i}/{len(lista)}] {arq.name}: atualizado ({time.time() - inicio:.0f}s)")
                    status["ok"] += 1
                except Exception as e:
                    print(f"  [{i}/{len(lista)}] {arq.name}: ERRO — {e}")
                    status["erro"] += 1
    finally:
        fechar_excel(excel)
        del excel
        pythoncom.CoUninitialize()

    print(f"\nAtualização concluída: {status}")
    return status


def checar_sincronizacao():
    """Só mostra o estado de sincronização das pastas de ano, sem atualizar nada."""
    for pais in PAISES:
        arquivos = arquivos_das_pastas_de_ano(pais)
        contagem = {}
        for a in arquivos:
            e = estado_sincronizacao(a)
            contagem[e] = contagem.get(e, 0) + 1
        print(f"{pais}: {len(arquivos)} arquivo(s) -> {contagem or '-'}")


if __name__ == "__main__":
    import sys
    if "--checar" in sys.argv:
        checar_sincronizacao()
        raise SystemExit(0)
    resultado = atualizar_todos()
    if resultado.get("erro"):
        raise SystemExit(1)
