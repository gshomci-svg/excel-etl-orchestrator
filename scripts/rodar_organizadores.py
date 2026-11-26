"""
Olha os arquivos da pasta .temp e roda o organizador de cada país:
  - arquivo começando com "brasil"    -> organizador_brasil_temp.py
  - arquivo começando com "argentina" -> organizador_argentina_temp.py

Cada organizador roda UMA vez (se houver ao menos um arquivo daquele país),
em um processo separado, usando o mesmo Python/.venv deste script.

Depois:
  - atualizar_normalizacao.py -> atualiza (Power Query) os Excel da 1.Normalização no Excel
  - pipeline_normalizacao.py  -> gera os relatórios (HTML + PDF na .aux)
"""
from datetime import datetime
from pathlib import Path
import getpass
import os
import subprocess
import sys
import unicodedata

# ===================== CONFIGURAÇÃO =====================
# Pasta dos scripts e pasta Importações: se os scripts estiverem em Importações\.scripts,
# a base é a pasta de cima; se estiverem soltos em Importações, é a própria pasta.
PASTA_SCRIPTS = Path(__file__).resolve().parent
PASTA_BASE = PASTA_SCRIPTS.parent if PASTA_SCRIPTS.name.lower() in (".scripts", "scripts") else PASTA_SCRIPTS
if os.environ.get("IMPORTACOES_BASE"):          # permite apontar para outra pasta (ex.: dados de demonstração)
    PASTA_BASE = Path(os.environ["IMPORTACOES_BASE"]).resolve()
PASTA_TEMP = PASTA_BASE / ".temp"                  # ajuste se a pasta temp for outra
ORGANIZADORES = {                                  # prefixo do arquivo -> script
    "brasil": PASTA_SCRIPTS / "organizador_brasil_temp.py",
    "argentina": PASTA_SCRIPTS / "organizador_argentina_temp.py",
}
ATUALIZAR_NORMALIZACAO = True                      # False = não atualiza os Excel da 1.Normalização
MODO_DEMO = os.environ.get("IMPORTACOES_DEMO") == "1"   # simula a etapa do Excel (sem Power Query/SharePoint)
SCRIPT_ATUALIZACAO = PASTA_SCRIPTS / "atualizar_normalizacao.py"
GERAR_RELATORIO = True                             # False = só organiza, sem gerar relatório
SCRIPT_RELATORIO = PASTA_SCRIPTS / "pipeline_normalizacao.py"
PASTA_LOGS = PASTA_BASE / ".aux" / "logs"         # um .txt por execução
# ========================================================


class _Tee:
    """Escreve na tela e no arquivo de log ao mesmo tempo."""
    def __init__(self, tela, arquivo):
        self.tela, self.arquivo = tela, arquivo

    def write(self, texto):
        self.tela.write(texto)
        self.arquivo.write(texto)
        self.arquivo.flush()

    def flush(self):
        self.tela.flush()
        self.arquivo.flush()


# Log desta execução + backup da última execução (para o "Desfazer")
PASTA_LOGS.mkdir(parents=True, exist_ok=True)
LOG = PASTA_LOGS / f"{datetime.now():%Y-%m-%d_%H-%M-%S}_{getpass.getuser()}.txt"
_tela = sys.stdout
_arq_log = open(LOG, "w", encoding="utf-8")
sys.stdout = _Tee(_tela, _arq_log)
sys.path.insert(0, str(PASTA_SCRIPTS))
print(f"{'=' * 15} Preparando o backup da execução {'=' * 15}")
try:
    from backup_execucao import iniciar_execucao, PASTA_BACKUP
    iniciar_execucao(LOG)
    _backup_ok = True
except Exception as e:
    _backup_ok = False
    print(f"  ! Backup desta execução não foi iniciado ({e}). O 'Desfazer' não estará disponível.")
print(f"Execução: {datetime.now():%d/%m/%Y %H:%M:%S} · usuário {getpass.getuser()}")
print(f"Log: {LOG}")
if _backup_ok:
    print(f"Backup da execução: {PASTA_BACKUP} (backup anterior substituído)")


def normaliza(txt: str) -> str:
    """minúsculas, sem acento e sem espaços nas pontas (Brasil = brasil = BRASIL)."""
    txt = unicodedata.normalize("NFKD", txt.strip().lower())
    return "".join(c for c in txt if not unicodedata.combining(c))


def rodar_script(script: Path) -> int:
    """Roda um .py em processo separado e mostra a saída AQUI (inclusive no Jupyter), linha a linha."""
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    proc = subprocess.Popen([sys.executable, str(script)], cwd=PASTA_BASE, env=env,
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            text=True, encoding="utf-8", errors="replace")
    for linha in proc.stdout:
        print(linha, end="", flush=True)
    return proc.wait()


# 1) Agrupa os arquivos da .temp pelo prefixo do nome
arquivos = [a for a in PASTA_TEMP.iterdir() if a.is_file() and not a.name.startswith("~$")] \
    if PASTA_TEMP.exists() else []
por_pais = {pais: [] for pais in ORGANIZADORES}
sem_dono = []
for arq in arquivos:
    nome = normaliza(arq.name)
    pais = next((p for p in ORGANIZADORES if nome.startswith(p)), None)
    (por_pais[pais] if pais else sem_dono).append(arq.name)

print(f"Pasta temp: {PASTA_TEMP} (existe: {PASTA_TEMP.exists()}) | arquivos: {len(arquivos)}")
for pais, lista in por_pais.items():
    print(f"  {pais}: {len(lista)} arquivo(s)")
if sem_dono:
    print(f"  ! sem país reconhecido (não processados): {sem_dono}")

# 2) Roda o organizador de cada país que tem arquivos
status = {}
for pais, lista in por_pais.items():
    if not lista:
        continue
    script = ORGANIZADORES[pais]
    print(f"\n{'=' * 15} Rodando {script.name} ({len(lista)} arquivo(s)) {'=' * 15}")
    if not script.exists():
        print(f"  ! {script} não encontrado — {pais} foi pulado.")
        status[pais] = "script não encontrado"
        continue
    rc = rodar_script(script)
    status[pais] = "ok" if rc == 0 else f"ERRO (código {rc})"

# 3) Atualiza os Excel da 1.Normalização (Power Query), para puxarem os dados novos das pastas de ano
if ATUALIZAR_NORMALIZACAO and MODO_DEMO:
    print(f"\n{'=' * 15} Atualizando 1.Normalização (modo demonstração) {'=' * 15}")
    print("Modo demonstração: a atualização via Excel/Power Query é simulada "
          "(os arquivos da 1.Normalização de exemplo já vêm prontos).")
    status["1.Normalização"] = "ok"
elif ATUALIZAR_NORMALIZACAO:
    print(f"\n{'=' * 15} Atualizando 1.Normalização ({SCRIPT_ATUALIZACAO.name}) {'=' * 15}")
    if not SCRIPT_ATUALIZACAO.exists():
        print(f"  ! {SCRIPT_ATUALIZACAO} não encontrado — 1.Normalização não atualizada.")
        status["1.Normalização"] = "script não encontrado"
    else:
        rc = rodar_script(SCRIPT_ATUALIZACAO)
        status["1.Normalização"] = "ok" if rc == 0 else f"ERRO (código {rc})"

# 4) Gera os relatórios (Brasil e Argentina) no final — SÓ se a 1.Normalização foi atualizada
normalizacao_ok = (not ATUALIZAR_NORMALIZACAO) or status.get("1.Normalização") == "ok"
if GERAR_RELATORIO and not normalizacao_ok:
    print(f"\n  ! Relatórios NÃO gerados: a atualização da 1.Normalização não terminou com sucesso "
          f"({status.get('1.Normalização')}). Corrija e rode de novo.")
    status["relatório"] = "não gerado (1.Normalização não atualizada)"
elif GERAR_RELATORIO:
    print(f"\n{'=' * 15} Gerando relatórios ({SCRIPT_RELATORIO.name}) {'=' * 15}")
    if not SCRIPT_RELATORIO.exists():
        print(f"  ! {SCRIPT_RELATORIO} não encontrado — relatórios não gerados.")
        status["relatório"] = "script não encontrado"
    else:
        rc = rodar_script(SCRIPT_RELATORIO)
        status["relatório"] = "ok" if rc == 0 else f"ERRO (código {rc})"

print("\nResumo:", status or "nenhum arquivo para processar")
print(f"Log salvo em: {LOG}")
sys.stdout = _tela
_arq_log.close()
if any(v != "ok" for v in status.values()):
    sys.exit(1)                                    # alguma etapa não terminou bem (o painel mostra em vermelho)
