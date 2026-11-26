"""
Backup da ÚLTIMA execução e "Desfazer última execução".

- Antes de um script alterar um arquivo, `proteger(caminho)` guarda uma cópia dele em
  Importações\\.backup\\ultima_execucao\\arquivos\\... (só na primeira vez em cada execução).
- Se o arquivo ainda não existia, ele é registrado como "criado" (o desfazer o apaga).
- Tudo é anotado em manifesto.jsonl, linha a linha (vale mesmo se a execução for interrompida).
- Cada nova execução APAGA o backup anterior: só a última execução pode ser desfeita.
  Versões mais antigas: histórico de versões do SharePoint.

Desfazer pela linha de comando:
    python backup_execucao.py --desfazer
"""
import getpass
import json
import os
import platform
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

PASTA_SCRIPTS = Path(__file__).resolve().parent
PASTA_BASE = PASTA_SCRIPTS.parent if PASTA_SCRIPTS.name.lower() in (".scripts", "scripts") else PASTA_SCRIPTS
if os.environ.get("IMPORTACOES_BASE"):          # permite apontar para outra pasta (ex.: dados de demonstração)
    PASTA_BASE = Path(os.environ["IMPORTACOES_BASE"]).resolve()
PASTA_BACKUP = PASTA_BASE / ".backup" / "ultima_execucao"
MANIFESTO = PASTA_BACKUP / "manifesto.jsonl"
META = PASTA_BACKUP / "execucao.json"
DESFEITO = PASTA_BACKUP / "desfeito.json"

_registrados: set[str] = set()


# ---------------------------------------------------------------- início da execução
def iniciar_execucao(log: Path | None = None) -> str:
    """Apaga o backup anterior e abre o da execução atual. Devolve o id da execução."""
    if PASTA_BACKUP.exists():
        shutil.rmtree(PASTA_BACKUP, ignore_errors=True)
    (PASTA_BACKUP / "arquivos").mkdir(parents=True, exist_ok=True)
    exec_id = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    META.write_text(json.dumps({
        "id": exec_id,
        "inicio": datetime.now().isoformat(timespec="seconds"),
        "usuario": getpass.getuser(),
        "computador": platform.node(),
        "log": str(log) if log else None,
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    os.environ["EXECUCAO_ID"] = exec_id          # os scripts filhos herdam
    _registrados.clear()
    return exec_id


def _garantir_execucao():
    """Script rodado sozinho (fora do rodar_organizadores) vira a sua própria execução."""
    if not os.environ.get("EXECUCAO_ID") or not META.exists():
        iniciar_execucao()
        return
    if not _registrados and MANIFESTO.exists():  # retomando em outro processo da mesma execução
        for linha in MANIFESTO.read_text(encoding="utf-8").splitlines():
            try:
                _registrados.add(json.loads(linha)["caminho"])
            except Exception:
                pass


# ---------------------------------------------------------------- proteção antes de gravar
def proteger(caminho) -> None:
    """Chamar ANTES de criar ou alterar `caminho`. Nunca interrompe o script se falhar."""
    try:
        _garantir_execucao()
        caminho = Path(caminho).resolve()
        rel = os.path.relpath(caminho, PASTA_BASE)
        if rel in _registrados:
            return
        if caminho.exists():
            destino = PASTA_BACKUP / "arquivos" / rel
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(caminho, destino)
            acao = "alterado"
        else:
            acao = "criado"
        with open(MANIFESTO, "a", encoding="utf-8") as f:
            f.write(json.dumps({"caminho": rel, "acao": acao,
                                "quando": datetime.now().isoformat(timespec="seconds")},
                               ensure_ascii=False) + "\n")
        _registrados.add(rel)
    except Exception as e:
        print(f"   (aviso: backup de {caminho} não foi feito: {e})")


# ---------------------------------------------------------------- consulta e desfazer
def resumo_ultima_execucao() -> dict | None:
    """Dados da última execução que ainda pode ser desfeita (ou None)."""
    if not META.exists() or DESFEITO.exists():
        return None
    meta = json.loads(META.read_text(encoding="utf-8"))
    itens = _ler_manifesto()
    meta["alterados"] = sum(1 for i in itens if i["acao"] == "alterado")
    meta["criados"] = sum(1 for i in itens if i["acao"] == "criado")
    return meta


def _ler_manifesto() -> list[dict]:
    if not MANIFESTO.exists():
        return []
    itens = []
    for linha in MANIFESTO.read_text(encoding="utf-8").splitlines():
        try:
            itens.append(json.loads(linha))
        except Exception:
            pass
    return itens


def _copiar(origem: Path, destino: Path, tentativas: int = 10):
    for n in range(tentativas):
        try:
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(origem, destino)
            return
        except PermissionError:
            if n == tentativas - 1:
                raise
            time.sleep(3)


def _remover_pastas_vazias(pasta: Path):
    """Remove pastas que ficaram vazias, subindo até a pasta do país (nunca a Importações)."""
    while pasta != PASTA_BASE and PASTA_BASE in pasta.parents and pasta.parent != PASTA_BASE:
        try:
            pasta.rmdir()                       # só funciona se estiver vazia
        except OSError:
            return
        pasta = pasta.parent


def desfazer_ultima_execucao() -> dict:
    """Restaura os arquivos alterados e apaga os criados na última execução."""
    meta = resumo_ultima_execucao()
    if not meta:
        print("Não há execução para desfazer (nenhum backup, ou ela já foi desfeita).")
        return {"restaurados": 0, "apagados": 0, "erros": 0}

    print(f"Desfazendo a execução de {meta['inicio']} (usuário {meta['usuario']})...")
    st = {"restaurados": 0, "apagados": 0, "erros": 0}
    for item in reversed(_ler_manifesto()):
        alvo = PASTA_BASE / item["caminho"]
        try:
            if item["acao"] == "alterado":
                _copiar(PASTA_BACKUP / "arquivos" / item["caminho"], alvo)
                print(f"   -> Restaurado: {item['caminho']}")
                st["restaurados"] += 1
            else:
                if alvo.exists():
                    alvo.unlink()
                    print(f"   -> Apagado (criado pela execução): {item['caminho']}")
                    st["apagados"] += 1
                _remover_pastas_vazias(alvo.parent)
        except Exception as e:
            print(f"   -> ERRO em {item['caminho']}: {e}")
            st["erros"] += 1

    if st["erros"] == 0:
        DESFEITO.write_text(json.dumps({"quando": datetime.now().isoformat(timespec="seconds"),
                                        "usuario": getpass.getuser(), **st},
                                       ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\nDesfazer concluído: {st}")
    return st


if __name__ == "__main__":
    if "--desfazer" in sys.argv:
        pasta_logs = PASTA_BASE / ".aux" / "logs"
        pasta_logs.mkdir(parents=True, exist_ok=True)
        log = pasta_logs / f"{datetime.now():%Y-%m-%d_%H-%M-%S}_{getpass.getuser()}_desfazer.txt"
        with open(log, "w", encoding="utf-8") as arq:
            tela = sys.stdout

            class _Tee:
                def write(self, t):
                    tela.write(t); arq.write(t); arq.flush()

                def flush(self):
                    tela.flush(); arq.flush()
            sys.stdout = _Tee()
            print(f"{'=' * 15} Restaurando o backup da última execução {'=' * 15}")
            r = desfazer_ultima_execucao()
            print(f"Log salvo em: {log}")
            sys.stdout = tela
        sys.exit(1 if r["erros"] else 0)
    info = resumo_ultima_execucao()
    print(info or "Nenhuma execução para desfazer.")
