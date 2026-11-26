"""Configuração comum dos testes: dados fictícios numa pasta temporária, nunca dados reais."""
import os
import subprocess
import sys
from pathlib import Path

import pytest

RAIZ = Path(__file__).resolve().parents[1]
SCRIPTS = RAIZ / "scripts"
sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(RAIZ / "exemplos"))


@pytest.fixture
def demo(tmp_path):
    """Cria a estrutura de pastas com dados fictícios e devolve o caminho."""
    import gerar_dados_exemplo
    base = tmp_path / "Importacoes"
    gerar_dados_exemplo.main(base)
    return base


def rodar(script: str, base: Path, *args, demo_mode=True) -> subprocess.CompletedProcess:
    """Roda um script do projeto apontando para a pasta `base` (como o painel faz)."""
    env = dict(os.environ, IMPORTACOES_BASE=str(base), PYTHONIOENCODING="utf-8")
    env.pop("EXECUCAO_ID", None)
    if demo_mode:
        env["IMPORTACOES_DEMO"] = "1"
    return subprocess.run([sys.executable, str(SCRIPTS / script), *args], env=env,
                          capture_output=True, text=True, encoding="utf-8", timeout=600)
