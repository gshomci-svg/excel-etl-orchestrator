import hashlib
import json

from conftest import rodar


def assinatura(pasta):
    """Mapa arquivo -> hash de todos os Excel das pastas de ano."""
    return {str(f.relative_to(pasta)): hashlib.md5(f.read_bytes()).hexdigest()
            for f in pasta.rglob("*.xlsx") if "Normaliza" not in str(f) and ".temp" not in f.parts
            and ".backup" not in f.parts}


def test_execucao_completa_e_desfazer(demo):
    antes = assinatura(demo)
    r = rodar("rodar_organizadores.py", demo)
    assert r.returncode == 0, r.stdout + r.stderr
    assert "'relatório': 'ok'" in r.stdout
    assert list((demo / ".aux").glob("preenchimento_modelo_ncm_Brasil_*.html"))
    assert list((demo / ".aux" / "logs").glob("*.txt"))

    manifesto = (demo / ".backup" / "ultima_execucao" / "manifesto.jsonl").read_text(encoding="utf-8")
    acoes = {json.loads(l)["acao"] for l in manifesto.splitlines()}
    assert "criado" in acoes
    assert assinatura(demo) != antes

    d = rodar("backup_execucao.py", demo, "--desfazer")
    assert d.returncode == 0, d.stdout + d.stderr
    assert assinatura(demo) == antes                                # tudo voltou como estava

    d2 = rodar("backup_execucao.py", demo, "--desfazer")
    assert "Não há execução para desfazer" in d2.stdout             # não desfaz duas vezes
