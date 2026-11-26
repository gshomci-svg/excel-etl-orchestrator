import pandas as pd

from conftest import rodar


def criar_ncm(base, ncm, colunas):
    pasta = base / "Brasil" / "1.Normalização" / ncm
    pasta.mkdir(parents=True)
    pd.DataFrame(colunas).to_excel(pasta / f"{ncm}.xlsx", sheet_name="Consulta1", index=False)


def test_prioridade_modelo_classificado(tmp_path):
    base = tmp_path / "Importacoes"
    criar_ncm(base, "11111111", {"Modelo": ["a", None, None], "Ano/Mês da Operação": [202611] * 3})
    criar_ncm(base, "22222222", {"Modelo_classificado": ["a", "b", None], "Ano/Mês da Operação": [202611] * 3})
    # as duas colunas: vale só Modelo_classificado (1 de 3), mesmo com Modelo totalmente preenchida
    criar_ncm(base, "33333333", {"Modelo": ["x", "y", "z"], "Modelo_classificado": ["a", None, None],
                                 "Ano/Mês da Operação": [202611] * 3})
    criar_ncm(base, "44444444", {"MODELO ": ["a", "b", "c"], "Ano/Mês da Operação": [202611] * 3})
    r = rodar("pipeline_normalizacao.py", base)
    assert r.returncode == 0, r.stdout + r.stderr
    assert "Modelo_classificado (tinha as duas): 1" in r.stdout
    html = next((base / ".aux").glob("preenchimento_modelo_ncm_Brasil_*.html")).read_text(encoding="utf-8")
    assert "33333333" in html and "44444444" in html


def test_avisa_colunas_existentes_quando_falta_modelo(tmp_path):
    base = tmp_path / "Importacoes"
    criar_ncm(base, "55555555", {"NCM": ["x"], "Ano/Mês da Operação": [202611]})
    r = rodar("pipeline_normalizacao.py", base)
    assert "Colunas existentes" in r.stdout and "'NCM'" in r.stdout
