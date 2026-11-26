import pandas as pd

from conftest import rodar


def total_linhas(pasta, padrao):
    return sum(len(pd.read_excel(f)) for f in pasta.rglob(padrao))


def test_brasil_cria_arquivos_e_nao_duplica(demo):
    antes = total_linhas(demo / "Brasil", "Base_*.xlsx")
    r = rodar("organizador_brasil_temp.py", demo)
    assert r.returncode == 0, r.stdout + r.stderr
    depois = total_linhas(demo / "Brasil", "Base_*.xlsx")
    assert depois > antes
    assert "Sem novidades" in r.stdout                              # o mês repetido foi reconhecido

    r2 = rodar("organizador_brasil_temp.py", demo)                  # mesma .temp de novo
    assert r2.returncode == 0
    assert total_linhas(demo / "Brasil", "Base_*.xlsx") == depois   # nada duplicado


def test_brasil_padroniza_nomes_de_colunas(demo):
    rodar("organizador_brasil_temp.py", demo)
    novo = next((demo / "Brasil").rglob("Base_*.xlsx"))
    colunas = pd.read_excel(novo).columns
    assert "Valor FOB Total" in colunas and "Valor FOB Total (Soma)" not in colunas


def test_argentina_converte_data_e_limpa_ncm(demo):
    r = rodar("organizador_argentina_temp.py", demo)
    assert r.returncode == 0, r.stdout + r.stderr
    arquivos = list((demo / "Argentina").glob("20*/*/Operacoes_*.xlsx"))
    assert arquivos and all("." not in f.stem.split("_")[-1] for f in arquivos)   # 8471.30.12 -> 84713012
    r2 = rodar("organizador_argentina_temp.py", demo)
    assert "acrescentada" not in r2.stdout                          # segunda vez: só "sem novidades"
