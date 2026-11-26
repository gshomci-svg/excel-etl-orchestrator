from datetime import datetime

import pandas as pd

from historico_ncm import _para_data, tabela_meses_dados


def test_converte_formatos_de_data():
    serie = pd.Series(["46176", 46176, "46176,0", 202603, "202603", "15/11/2026",
                       "2026-10-09", datetime(2026, 9, 3), None, "texto"], dtype=object)
    r = _para_data(serie)
    assert r[0] == r[1] == r[2] == pd.Timestamp("2026-06-03")      # número serial do Excel
    assert r[3] == r[4] == pd.Timestamp("2026-03-01")              # AAAAMM
    assert r[5] == pd.Timestamp("2026-11-15")                      # dd/mm/aaaa
    assert r[6] == pd.Timestamp("2026-10-09")                      # ISO
    assert r[7] == pd.Timestamp("2026-09-03")
    assert pd.isna(r[8]) and pd.isna(r[9])


def test_tabela_meses_retroativa_do_mes_atual_ate_o_primeiro_registro():
    df = pd.DataFrame({"pasta_origem": ["A", "A", "B"], "Data": [202605, 202611, 202609]})
    t = tabela_meses_dados(df, coluna_data="Data", todos_ncm=["A", "B", "C"], ate=datetime(2026, 11, 20))
    meses = [c for c in t.columns if c != "NCM"]
    assert meses[0] == "nov/26" and meses[-1] == "mai/26"         # atual primeiro, volta até o mais antigo
    assert len(meses) == 7
    linha_a = t.set_index("NCM").loc["A"]
    assert linha_a["nov/26"] == "x" and linha_a["mai/26"] == "x" and linha_a["ago/26"] == ""
    assert (t.set_index("NCM").loc["C", meses] == "").all()        # NCM sem dados aparece vazio
