r"""
Meses com dados por NCM, a partir da COLUNA DE DATA de dentro dos arquivos.

Uso (depois da leitura dos arquivos, com a coluna de data no df_brasil):
    from historico_ncm import tabela_meses_dados

    tabela_meses = tabela_meses_dados(df_brasil, coluna_data="Data",
                                      todos_ncm=lista_de_pastas)
"""
from datetime import datetime

import pandas as pd

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
         "agosto", "setembro", "outubro", "novembro", "dezembro"]


def _para_data(serie: pd.Series) -> pd.Series:
    """Converte a coluna de data: AAAAMM (202603), datas do Excel, texto dd/mm/aaaa e número serial (número ou texto, ex.: "46176")."""
    if pd.api.types.is_datetime64_any_dtype(serie):
        return serie

    def conv(v):
        if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
            return pd.NaT
        if isinstance(v, (datetime, pd.Timestamp)):
            return pd.Timestamp(v)
        # Formato AAAAMM (ex.: 202603 = março/2026), como número ou texto
        txt6 = str(v).strip()
        if txt6.endswith(".0"):
            txt6 = txt6[:-2]
        if len(txt6) == 6 and txt6.isdigit() and 1 <= int(txt6[4:]) <= 12 and 1900 <= int(txt6[:4]) <= 2100:
            return pd.Timestamp(year=int(txt6[:4]), month=int(txt6[4:]), day=1)
        if isinstance(v, (int, float)):                       # número serial do Excel
            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v)) if 20000 <= v <= 80000 else pd.NaT
        txt = str(v).strip()
        if not txt:
            return pd.NaT
        # Número serial do Excel salvo como TEXTO (ex.: "46176" ou "46176,0")
        try:
            num = float(txt.replace(",", "."))
            if 20000 <= num <= 80000:
                return pd.Timestamp("1899-12-30") + pd.Timedelta(days=num)
        except ValueError:
            pass
        iso = len(txt) >= 10 and txt[4] == "-"                # 2026-10-09 / 2026-10-09 00:00:00
        return pd.to_datetime(txt, dayfirst=not iso, errors="coerce")

    # Converte cada valor distinto uma vez só (rápido mesmo com centenas de milhares de linhas)
    mapa = {v: conv(v) for v in serie.dropna().unique()}
    return pd.to_datetime(serie.map(mapa), errors="coerce")


def _janela(n_meses: int, ate: datetime, a_partir_de) -> list[tuple[int, int]]:
    periodos, a, m = [], ate.year, ate.month
    for _ in range(n_meses):
        periodos.append((a, m))
        a, m = (a, m - 1) if m > 1 else (a - 1, 12)
    periodos.reverse()
    if a_partir_de:
        periodos = [p for p in periodos if p >= tuple(a_partir_de)]
    return periodos


def tabela_meses_dados(df: pd.DataFrame,
                       coluna_data: str = "Data",
                       coluna_ncm: str = "pasta_origem",
                       todos_ncm=None,
                       n_meses: int | None = None,
                       ate: datetime | None = None,
                       a_partir_de: tuple[int, int] | None = None) -> pd.DataFrame:
    """Tabela NCM x meses com 'x' nos meses que TÊM DADOS na coluna de data.

    - Colunas em ordem RETROATIVA: a 1ª é o mês atual (ex.: nov/26), depois out/26, set/26, ...
      até o mês mais antigo que tenha registro nos dados.
    - `n_meses` (opcional) limita a quantidade de colunas; `a_partir_de` (opcional) corta
      meses anteriores a uma data, ex.: (2025, 1).
    - `todos_ncm`: lista de todos os NCMs (pastas), para que NCMs sem linhas também apareçam.
    """
    ate = ate or datetime.now()
    atual = (ate.year, ate.month)

    if coluna_data not in df.columns:
        raise KeyError(f"Coluna '{coluna_data}' não está no DataFrame. Colunas: {list(df.columns)}")

    datas = _para_data(df[coluna_data])
    invalidas = int(datas.isna().sum() - df[coluna_data].isna().sum())
    if invalidas > 0:
        print(f"[historico_ncm] AVISO: {invalidas:,} valores em '{coluna_data}' não viraram data e foram ignorados")

    base = pd.DataFrame({"NCM": df[coluna_ncm].astype(str), "ano": datas.dt.year, "mes": datas.dt.month})
    base = base.dropna().astype({"ano": int, "mes": int}).drop_duplicates()
    periodos_dados = list(zip(base["ano"], base["mes"]))
    futuros = sum(1 for p in periodos_dados if p > atual)
    if futuros:
        print(f"[historico_ncm] AVISO: {futuros} registro(s) com mês posterior ao atual foram ignorados")

    # Do mês atual (1ª coluna) voltando até o mês mais antigo com dados
    mais_antigo = min([p for p in periodos_dados if p <= atual], default=atual)
    if a_partir_de:
        mais_antigo = max(mais_antigo, tuple(a_partir_de))
    periodos, (a, m) = [], atual
    while (a, m) >= mais_antigo and (n_meses is None or len(periodos) < n_meses):
        periodos.append((a, m))
        a, m = (a, m - 1) if m > 1 else (a - 1, 12)

    colunas = [f"{MESES[m - 1][:3]}/{str(a)[-2:]}" for a, m in periodos]
    col_por_periodo = dict(zip(periodos, colunas))

    ncms = sorted(set(base["NCM"]) | set(map(str, todos_ncm or [])))
    tabela = pd.DataFrame("", index=ncms, columns=colunas)
    for ncm, a, m in base.itertuples(index=False):
        col = col_por_periodo.get((a, m))
        if col:
            tabela.loc[ncm, col] = "x"

    print(f"[historico_ncm] {len(ncms)} NCMs | {len(colunas)} meses: de {colunas[0]} (atual) "
          f"até {colunas[-1]} (mais antigo com dados)")

    tabela.index.name = "NCM"
    return tabela.reset_index()
