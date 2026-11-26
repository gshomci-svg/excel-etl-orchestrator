"""
Gera um report HTML (e PDF) com o preenchimento da coluna de modelo por NCM.

Uso, depois de criar o DataFrame `resumo`:
    from gerar_html_preenchimento import gerar_html
    gerar_html(resumo, "preenchimento_modelo_ncm.html")   # referência = mês/ano atual
"""
from datetime import date
from html import escape
from pathlib import Path
import os
import shutil
import subprocess

import pandas as pd


def _fmt_int(n) -> str:
    return f"{int(n):,}".replace(",", ".")


def _fmt_pct(p) -> str:
    return f"{float(p):.1f}%".replace(".", ",")


# Nome exibido no cabeçalho/rodapé do relatório (configurável por variável de ambiente)
ORGANIZACAO = os.environ.get("IMPORTACOES_ORG", "Análise de Importações")
MARCA = os.environ.get("IMPORTACOES_MARCA", "LATAM")

VERSAO = "v16-rolagem-dupla"

MESES_PT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
            "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def _referencia_automatica(d: date | None = None) -> str:
    """Mês/ano atual por extenso em português, ex.: 'Novembro/2026'."""
    d = d or date.today()
    return f"{MESES_PT[d.month - 1]}/{d.year}"


def _faixa(p: float) -> str:
    """Classe de cor conforme o % preenchido."""
    if p >= 90:
        return "ok"
    if p >= 60:
        return "med"
    return "low"


def _secao_meses(tabela_meses: pd.DataFrame | None) -> str:
    """Seção 'Atualizações por mês' (NCM x meses com 'x'). Vazia se não houver tabela."""
    if tabela_meses is None:
        print(f"[gerar_html {VERSAO}] AVISO: tabela_meses não foi passada -> seção de meses omitida. "
              "Use gerar_html(resumo, ..., tabela_meses=tabela_meses)")
        return ""
    if tabela_meses.empty:
        print(f"[gerar_html {VERSAO}] AVISO: tabela_meses está VAZIA -> confira se a coluna de data "
              "foi lida no df_brasil.")
        return ""
    print(f"[gerar_html {VERSAO}] seção de meses incluída: {len(tabela_meses)} NCMs")
    hoje = date.today()
    meses = [c for c in tabela_meses.columns if c != "NCM"]
    t = tabela_meses.copy()
    marcado = t[meses].apply(lambda col: col.astype(str).str.strip().str.lower() == "x")
    t["_n"] = marcado.sum(axis=1)
    t = t.assign(**{f"_m{i}": marcado[m] for i, m in enumerate(meses)})
    t = t.sort_values(["_n", "NCM"], ascending=[False, True])

    # Colunas em ordem retroativa: a 1ª é o mês atual
    PDF_MAX = 12                                    # meses que cabem na folha do PDF

    def cls(i):
        c = []
        if i == 0:
            c.append("cur")
        if meses[i].startswith("dez") and i > 0:
            c.append("ano")                         # separador de ano
        if i >= PDF_MAX:
            c.append("ext")                         # oculto no PDF
        return " ".join(c)

    head = "".join(f'<th class="mcol {cls(i)}">{escape(m.capitalize())}</th>' for i, m in enumerate(meses))
    body = []
    for _, r in t.iterrows():
        cells = "".join(
            f'<td class="mcol {cls(i)}"><span class="{"mk" if r[f"_m{i}"] else "empty"}"></span></td>'
            for i in range(len(meses)))
        body.append(f'<tr><td class="ncm stk">{escape(str(r["NCM"]))}</td>'
                    f'<td class="cnt stk2">{int(r["_n"])}</td>{cells}</tr>')
    por_mes = "".join(f'<td class="mcol {cls(i)}">{int(marcado[m].sum())}</td>' for i, m in enumerate(meses))
    atualizados_mes = int(marcado[meses[0]].sum())
    nota_pdf = (f'<div class="pdf-only nota-pdf">No PDF aparecem os {PDF_MAX} meses mais recentes '
                f'({escape(meses[0])} a {escape(meses[PDF_MAX - 1])}); o histórico completo, até '
                f'{escape(meses[-1])}, está no HTML.</div>') if len(meses) > PDF_MAX else ""

    return f"""
  <div class="section sec-meses">
    <div class="tracked kicker" style="margin-top:0">Acompanhamento</div>
    <div class="section-title">Meses com <span>dados por NCM</span></div>
    <div class="callout" style="margin:0 0 22px">
      <span class="tracked">Neste mês</span>
      <b>{atualizados_mes}</b> de <b>{len(t)}</b> NCMs já têm dados de
      {MESES_PT[hoje.month - 1].lower()}/{hoje.year}. A tabela começa no mês atual e volta até
      {escape(meses[-1])}, o mês mais antigo com registro ({len(meses)} meses).
    </div>
    <div class="months-top"><div class="months-top-inner"></div></div>
    <div class="table-wrap months-wrap">
      <table class="months">
        <thead><tr><th class="stk">NCM</th><th class="stk2" style="text-align:right">Meses</th>{head}</tr></thead>
        <tbody>{''.join(body)}</tbody>
        <tfoot><tr><td class="stk">NCMs com dados</td><td class="stk2"></td>{por_mes}</tr></tfoot>
      </table>
    </div>
    {nota_pdf}
    <div class="legend" style="margin-top:14px">
      <span><span class="dot" style="background:var(--gold)"></span>Mês com dados</span>
      <span><span class="dot" style="border:1px solid #284a7a"></span>Sem dados no mês</span>
      <span class="screen-only">Role a tabela para o lado para ver meses anteriores →</span>
    </div>
  </div>"""


def gerar_html(
    resumo: pd.DataFrame,
    caminho_saida: str = "preenchimento_modelo_ncm.html",
    referencia: str | None = None,
    ordenar_por: str = "pct_preenchido",   # "pct_preenchido", "total_linhas" ou "NCM"
    fonte: str | None = None,
    pais: str = "Brasil",
    tabela_meses: pd.DataFrame | None = None,   # saída de historico_ncm.tabela_meses_dados()
) -> Path:
    df = resumo.copy()
    df["NCM"] = df["NCM"].astype(str)

    # Separa a linha TOTAL (recalcula se não existir)
    linhas_ncm = df[df["NCM"].str.upper() != "TOTAL"].copy()
    for c in ["total_linhas", "com_dados", "sem_dados"]:
        linhas_ncm[c] = pd.to_numeric(linhas_ncm[c], errors="coerce").fillna(0).astype(int)
    # Recalcula % a partir das contagens; NCM sem linhas lidas fica sem % (NaN)
    tot = linhas_ncm["total_linhas"].where(linhas_ncm["total_linhas"] > 0)
    linhas_ncm["pct_preenchido"] = linhas_ncm["com_dados"] / tot * 100
    linhas_ncm["pct_nao_preenchido"] = linhas_ncm["sem_dados"] / tot * 100
    sem_leitura = linhas_ncm[linhas_ncm["total_linhas"] == 0].sort_values("NCM")
    linhas_ncm = linhas_ncm[linhas_ncm["total_linhas"] > 0]
    tot_linhas = int(linhas_ncm["total_linhas"].sum())
    tot_com = int(linhas_ncm["com_dados"].sum())
    tot_sem = int(linhas_ncm["sem_dados"].sum())
    pct_com = tot_com / tot_linhas * 100 if tot_linhas else 0
    pct_sem = 100 - pct_com if tot_linhas else 0

    # ORDENAÇÃO: % preenchido do MAIOR para o MENOR (desempate: mais linhas primeiro)
    if ordenar_por == "NCM":
        linhas_ncm = linhas_ncm.sort_values("NCM", ascending=True)
    elif ordenar_por == "total_linhas":
        linhas_ncm = linhas_ncm.sort_values("total_linhas", ascending=False)
    else:
        linhas_ncm = linhas_ncm.sort_values(["pct_preenchido", "total_linhas"], ascending=[False, False])

    print(f"[gerar_html {VERSAO}] arquivo carregado: {__file__}")
    if len(linhas_ncm):
        print(f"[gerar_html {VERSAO}] 1º NCM da tabela: {linhas_ncm['NCM'].iloc[0]} "
              f"({linhas_ncm['pct_preenchido'].iloc[0]:.1f}%) | último: {linhas_ncm['NCM'].iloc[-1]} "
              f"({linhas_ncm['pct_preenchido'].iloc[-1]:.1f}%)")
    else:
        print(f"[gerar_html {VERSAO}] AVISO: nenhum NCM teve linhas lidas — veja os avisos '!' da leitura")
    print(f"[gerar_html {VERSAO}] NCMs na tabela: {len(linhas_ncm) + len(sem_leitura)} "
          f"({len(sem_leitura)} sem linhas lidas: {', '.join(sem_leitura['NCM']) or '-'})")

    n_ncm = len(linhas_ncm) + len(sem_leitura)
    n_sem_leitura = len(sem_leitura)
    n_ok = int((linhas_ncm["pct_preenchido"] >= 90).sum())
    n_low = int((linhas_ncm["pct_preenchido"] < 60).sum())
    pior = linhas_ncm.sort_values("pct_preenchido").iloc[0] if len(linhas_ncm) else None
    maior = linhas_ncm.sort_values("total_linhas", ascending=False).iloc[0] if len(linhas_ncm) else None

    referencia = referencia or _referencia_automatica()

    # Linhas da tabela
    rows = []
    for _, r in linhas_ncm.iterrows():
        p = float(r["pct_preenchido"])
        rows.append(f"""
        <tr>
          <td class="ncm">{escape(r['NCM'])}</td>
          <td class="num">{_fmt_int(r['total_linhas'])}</td>
          <td class="num">{_fmt_int(r['com_dados'])}</td>
          <td class="num muted">{_fmt_int(r['sem_dados'])}</td>
          <td class="bar-cell">
            <div class="bar"><span class="fill {_faixa(p)}" style="width:{p:.2f}%"></span></div>
          </td>
          <td class="num pct {_faixa(p)}">{_fmt_pct(p)}</td>
          <td class="num muted">{_fmt_pct(r['pct_nao_preenchido'])}</td>
        </tr>""")
    for _, r in sem_leitura.iterrows():
        rows.append(f"""
        <tr class="noread">
          <td class="ncm">{escape(r['NCM'])}</td>
          <td class="num">0</td>
          <td class="num">0</td>
          <td class="num muted">0</td>
          <td class="bar-cell"><span class="tag">sem linhas lidas</span></td>
          <td class="num muted">—</td>
          <td class="num muted">—</td>
        </tr>""")

    destaque_pior = (
        f"""<div class="hl">
              <div class="label">Menor preenchimento</div>
              <div class="hl-value">{escape(str(pior['NCM']))}</div>
              <div class="hl-sub">{_fmt_pct(pior['pct_preenchido'])} preenchido ·
                {_fmt_int(pior['sem_dados'])} linhas sem Modelo</div>
            </div>""" if pior is not None else ""
    )
    destaque_maior = (
        f"""<div class="hl">
              <div class="label">Maior volume de linhas</div>
              <div class="hl-value">{escape(str(maior['NCM']))}</div>
              <div class="hl-sub">{_fmt_int(maior['total_linhas'])} linhas ·
                {_fmt_pct(maior['pct_preenchido'])} preenchido</div>
            </div>""" if maior is not None else ""
    )

    fonte = fonte or f"Normalização {pais} · aba Consulta1"
    secao_meses = _secao_meses(tabela_meses)
    n_paginas = 3 if secao_meses else 2

    def _rodape_pdf(n: int) -> str:
        return (f'<div class="pdf-foot"><span>{escape(ORGANIZACAO)} · Fonte: {escape(fonte)}</span>'
                f'<span>{escape(referencia)} · Página {n}/{n_paginas}</span></div>')

    html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Preenchimento de Modelo por NCM · {escape(pais)} · {escape(referencia)}</title>
<style>
  :root {{
    --navy: #061a33; --navy-2: #0a2448; --navy-3: #10305c;
    --gold: #f5b400; --cream: #f6f2ea; --white: #ffffff;
    --muted: #9fb0c8; --line: rgba(255,255,255,.08);
    --ok: #3ccf8e; --med: #f5b400; --low: #ff6b5e;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0; background: var(--navy); color: var(--white);
    font-family: "Segoe UI", "Segoe UI Variable", system-ui, -apple-system, sans-serif;
    -webkit-font-smoothing: antialiased;
  }}
  .page {{ max-width: 1120px; margin: 0 auto; padding: 56px 56px 40px; }}
  .tracked {{ letter-spacing: .32em; text-transform: uppercase; font-size: 12px; }}
  .brand {{ font-weight: 700; font-size: 14px; }}
  .kicker {{ color: var(--gold); margin-top: 22px; }}
  .meta {{ color: var(--muted); margin-top: 64px; font-size: 11px; }}
  .meta u {{ text-underline-offset: 3px; }}
  h1 {{ font-weight: 400; font-size: 54px; line-height: 1.08; margin: 14px 0 0; }}
  h1 .gold {{ color: var(--gold); }}
  .subtitle {{ color: #dbe4f0; font-size: 16px; margin-top: 18px; }}

  .callout {{
    margin-top: 40px; background: var(--navy-2); border-left: 5px solid var(--gold);
    border-radius: 4px; padding: 20px 26px; line-height: 1.6; color: #e6edf6;
  }}
  .callout .tracked {{ color: var(--gold); font-weight: 600; display: block; margin-bottom: 6px; }}

  .section {{ margin-top: 56px; }}
  .section-title {{ font-size: 22px; font-weight: 700; margin: 8px 0 22px; }}
  .section-title span {{ color: var(--gold); border-bottom: 2px solid var(--gold); }}

  /* KPI principal (faixa creme, como o card de Veículos Emplacados) */
  .kpi-hero {{
    background: var(--cream); color: var(--navy); border-radius: 26px;
    padding: 22px 30px; display: grid; grid-template-columns: 1.3fr repeat(3, 1fr);
    gap: 22px; align-items: center;
  }}
  .kpi-hero .label {{ color: #4b5b73; }}
  .kpi-hero .big {{ font-size: 42px; font-weight: 600; letter-spacing: .03em; margin-top: 8px; }}
  .kpi-hero .small {{ font-size: 11px; color: #6b7a90; margin-top: 4px; }}
  .chip {{ text-align: center; }}
  .chip .box {{
    background: var(--navy-2); color: var(--gold); border-radius: 8px;
    padding: 18px 10px; font-size: 26px; font-weight: 600; letter-spacing: .04em;
  }}
  .chip .cap {{ font-size: 11px; color: #4b5b73; margin-top: 8px; }}

  /* Barra geral */
  .overall {{ margin-top: 26px; }}
  .overall .track {{ height: 14px; background: var(--navy-3); border-radius: 999px; overflow: hidden; display: flex; }}
  .overall .track .a {{ background: var(--gold); }}
  .overall .track .b {{ background: rgba(255,107,94,.55); }}
  .legend {{ display: flex; gap: 22px; margin-top: 10px; font-size: 12px; color: var(--muted); }}
  .dot {{ display: inline-block; width: 9px; height: 9px; border-radius: 50%; margin-right: 6px; vertical-align: middle; }}

  /* Destaques */
  .highlights {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 24px; margin-top: 40px; }}
  .hl .label {{ font-size: 11px; letter-spacing: .3em; text-transform: uppercase; color: #dbe4f0; }}
  .hl-value {{ color: var(--gold); font-size: 30px; font-weight: 600; margin: 10px 0 6px; word-break: break-word; }}
  .hl-sub {{ font-size: 12px; color: var(--muted); line-height: 1.5; }}

  /* Tabela */
  .table-wrap {{ background: var(--navy-2); border-radius: 14px; padding: 8px 4px; overflow-x: auto; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
  thead th {{
    text-align: right; font-weight: 600; font-size: 10.5px; letter-spacing: .22em;
    text-transform: uppercase; color: var(--gold); padding: 14px 16px; border-bottom: 1px solid var(--line);
    white-space: nowrap;
  }}
  thead th:first-child, thead th.left {{ text-align: left; }}
  tbody td {{ padding: 11px 16px; border-bottom: 1px solid var(--line); }}
  tbody tr:hover {{ background: rgba(255,255,255,.03); }}
  tfoot td {{ padding: 14px 16px; font-weight: 700; color: var(--gold); border-top: 2px solid var(--gold); }}
  .ncm {{ font-weight: 600; letter-spacing: .04em; white-space: nowrap; }}
  .num {{ text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .muted {{ color: var(--muted); }}
  .pct.ok {{ color: var(--ok); }} .pct.med {{ color: var(--med); }} .pct.low {{ color: var(--low); }}
  .bar-cell {{ width: 26%; min-width: 140px; }}
  .bar {{ height: 8px; background: var(--navy-3); border-radius: 999px; overflow: hidden; }}
  .fill {{ display: block; height: 100%; border-radius: 999px; }}
  .fill.ok {{ background: var(--ok); }} .fill.med {{ background: var(--med); }} .fill.low {{ background: var(--low); }}

  /* Tabela de atualizações por mês */
  .months-wrap {{ overflow-x: auto; padding: 8px 0 4px; scrollbar-color: var(--gold) var(--navy-3); scrollbar-width: thin; }}
  .months-wrap::-webkit-scrollbar {{ height: 10px; }}
  .months-wrap::-webkit-scrollbar-track {{ background: var(--navy-3); border-radius: 999px; margin: 0 12px; }}
  .months-wrap::-webkit-scrollbar-thumb {{ background: var(--gold); border-radius: 999px; }}
  .months {{ width: max-content; min-width: 100%; border-collapse: separate; border-spacing: 0; }}
  .months .mcol {{ min-width: 56px; width: 56px; }}
  .months .stk {{ position: sticky; left: 0; z-index: 2; background: var(--navy-2); min-width: 110px; }}
  .months .stk2 {{ position: sticky; left: 110px; z-index: 2; background: var(--navy-2); min-width: 64px;
                   box-shadow: 6px 0 8px -6px rgba(0,0,0,.6); }}
  .months tbody td, .months thead th, .months tfoot td {{ border-bottom: 1px solid var(--line); }}
  .months .ano {{ border-left: 1px solid rgba(245,180,0,.35); }}
  .months td.cnt.stk2 {{ text-align: right; padding-right: 14px; }}
  .months-top {{ overflow-x: auto; overflow-y: hidden; height: 12px; margin-bottom: 6px;
                 scrollbar-color: var(--gold) var(--navy-3); scrollbar-width: thin; }}
  .months-top::-webkit-scrollbar {{ height: 10px; }}
  .months-top::-webkit-scrollbar-track {{ background: var(--navy-3); border-radius: 999px; margin: 0 12px; }}
  .months-top::-webkit-scrollbar-thumb {{ background: var(--gold); border-radius: 999px; }}
  .months-top-inner {{ height: 1px; }}
  .months-top.sem-rolagem {{ display: none; }}
  .pdf-only {{ display: none; }}
  .nota-pdf {{ font-size: 10px; color: var(--muted); margin-top: 8px; }}
  .months th {{ text-align: center; padding: 14px 6px; letter-spacing: .12em; }}
  .months th:first-child {{ text-align: left; padding-left: 16px; }}
  .months th.cur {{ color: var(--white); }}
  .months td {{ text-align: center; padding: 10px 6px; }}
  .months td.ncm {{ text-align: left; padding-left: 16px; }}
  .months td.cur {{ background: rgba(245,180,0,.07); }}
  .months td.fut {{ opacity: .35; }}
  .months .mk {{ display: inline-block; width: 12px; height: 12px; border-radius: 50%; background: var(--gold); }}
  .months .empty {{ display: inline-block; width: 12px; height: 12px; border-radius: 50%; border: 1px solid #284a7a; }}
  .months td.cnt {{ text-align: right; padding-right: 14px; color: var(--gold); font-weight: 600; white-space: nowrap; }}
  .months tfoot td {{ text-align: center; color: var(--gold); }}
  .months tfoot td:first-child {{ text-align: left; }}

  tr.noread td {{ color: var(--muted); }}
  .tag {{ display: inline-block; font-size: 10.5px; letter-spacing: .12em; text-transform: uppercase;
         color: var(--low); border: 1px solid rgba(255,107,94,.5); border-radius: 999px; padding: 2px 10px; }}

  footer {{
    margin-top: 56px; padding-top: 18px; border-top: 1px solid #1d4f8f;
    display: flex; justify-content: space-between; font-size: 11px; color: #5f86b8;
  }}
  @media (max-width: 820px) {{
    .page {{ padding: 32px 20px; }}
    h1 {{ font-size: 36px; }}
    .kpi-hero, .highlights {{ grid-template-columns: 1fr; }}
  }}
  @page {{ size: A4; margin: 0; }}
  @media print {{
    html, body {{ background: var(--navy); -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  }}
  .pdf-foot {{ display: none; }}

  /* ===== Modo PDF: 3 folhas A4 fixas, margens iguais, conteúdo alinhado no topo ===== */
  html.pdf, html.pdf body {{ width: 210mm; margin: 0; background: var(--navy); }}
  html.pdf .page {{ padding: 0; max-width: none; margin: 0; }}
  html.pdf .sheet {{
    box-sizing: border-box; width: 210mm; height: 297mm; overflow: hidden;
    padding: 15mm 15mm 0; display: flex; flex-direction: column;
    break-after: page; page-break-after: always;
  }}
  html.pdf .sheet:last-child {{ break-after: auto; page-break-after: auto; }}
  html.pdf .sheet.vazia {{ display: none; }}
  html.pdf .sheet-inner {{ flex: 0 0 auto; }}
  html.pdf .pdf-foot {{
    display: flex; justify-content: space-between; align-items: center;
    margin-top: auto; height: 13mm; border-top: 1px solid #1d4f8f;
    font-size: 8.5px; letter-spacing: .04em; color: #5f86b8;
  }}
  html.pdf footer {{ display: none; }}

  html.pdf .meta {{ margin-top: 30px; }}
  html.pdf h1 {{ font-size: 40px; }}
  html.pdf .callout {{ margin-top: 26px; }}
  html.pdf .section {{ margin-top: 34px; }}
  html.pdf .sec-detalhe, html.pdf .sec-meses {{ margin-top: 0; }}
  html.pdf .kpi-hero {{ grid-template-columns: 1.3fr repeat(3, 1fr); padding: 20px 24px; }}
  html.pdf .kpi-hero .big {{ font-size: 36px; }}
  html.pdf .chip .box {{ font-size: 22px; padding: 16px 6px; }}
  html.pdf .highlights {{ grid-template-columns: repeat(3, 1fr); margin-top: 30px; }}
  html.pdf .hl-value {{ font-size: 26px; }}

  html.pdf .table-wrap {{ overflow: visible; }}
  html.pdf table {{ font-size: 11.5px; }}
  html.pdf thead th {{ font-size: 9px; letter-spacing: .12em; padding: 10px 8px; }}
  html.pdf tbody td, html.pdf tfoot td {{ padding: 6px 8px; }}
  html.pdf .bar-cell {{ width: 22%; min-width: 0; }}
  html.pdf .tag {{ font-size: 8px; padding: 1px 6px; white-space: nowrap; letter-spacing: .06em; }}
  html.pdf tbody tr:hover {{ background: none; }}

  html.pdf .months th, html.pdf .months td {{ padding: 5px 3px; }}
  html.pdf .months-wrap {{ overflow: hidden; padding: 4px 0; }}
  html.pdf .months {{ width: 100%; min-width: 0; }}
  html.pdf .months .ext {{ display: none; }}
  html.pdf .months .mcol {{ min-width: 0; width: auto; }}
  html.pdf .months .stk, html.pdf .months .stk2 {{ position: static; box-shadow: none; min-width: 0; }}
  html.pdf .pdf-only {{ display: block; }}
  html.pdf .months-top {{ display: none; }}
  html.pdf .screen-only {{ display: none; }}
  html.pdf .months td.ncm {{ padding-left: 12px; }}
  html.pdf .sec-meses .callout {{ margin: 0 0 16px !important; }}

</style>
</head>
<body>
<div class="page">
<div class="sheet sheet-capa"><div class="sheet-inner">

  <div class="tracked brand">{escape(MARCA)}</div>
  <div class="tracked kicker">Report Executivo &nbsp;•&nbsp; Normalização {escape(pais)}</div>

  <div class="tracked meta"><u>{escape(referencia)}</u> &nbsp;•&nbsp; {escape(ORGANIZACAO)}</div>
  <h1>Preenchimento da coluna<br>Modelo por <span class="gold">NCM</span></h1>
  <div class="subtitle">Linhas com e sem Modelo · Percentual de preenchimento · Ranking por NCM</div>

  <div class="callout">
    <span class="tracked">Visão Geral</span>
    Foram analisadas <b>{_fmt_int(tot_linhas)}</b> linhas em <b>{n_ncm}</b> NCMs.
    Destas, <b>{_fmt_int(tot_com)}</b> ({_fmt_pct(pct_com)}) têm Modelo preenchido e
    <b>{_fmt_int(tot_sem)}</b> ({_fmt_pct(pct_sem)}) estão sem Modelo.
    {n_ok} NCM(s) estão com 90% ou mais de preenchimento e {n_low} NCM(s) estão abaixo de 60%.
    {f"{n_sem_leitura} NCM(s) não tiveram linhas lidas (aba Consulta1 ou coluna Modelo ausente/vazia)." if n_sem_leitura else ""}
  </div>

  <div class="section">
    <div class="tracked kicker" style="margin-top:0">Panorama Geral</div>
    <div class="section-title">Preenchimento em <span>{escape(referencia)}</span></div>

    <div class="kpi-hero">
      <div>
        <div class="tracked label" style="font-size:11px">Linhas analisadas</div>
        <div class="big">{_fmt_int(tot_linhas)}</div>
        <div class="small">{n_ncm} NCMs · arquivos com nome igual ao da pasta</div>
      </div>
      <div class="chip"><div class="box">{_fmt_int(tot_com)}</div><div class="cap">Com Modelo</div></div>
      <div class="chip"><div class="box">{_fmt_int(tot_sem)}</div><div class="cap">Sem Modelo</div></div>
      <div class="chip"><div class="box">{_fmt_pct(pct_com)}</div><div class="cap">% Preenchido</div></div>
    </div>

    <div class="overall">
      <div class="track">
        <div class="a" style="width:{pct_com:.2f}%"></div>
        <div class="b" style="width:{pct_sem:.2f}%"></div>
      </div>
      <div class="legend">
        <span><span class="dot" style="background:var(--gold)"></span>Preenchido {_fmt_pct(pct_com)}</span>
        <span><span class="dot" style="background:rgba(255,107,94,.55)"></span>Não preenchido {_fmt_pct(pct_sem)}</span>
      </div>
    </div>

    <div class="highlights">
      {destaque_pior}
      {destaque_maior}
      <div class="hl">
        <div class="label">NCMs ≥ 90% preenchidos</div>
        <div class="hl-value">{n_ok} de {n_ncm}</div>
        <div class="hl-sub">{n_low} NCM(s) abaixo de 60%</div>
      </div>
    </div>
  </div>

</div>{_rodape_pdf(1)}</div>
<div class="sheet"><div class="sheet-inner">
  <div class="section sec-detalhe">
    <div class="tracked kicker" style="margin-top:0">Detalhamento</div>
    <div class="section-title">Preenchimento por <span>NCM</span></div>

    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th>NCM</th>
            <th>Total</th>
            <th>Com dados</th>
            <th>Sem dados</th>
            <th class="left">Preenchimento</th>
            <th>% Preench.</th>
            <th>% Não preench.</th>
          </tr>
        </thead>
        <tbody>{''.join(rows)}
        </tbody>
        <tfoot>
          <tr>
            <td>TOTAL</td>
            <td class="num">{_fmt_int(tot_linhas)}</td>
            <td class="num">{_fmt_int(tot_com)}</td>
            <td class="num">{_fmt_int(tot_sem)}</td>
            <td class="bar-cell"><div class="bar"><span class="fill {_faixa(pct_com)}" style="width:{pct_com:.2f}%"></span></div></td>
            <td class="num">{_fmt_pct(pct_com)}</td>
            <td class="num">{_fmt_pct(pct_sem)}</td>
          </tr>
        </tfoot>
      </table>
    </div>
    <div class="legend" style="margin-top:14px">
      <span><span class="dot" style="background:var(--ok)"></span>≥ 90%</span>
      <span><span class="dot" style="background:var(--med)"></span>60% a 90%</span>
      <span><span class="dot" style="background:var(--low)"></span>&lt; 60%</span>
    </div>
  </div>

</div>{_rodape_pdf(2)}</div>
<div class="sheet sheet-meses{'' if secao_meses else ' vazia'}"><div class="sheet-inner">
  {secao_meses}

  <footer>
    <span>Fonte: {escape(fonte)}</span>
    <span>Gerado em {date.today().strftime("%d/%m/%Y")}</span>
  </footer>
</div>{_rodape_pdf(3)}</div>
</div>
<script>
/* Barra de rolagem superior sincronizada com a inferior na tabela de meses */
(function () {{
  var topo = document.querySelector(".months-top"), wrap = document.querySelector(".months-wrap");
  if (!topo || !wrap) return;
  var inner = topo.querySelector(".months-top-inner"), table = wrap.querySelector("table"), trava = false;
  function medir() {{
    inner.style.width = table.scrollWidth + "px";
    topo.classList.toggle("sem-rolagem", wrap.scrollWidth <= wrap.clientWidth + 1);
  }}
  topo.addEventListener("scroll", function () {{
    if (trava) {{ trava = false; return; }} trava = true; wrap.scrollLeft = topo.scrollLeft; }});
  wrap.addEventListener("scroll", function () {{
    if (trava) {{ trava = false; return; }} trava = true; topo.scrollLeft = wrap.scrollLeft; }});
  window.addEventListener("resize", medir);
  window.addEventListener("load", medir);
  medir();
}})();
</script>
<script>
/* Modo PDF (#pdf): cada .sheet vira 1 folha A4; o conteúdo encolhe se não couber */
(function () {{
  if (location.hash !== "#pdf") return;
  document.documentElement.classList.add("pdf");
  function caber() {{
    document.querySelectorAll(".sheet").forEach(function (s) {{
      var inner = s.querySelector(".sheet-inner"), foot = s.querySelector(".pdf-foot");
      if (!inner) return;
      inner.style.zoom = 1;
      var cs = getComputedStyle(s);
      var livre = s.clientHeight - parseFloat(cs.paddingTop) - (foot ? foot.getBoundingClientRect().height : 0) - 10;
      var z = 1;
      for (var i = 0; i < 6; i++) {{
        var h = inner.getBoundingClientRect().height;
        if (h <= livre) break;
        z = z * (livre / h) * 0.995;
        inner.style.zoom = z;
      }}
    }});
  }}
  caber();
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(caber);
  window.addEventListener("load", caber);
}})();
</script>
</body>
</html>"""

    # Acrescenta mês/ano de geração ao nome: preenchimento_modelo_ncm_Novembro_2026.html
    base = Path(caminho_saida)
    hoje = date.today()
    saida = base.with_name(f"{base.stem}_{MESES_PT[hoje.month - 1]}_{hoje.year}{base.suffix or '.html'}")
    saida.write_text(html, encoding="utf-8")
    return saida


if __name__ == "__main__":
    # Prévia com DADOS FICTÍCIOS, só para visualizar o layout
    exemplo = pd.DataFrame({
        "NCM": ["84713012", "85171231", "87083090", "90181990", "39269090", "73181500"],
        "total_linhas": [1240, 860, 2310, 415, 1780, 290],
        "com_dados":    [1198, 610, 2205, 180, 1655, 101],
    })
    exemplo["sem_dados"] = exemplo["total_linhas"] - exemplo["com_dados"]
    exemplo["pct_preenchido"] = (exemplo["com_dados"] / exemplo["total_linhas"] * 100).round(2)
    exemplo["pct_nao_preenchido"] = (100 - exemplo["pct_preenchido"]).round(2)
    meses = ["dez/25", "jan/26", "fev/26", "mar/26", "abr/26", "mai/26", "jun/26",
             "jul/26", "ago/26", "set/26", "out/26", "nov/26"]
    marcas = {
        "84713012": [1, 2, 3, 4, 5, 7, 10, 11], "85171231": [1, 3, 4, 6, 7, 8, 9, 11],
        "87083090": [1, 2, 3, 4, 5, 6, 7, 9, 10], "90181990": [2, 5, 8],
        "39269090": [1, 4, 7, 10, 11], "73181500": [3],
    }
    ex_meses = pd.DataFrame([{"NCM": n, **{m: ("x" if i + 1 in ms else "") for i, m in enumerate(meses)}}
                             for n, ms in marcas.items()])
    print(gerar_html(exemplo, "previa_preenchimento_modelo_ncm.html",
                     fonte="DADOS FICTÍCIOS — prévia de layout", tabela_meses=ex_meses))


def _achar_navegador() -> str | None:
    """Procura o Microsoft Edge (padrão no Windows) ou o Google Chrome."""
    candidatos = [
        os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
        os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
        os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%LocalAppData%\Google\Chrome\Application\chrome.exe"),
    ]
    for c in candidatos:
        if c and os.path.isfile(c):
            return c
    for nome in ("msedge", "google-chrome", "chromium", "chromium-browser", "chrome"):
        achado = shutil.which(nome)
        if achado:
            return achado
    return None


def gerar_pdf(caminho_html, caminho_pdf=None, navegador: str | None = None) -> Path | None:
    """Converte o HTML em PDF (A4) usando o Edge/Chrome em modo headless.

    O PDF fica ao lado do HTML, com o mesmo nome (.pdf), se caminho_pdf não for informado.
    """
    html = Path(caminho_html).resolve()
    pdf = Path(caminho_pdf).resolve() if caminho_pdf else html.with_suffix(".pdf")
    exe = navegador or _achar_navegador()
    if not exe:
        print(f"[gerar_pdf {VERSAO}] AVISO: Edge/Chrome não encontrado — PDF não gerado.")
        return None

    cmd = [exe, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
           "--print-to-pdf-no-header", "--virtual-time-budget=4000",
           f"--print-to-pdf={pdf}", html.as_uri() + "#pdf"]
    if os.name != "nt":
        cmd.insert(1, "--no-sandbox")
    if pdf.exists():
        pdf.unlink()
    subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)

    if pdf.exists() and pdf.stat().st_size > 0:
        print(f"[gerar_pdf {VERSAO}] PDF salvo em {pdf}")
        return pdf
    print(f"[gerar_pdf {VERSAO}] AVISO: o navegador não gerou o PDF ({exe}).")
    return None

