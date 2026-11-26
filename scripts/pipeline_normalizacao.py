"""
Pipeline completo, por país: lê os arquivos de <País>\\1.Normalização, monta o resumo de
preenchimento de Modelo por NCM e a tabela de meses com dados, e gera HTML + PDF na .aux.

Coloque na mesma pasta: pipeline_normalizacao.py, historico_ncm.py, gerar_html_preenchimento.py
"""
import os
from pathlib import Path
import re
import unicodedata

import pandas as pd

import sys

# Pasta dos scripts e pasta Importações: se os scripts estiverem em Importações\.scripts,
# a base é a pasta de cima; se estiverem soltos em Importações, é a própria pasta.
PASTA_SCRIPTS = Path(__file__).resolve().parent
PASTA_BASE = PASTA_SCRIPTS.parent if PASTA_SCRIPTS.name.lower() in (".scripts", "scripts") else PASTA_SCRIPTS
if os.environ.get("IMPORTACOES_BASE"):          # permite apontar para outra pasta (ex.: dados de demonstração)
    PASTA_BASE = Path(os.environ["IMPORTACOES_BASE"]).resolve()
sys.path.insert(0, str(PASTA_SCRIPTS))           # para achar os módulos auxiliares na mesma pasta

from historico_ncm import tabela_meses_dados
from gerar_html_preenchimento import gerar_html, gerar_pdf

# ===================== CONFIGURAÇÃO =====================
PAISES = ["Brasil", "Argentina"]                # países processados, cada um gera seu HTML/PDF
# Coluna de data de cada país (aba Consulta1)
COLUNA_DATA = {
    "Brasil": "Ano/Mês da Operação",            # AAAAMM, ex.: 202603
    "Argentina": "Data",                        # número serial do Excel como texto, ex.: 46176
}
PASTA_AUX = PASTA_BASE / ".aux"                 # onde ficam o HTML e o PDF
NOME_BASE = "preenchimento_modelo_ncm"          # vira preenchimento_modelo_ncm_<País>_<Mês>_<Ano>
# ========================================================


# Nomes aceitos para a coluna de modelo, em ORDEM DE PRIORIDADE: se o arquivo tiver as duas,
# vale só a primeira (Modelo_classificado). Comparação sem maiúsculas, acentos, espaços e "_".
COLUNAS_MODELO = ["Modelo_classificado", "Modelo"]


def nome_coluna(txt: str) -> str:
    return re.sub(r"[\s_]+", "", normaliza(str(txt)))


def normaliza(txt: str) -> str:
    txt = unicodedata.normalize("NFKD", txt.strip().lower())
    return "".join(c for c in txt if not unicodedata.combining(c))


def processar_pais(pais: str):
    pasta_raiz = PASTA_BASE / pais / "1.Normalização"
    col_data = COLUNA_DATA.get(pais, "Data")
    print(f"\n{'=' * 20} {pais.upper()} {'=' * 20}")
    print(f"Pasta raiz: {pasta_raiz} (existe: {pasta_raiz.exists()})")
    if not pasta_raiz.exists():
        print(f"  ! Pasta não encontrada — {pais} foi pulado.")
        return None

    # 1) Leitura: só arquivos com nome = nome da pasta; colunas Modelo + data
    frames, erros, ignorados, todos_ncm = [], [], [], []
    usadas_modelo = {}                               # quais colunas de modelo cada arquivo usou
    for arq in sorted(pasta_raiz.rglob("*.xls*")):
        if arq.name.startswith("~$"):
            continue
        if normaliza(arq.stem) != normaliza(arq.parent.name):
            ignorados.append(str(arq))
            continue
        todos_ncm.append(arq.parent.name)
        # Nomes de coluna comparados sem diferenciar maiúsculas, acentos e espaços
        alvo = {nome_coluna(c): c for c in COLUNAS_MODELO}
        alvo[nome_coluna(col_data)] = col_data
        try:
            df = pd.read_excel(arq, sheet_name="Consulta1",
                               usecols=lambda c: nome_coluna(c) in alvo)
            df = df.rename(columns=lambda c: alvo.get(nome_coluna(c), c))
            df = df.loc[:, ~df.columns.duplicated()]
            achadas = [c for c in COLUNAS_MODELO if c in df.columns]
            if achadas:
                usada = achadas[0]                         # a de maior prioridade
                rotulo = usada + (" (tinha as duas)" if len(achadas) > 1 else "")
                usadas_modelo[rotulo] = usadas_modelo.get(rotulo, 0) + 1
                df["Modelo"] = df[usada]
            if "Modelo" not in df.columns:
                colunas = [str(c) for c in pd.read_excel(arq, sheet_name="Consulta1", nrows=0).columns]
                parecidas = [c for c in colunas if "model" in normaliza(c)]
                # (aceitos: Modelo ou Modelo_classificado)
                dica = f" Colunas parecidas: {parecidas}." if parecidas else ""
                raise LookupError(f"coluna Modelo/Modelo_classificado não encontrada na Consulta1.{dica} "
                                  f"Colunas existentes ({len(colunas)}): {colunas[:20]}"
                                  f"{' …' if len(colunas) > 20 else ''}")
            if col_data not in df.columns:
                erros.append((str(arq), f"sem coluna {col_data} (não entra na tabela de meses)"))
                df[col_data] = pd.NaT
            df["pasta_origem"] = arq.parent.name
            frames.append(df[["Modelo", col_data, "pasta_origem"]])
        except LookupError as e:
            erros.append((str(arq), str(e)))
        except ValueError as e:
            if "worksheet" in str(e).lower() or "consulta1" in str(e).lower():
                try:
                    abas = pd.ExcelFile(arq).sheet_names
                except Exception:
                    abas = "?"
                erros.append((str(arq), f"sem aba Consulta1. Abas existentes: {abas}"))
            else:
                erros.append((str(arq), f"erro ao ler: {e}"))
        except Exception as e:
            erros.append((str(arq), f"erro ao ler: {e}"))

    dados = (pd.concat(frames, ignore_index=True) if frames
             else pd.DataFrame(columns=["Modelo", col_data, "pasta_origem"]))

    print(f"NCMs (pastas): {len(todos_ncm)} | arquivos lidos: {len(frames)} | linhas: {len(dados):,} "
          f"| ignorados (nome != pasta): {len(ignorados)}")
    if usadas_modelo:
        print("Coluna de modelo usada: " + " | ".join(f"{k}: {v} arquivo(s)" for k, v in usadas_modelo.items()))
    for caminho, msg in erros:
        print(f"  ! {caminho}: {msg}")
    if not todos_ncm:
        print(f"  ! Nenhum arquivo com nome igual ao da pasta — {pais} foi pulado.")
        return None
    if not frames:
        print(f"  ! Nenhum arquivo lido com sucesso — {pais} foi pulado (veja os '!' acima).")
        return None

    # 2) Resumo de preenchimento da coluna Modelo por NCM (inclui NCMs sem linhas)
    preenchido = dados["Modelo"].notna() & (dados["Modelo"].astype(str).str.strip() != "")
    resumo = (dados.assign(preenchido=preenchido)
              .groupby("pasta_origem")["preenchido"]
              .agg(total_linhas="size", com_dados="sum")
              .reindex(sorted(set(todos_ncm)), fill_value=0)
              .rename_axis("NCM").reset_index())
    resumo["sem_dados"] = resumo["total_linhas"] - resumo["com_dados"]
    tot = resumo["total_linhas"].where(resumo["total_linhas"] > 0)
    resumo["pct_preenchido"] = (resumo["com_dados"] / tot * 100).round(2)
    resumo["pct_nao_preenchido"] = (100 - resumo["pct_preenchido"]).round(2)

    # 3) Meses com dados por NCM (coluna de data de dentro dos arquivos)
    tabela_meses = tabela_meses_dados(dados, coluna_data=col_data, todos_ncm=todos_ncm)

    # 4) HTML + PDF na .aux
    PASTA_AUX.mkdir(parents=True, exist_ok=True)
    caminho_html = gerar_html(resumo, PASTA_AUX / f"{NOME_BASE}_{pais}.html",
                              tabela_meses=tabela_meses, pais=pais)
    print(caminho_html)
    gerar_pdf(caminho_html)
    return {"dados": dados, "resumo": resumo, "tabela_meses": tabela_meses, "erros": erros}


resultados = {pais: processar_pais(pais) for pais in PAISES}
