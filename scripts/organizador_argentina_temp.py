"""
Organizador Argentina — convertido de organizar_argentina_temp.ipynb

Lê os Excel da pasta .temp que COMEÇAM COM "argentina", separa as linhas por Data (ano/mês)
e NCM-SIM e grava em Argentina/<ano>/<mês>/, um arquivo por NCM.
- Se o arquivo do NCM/mês ainda não existe, ele é criado.
- Se já existe, só as linhas novas são acrescentadas no final. Uma linha conta como repetida
  quando TODAS as colunas são iguais. Os dados antigos nunca são apagados.
- Rodar de novo com os mesmos arquivos na .temp não duplica nada.
"""
import re
import unicodedata
import os
from pathlib import Path

import pandas as pd

# Backup da última execução (permite "Desfazer última execução" no painel)
try:
    from backup_execucao import proteger
except Exception:                       # sem o módulo, segue sem backup
    def proteger(caminho):
        pass

# ===================== 1. CONFIGURAÇÃO =====================
try:
    PASTA_SCRIPTS = Path(__file__).resolve().parent
except NameError:
    PASTA_SCRIPTS = Path.cwd()
# Se os scripts estiverem em Importações\.scripts, a base é a pasta de cima
PASTA_BASE = PASTA_SCRIPTS.parent if PASTA_SCRIPTS.name.lower() in (".scripts", "scripts") else PASTA_SCRIPTS
if os.environ.get("IMPORTACOES_BASE"):          # permite apontar para outra pasta (ex.: dados de demonstração)
    PASTA_BASE = Path(os.environ["IMPORTACOES_BASE"]).resolve()

PASTA_RAIZ = PASTA_BASE / "Argentina"
PASTA_TEMP = PASTA_BASE / ".temp"

PREFIXO_PAIS = "argentina"        # só processa arquivos da .temp cujo nome começa com isto
ABA = 0                           # nome ou índice da aba a ler (0 = primeira)
COL_NCM = "NCM-SIM"
COL_DATA = "Data"
PREFIXO_ARQUIVO = "Operacoes"     # nome final: Operacoes_<ano>_<mes>_<ncm>.xlsx
DATA_DIA_PRIMEIRO = True          # True se datas em texto vierem como dd/mm/aaaa
SIMULAR = False                   # True = só mostra o que faria, sem gravar nada
# ===========================================================


# ===================== 2. FUNÇÕES AUXILIARES =====================
def normaliza_nome(txt: str) -> str:
    """minúsculas e sem acento, para comparar o início do nome do arquivo."""
    txt = unicodedata.normalize("NFKD", txt.strip().lower())
    return "".join(c for c in txt if not unicodedata.combining(c))


def limpar_ncm(x):
    """NCM em texto limpo, usado no nome do arquivo (8471.30.12 -> 84713012)."""
    if pd.isna(x):
        return None
    s = re.sub(r"\.0$", "", str(x).strip())
    s = re.sub(r"[^0-9A-Za-z]", "", s)
    return s or None


def converter_datas(serie: pd.Series) -> pd.Series:
    """Converte a coluna Data para datas, só para separar por ano/mês (o dado salvo não muda).

    Aceita data do Excel, texto dd/mm/aaaa e número serial do Excel, inclusive como texto
    (ex.: 46176 ou "46176" -> 03/06/2026).
    """
    num = pd.to_numeric(serie.astype(str).str.strip().str.replace(",", ".", regex=False), errors="coerce")
    serial = num.where(num.between(20000, 80000))
    por_serial = pd.to_datetime(serial, unit="D", origin="1899-12-30")
    por_texto = pd.to_datetime(serie.where(serial.isna()), dayfirst=DATA_DIA_PRIMEIRO, errors="coerce")
    return por_serial.fillna(por_texto)


def normalizar_valor(valor):
    """Padroniza um valor só para comparação, sem alterar o dado salvo.
    Evita falsas diferenças como 10 / 10.0 / "10", ou célula vazia e NaN."""
    if pd.isna(valor):
        return ""
    if isinstance(valor, pd.Timestamp):
        return valor.isoformat()
    texto = str(valor).strip()
    try:
        return repr(round(float(texto), 6))
    except ValueError:
        return texto


def gerar_chaves(df, colunas):
    """Uma chave por linha, considerando todas as colunas informadas."""
    valores = [df[c].map(normalizar_valor) for c in colunas]
    return pd.Series(list(zip(*valores)), index=df.index, dtype=object)


def ler_excel(caminho):
    df = pd.read_excel(caminho, sheet_name=ABA, dtype={COL_NCM: str})
    df.columns = df.columns.astype(str).str.strip()
    return df


def organizar_planilhas():
    if not PASTA_RAIZ.exists():
        raise FileNotFoundError(f"Pasta não encontrada: {PASTA_RAIZ}")
    if not PASTA_TEMP.exists():
        raise FileNotFoundError(f"Pasta '{PASTA_TEMP}' não encontrada.")

    # ===================== 3. ARQUIVOS DA ARGENTINA NA .temp =====================
    arquivos_novos = sorted(
        f for f in PASTA_TEMP.iterdir()
        if f.is_file() and f.suffix.lower() in (".xlsx", ".xlsm") and not f.name.startswith("~$")
        and normaliza_nome(f.name).startswith(PREFIXO_PAIS)
    )
    print(f"{len(arquivos_novos)} arquivo(s) da Argentina na .temp:")
    for f in arquivos_novos:
        print("  -", f.name)

    # ===================== 4. PROCESSAMENTO =====================
    log = []   # (origem, ano, mes, ncm, acao, linhas_novas, linhas_ignoradas, arquivo)

    for caminho_arquivo in arquivos_novos:
        print(f"\nProcessando origem: {caminho_arquivo.name}")
        try:
            df_novo = ler_excel(caminho_arquivo)

            faltando = [c for c in (COL_NCM, COL_DATA) if c not in df_novo.columns]
            if faltando:
                print(f"   -> IGNORADO: colunas não encontradas {faltando}")
                continue

            datas = converter_datas(df_novo[COL_DATA])
            ncms = df_novo[COL_NCM].map(limpar_ncm)
            validas = datas.notna() & ncms.notna()
            if (~validas).sum():
                print(f"   -> {(~validas).sum()} linha(s) sem Data ou NCM válidos foram ignoradas")

            df_novo = df_novo[validas]
            chaves_grupo = pd.DataFrame({"ano": datas[validas].dt.year,
                                         "mes": datas[validas].dt.month,
                                         "ncm": ncms[validas]}, index=df_novo.index)

            for (ano, mes, ncm), idx in chaves_grupo.groupby(["ano", "mes", "ncm"]).groups.items():
                ano, mes = int(ano), int(mes)
                df_final = df_novo.loc[idx]

                pasta = PASTA_RAIZ / str(ano) / f"{mes:02d}"
                arquivo = pasta / f"{PREFIXO_ARQUIVO}_{ano}_{mes:02d}_{ncm}.xlsx"

                # --- Arquivo ainda não existe: cria ---
                if not arquivo.exists():
                    if not SIMULAR:
                        pasta.mkdir(parents=True, exist_ok=True)
                        proteger(arquivo)
                        df_final.to_excel(arquivo, index=False)
                    print(f"   -> Criado: {arquivo.name} ({len(df_final)} linha(s))")
                    log.append((caminho_arquivo.name, ano, mes, ncm, "criado", len(df_final), 0, arquivo))
                    continue

                # --- Arquivo já existe: acrescenta só o que é novo ---
                df_existente = ler_excel(arquivo)
                colunas = list(df_existente.columns) + [c for c in df_final.columns if c not in df_existente.columns]
                df_existente = df_existente.reindex(columns=colunas)
                df_candidatos = df_final.reindex(columns=colunas)

                ja_existe = gerar_chaves(df_candidatos, colunas).isin(set(gerar_chaves(df_existente, colunas)))
                df_acrescentar = df_candidatos[~ja_existe]
                ignoradas = int(ja_existe.sum())

                if df_acrescentar.empty:
                    print(f"   -> Sem novidades em {arquivo.name} ({ignoradas} já existente(s))")
                    log.append((caminho_arquivo.name, ano, mes, ncm, "sem novidades", 0, ignoradas, arquivo))
                    continue

                if not SIMULAR:
                    proteger(arquivo)
                    pd.concat([df_existente, df_acrescentar], ignore_index=True).to_excel(arquivo, index=False)
                print(f"   -> {arquivo.name}: {len(df_acrescentar)} acrescentada(s), {ignoradas} ignorada(s)")
                log.append((caminho_arquivo.name, ano, mes, ncm, "atualizado", len(df_acrescentar), ignoradas, arquivo))

        except PermissionError as e:
            print(f"   -> ERRO de permissão (algum arquivo está aberto no Excel?): {e}")
        except Exception as e:
            print(f"   -> ERRO em {caminho_arquivo.name}: {e}")

    print("\n" + "=" * 40)
    print("SIMULAÇÃO — nada foi gravado" if SIMULAR else "CONCLUÍDO! Dados sincronizados.")
    print("=" * 40)

    # ===================== 5. RESUMO =====================
    resumo_log = pd.DataFrame(log, columns=["Origem", "Ano", "Mês", "NCM", "Ação",
                                            "Linhas novas", "Linhas já existentes", "Arquivo"])
    if len(resumo_log):
        por_acao = (resumo_log.groupby("Ação")[["Linhas novas", "Linhas já existentes"]].sum()
                    .assign(Arquivos=resumo_log["Ação"].value_counts()))
        print("\nResumo por ação:")
        print(por_acao.to_string())
        print("\nDetalhe:")
        print(resumo_log.drop(columns="Arquivo").to_string(index=False))
    return resumo_log


if __name__ == "__main__":
    organizar_planilhas()
