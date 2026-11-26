"""
Gera uma pasta de dados FICTÍCIOS com a mesma estrutura do ambiente real, para
demonstrar e testar o projeto sem nenhum dado verdadeiro.

Uso:
    python exemplos/gerar_dados_exemplo.py            # cria exemplos/dados_demo
    python exemplos/gerar_dados_exemplo.py C:/pasta   # cria em outra pasta

Estrutura criada:
    .temp/                         extrações novas (brasil_*.xlsx, argentina_*.xlsx)
    Brasil/2025/... Brasil/2026/   pastas de ano com alguns arquivos já existentes
    Brasil/1.Normalização/NCM/NCM.xlsx      aba Consulta1 (simula o resultado do Power Query)
    Argentina/1.Normalização/NCM/NCM.xlsx

Todos os valores, empresas e modelos são inventados.
"""
import random
import shutil
import sys
from datetime import date
from pathlib import Path

import pandas as pd

SEMENTE = 42
NCMS_BRASIL = ["84713012", "85171231", "87083090", "90181990", "39269090", "73181500"]
NCMS_ARGENTINA = ["8471.30.12", "8517.12.31", "8708.30.90", "9018.19.90"]
EMPRESAS = [f"Empresa Exemplo {letra} Ltda" for letra in "ABCDEFGH"]
PAISES_ORIGEM = ["China", "Estados Unidos", "Alemanha", "México", "Coreia do Sul", "Índia"]
MODELOS = [f"Modelo {m}" for m in ("Alfa", "Beta", "Gama", "Delta", "Ômega", "Sigma")]


def meses_recentes(n: int) -> list[tuple[int, int]]:
    hoje = date.today()
    a, m, saida = hoje.year, hoje.month, []
    for _ in range(n):
        saida.append((a, m))
        a, m = (a, m - 1) if m > 1 else (a - 1, 12)
    return list(reversed(saida))


def linhas_brasil(rng, ncm, meses, n_por_mes=(3, 9)):
    linhas = []
    for a, m in meses:
        for _ in range(rng.randint(*n_por_mes)):
            qtd = rng.randint(10, 5000)
            fob = round(qtd * rng.uniform(2, 180), 2)
            linhas.append({
                "NCM": ncm,
                "Ano/Mês da Operação": f"{a}{m:02d}",
                "Importador": rng.choice(EMPRESAS),
                "País de Origem": rng.choice(PAISES_ORIGEM),
                "Descrição do Produto": f"Produto genérico {rng.randint(100, 999)}",
                "Valor FOB Total (Soma)": fob,                 # nome antigo: testa o DE-PARA
                "Quantidade importada (Soma)": qtd,
                "Peso Líquido (Soma)": round(qtd * rng.uniform(0.1, 3), 2),
            })
    return linhas


def linhas_argentina(rng, ncm, meses, n_por_mes=(2, 6)):
    linhas = []
    for a, m in meses:
        for _ in range(rng.randint(*n_por_mes)):
            dia = date(a, m, rng.randint(1, 28))
            serial = (dia - date(1899, 12, 30)).days
            linhas.append({
                "NCM-SIM": ncm,
                "Data": str(serial),                           # número do Excel como TEXTO
                "Importador": rng.choice(EMPRESAS),
                "Origen": rng.choice(PAISES_ORIGEM),
                "FOB USD": round(rng.uniform(500, 90000), 2),
                "Cantidad": rng.randint(5, 3000),
            })
    return linhas


def consulta1(rng, linhas, col_data, colunas_modelo, pct_preenchido):
    """Simula a aba Consulta1 (resultado do Power Query) com as colunas de modelo."""
    df = pd.DataFrame(linhas)
    for col in colunas_modelo:
        df[col] = [rng.choice(MODELOS) if rng.random() < pct_preenchido else None for _ in range(len(df))]
    return df


def main(destino: Path):
    rng = random.Random(SEMENTE)
    if destino.exists():
        shutil.rmtree(destino)
    temp = destino / ".temp"
    temp.mkdir(parents=True)
    meses = meses_recentes(14)

    # ---------------- Brasil ----------------
    perfis = [  # (colunas de modelo, % preenchido) — cobre os casos do pipeline
        (["Modelo"], 0.92), (["Modelo_classificado"], 0.75), (["Modelo", "Modelo_classificado"], 0.55),
        (["Modelo"], 0.30), (["Modelo_classificado"], 0.08), ([], 0.0),
    ]
    novas_brasil = []
    for ncm, (cols, pct) in zip(NCMS_BRASIL, perfis):
        historico = linhas_brasil(rng, ncm, meses[:-2])
        # arquivos já existentes nas pastas de ano (como se tivessem sido organizados antes)
        df_hist = pd.DataFrame(historico).rename(columns={"Valor FOB Total (Soma)": "Valor FOB Total",
                                                          "Quantidade importada (Soma)": "Quantidade importada",
                                                          "Peso Líquido (Soma)": "Peso Líquido"})
        for periodo, grupo in df_hist.groupby("Ano/Mês da Operação"):
            pasta = destino / "Brasil" / periodo[:4] / periodo[4:] / ncm
            pasta.mkdir(parents=True, exist_ok=True)
            grupo.to_excel(pasta / f"Base_{ncm}_{periodo}.xlsx", index=False)
        # extração nova: meses recentes + 1 mês repetido (o organizador não deve duplicar)
        recentes = linhas_brasil(rng, ncm, meses[-2:] if rng.random() < 0.7 else meses[-2:-1])
        novas_brasil += recentes + [h for h in historico if h["Ano/Mês da Operação"] == historico[-1]["Ano/Mês da Operação"]]
        # 1.Normalização: simula o Power Query já atualizado (histórico + meses novos)
        pasta_norm = destino / "Brasil" / "1.Normalização" / ncm
        pasta_norm.mkdir(parents=True)
        consulta1(rng, historico + recentes, "Ano/Mês da Operação", cols, pct).to_excel(
            pasta_norm / f"{ncm}.xlsx", sheet_name="Consulta1", index=False)
    # um NCM sem nenhuma linha lida (arquivo sem a aba Consulta1)
    pasta_vazia = destino / "Brasil" / "1.Normalização" / "85044010"
    pasta_vazia.mkdir(parents=True)
    pd.DataFrame({"Observação": ["arquivo ainda não normalizado"]}).to_excel(
        pasta_vazia / "85044010.xlsx", sheet_name="Planilha1", index=False)
    pd.DataFrame(novas_brasil).to_excel(temp / f"brasil_extracao_{meses[-1][0]}{meses[-1][1]:02d}.xlsx",
                                        sheet_name="Sheet1", index=False)

    # ---------------- Argentina ----------------
    novas_arg = []
    for ncm, pct in zip(NCMS_ARGENTINA, (0.85, 0.6, 0.4, 0.15)):
        historico = linhas_argentina(rng, ncm, [m for m in meses[:-1] if rng.random() < 0.85])
        recentes = linhas_argentina(rng, ncm, meses[-1:])
        ncm_limpo = ncm.replace(".", "")
        pasta_norm = destino / "Argentina" / "1.Normalização" / ncm_limpo
        pasta_norm.mkdir(parents=True)
        consulta1(rng, historico + recentes, "Data", ["Modelo"], pct).to_excel(
            pasta_norm / f"{ncm_limpo}.xlsx", sheet_name="Consulta1", index=False)
        novas_arg += recentes
    pd.DataFrame(novas_arg).to_excel(temp / "argentina_extracao.xlsx", index=False)

    # um arquivo de país sem organizador (aparece como "sem país reconhecido")
    pd.DataFrame({"NCM": ["84713012"]}).to_excel(temp / "chile_extracao.xlsx", index=False)

    print(f"Dados fictícios criados em: {destino.resolve()}")
    print("Para rodar a demonstração:")
    print(f'  set IMPORTACOES_BASE={destino.resolve()}   (PowerShell: $env:IMPORTACOES_BASE="{destino.resolve()}")')
    print("  set IMPORTACOES_DEMO=1")
    print("  python scripts/rodar_organizadores.py")


if __name__ == "__main__":
    alvo = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent / "dados_demo"
    main(alvo)
