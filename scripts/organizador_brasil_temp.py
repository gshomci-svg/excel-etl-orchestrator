"""
Organizador Brasil — convertido de organizador_brasil_temp.ipynb

Lê os Excel da pasta .temp que COMEÇAM COM "brasil" e grava em Brasil/<ano>/<mês>/<NCM>/,
um arquivo por NCM e mês. Se o arquivo já existir, acrescenta só as linhas novas
(uma linha é repetida quando TODAS as colunas são iguais). Dados antigos nunca são apagados.
"""
import os
import sys
import unicodedata
from pathlib import Path

import pandas as pd

# Backup da última execução (permite "Desfazer última execução" no painel)
try:
    from backup_execucao import proteger
except Exception:                       # sem o módulo, segue sem backup
    def proteger(caminho):
        pass

PREFIXO_PAIS = "brasil"   # só processa arquivos da .temp cujo nome começa com isto

DE_PARA = {
    'Valor FOB Total (Soma)': 'Valor FOB Total',
    'Valor FOB Unitário (Média)': 'Valor FOB Unitário',
    'Valor CIF Unit. (Média)': 'Valor CIF Unit.',
    'Valor CIF Total (Soma)': 'Valor CIF Total',
    'Valor Frete Total (Soma)': 'Valor Frete Total',
    'Valor Frete Unit. (Média)': 'Valor Frete Unit.',
    'Valor Seguro Total (Soma)': 'Valor Seguro Total',
    'Valor Seguro Unit. (Média)': 'Valor Seguro Unit.',
    'Quantidade importada (Soma)': 'Quantidade importada',
    'Peso Líquido (Soma)': 'Peso Líquido',
}


def normaliza_nome(txt: str) -> str:
    """minúsculas e sem acento, para comparar o início do nome do arquivo."""
    txt = unicodedata.normalize("NFKD", txt.strip().lower())
    return "".join(c for c in txt if not unicodedata.combining(c))


def padronizar_colunas(df):
    """Renomeia as colunas DE para PARA.

    Se as duas existirem no mesmo arquivo, junta numa só: os vazios
    da coluna PARA são preenchidos com os valores da coluna DE.
    """
    df = df.rename(columns=lambda c: c.strip() if isinstance(c, str) else c)
    for de, para in DE_PARA.items():
        if de not in df.columns:
            continue
        if para in df.columns:
            df[para] = df[para].combine_first(df[de])
            df = df.drop(columns=de)
        else:
            df = df.rename(columns={de: para})
    return df


def normalizar_valor(valor):
    """Padroniza um valor para comparação, sem alterar o dado salvo.

    Evita falsas diferenças causadas pela leitura do Excel,
    como 10, 10.0 e "10", ou célula vazia e NaN.
    """
    if pd.isna(valor):
        return ''
    if isinstance(valor, pd.Timestamp):
        return valor.isoformat()

    texto = str(valor).strip()
    try:
        return repr(round(float(texto), 6))
    except ValueError:
        return texto


def gerar_chaves(df, colunas):
    """Gera uma chave por linha, considerando todas as colunas informadas."""
    valores = [df[coluna].map(normalizar_valor) for coluna in colunas]
    return pd.Series(list(zip(*valores)), index=df.index, dtype=object)


def organizar_planilhas():
    if getattr(sys, 'frozen', False):
        diretorio_atual = Path(sys.executable).parent
    else:
        try:
            diretorio_atual = Path(__file__).parent
        except NameError:
            diretorio_atual = Path(os.getcwd())
    # Se os scripts estiverem em Importações\.scripts, a base é a pasta de cima
    if diretorio_atual.name.lower() in ('.scripts', 'scripts'):
        diretorio_atual = diretorio_atual.parent
    if os.environ.get('IMPORTACOES_BASE'):       # pasta de dados alternativa (ex.: demonstração)
        diretorio_atual = Path(os.environ['IMPORTACOES_BASE']).resolve()

    pasta_temp = diretorio_atual / '.temp'
    pasta_brasil = diretorio_atual / 'Brasil'
    coluna_periodo = 'Ano/Mês da Operação'
    coluna_ncm = 'NCM'
    nome_da_aba = 'Sheet1'

    if not pasta_temp.exists():
        print(f"ERRO: Pasta '{pasta_temp}' não encontrada.")
        return

    pasta_brasil.mkdir(parents=True, exist_ok=True)
    arquivos_novos = sorted(
        f for f in pasta_temp.iterdir()
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$')
        and normaliza_nome(f.name).startswith(PREFIXO_PAIS)
    )
    print(f"{len(arquivos_novos)} arquivo(s) do Brasil na .temp")

    for caminho_arquivo in arquivos_novos:
        print(f'\nProcessando origem: {caminho_arquivo.name}')
        try:
            df_novo = pd.read_excel(caminho_arquivo, sheet_name=nome_da_aba)
            df_novo = padronizar_colunas(df_novo)
            df_novo[coluna_periodo] = df_novo[coluna_periodo].astype(str).str.strip()
            df_novo[coluna_ncm] = df_novo[coluna_ncm].astype(str).str.strip()

            for periodo in df_novo[coluna_periodo].unique():
                if periodo.lower() == 'nan' or len(periodo) < 6:
                    continue

                df_mes = df_novo[df_novo[coluna_periodo] == periodo]
                for ncm in df_mes[coluna_ncm].unique():
                    if ncm.lower() == 'nan' or ncm == '':
                        continue

                    df_final_para_salvar = df_mes[df_mes[coluna_ncm] == ncm]

                    ano, mes = periodo[:4], periodo[4:6]
                    caminho_destino = pasta_brasil / ano / mes / ncm
                    caminho_destino.mkdir(parents=True, exist_ok=True)

                    # --- LÓGICA DE VERIFICAÇÃO DE ARQUIVO EXISTENTE ---
                    arquivos_na_pasta = list(caminho_destino.glob('*.xlsx'))

                    if arquivos_na_pasta:
                        # Se já existe arquivo, pegamos o primeiro encontrado
                        caminho_existente = arquivos_na_pasta[0]

                        df_existente = pd.read_excel(caminho_existente)
                        df_existente = padronizar_colunas(df_existente)
                        df_existente[coluna_periodo] = df_existente[coluna_periodo].astype(str).str.strip()
                        df_existente[coluna_ncm] = df_existente[coluna_ncm].astype(str).str.strip()

                        # Mantém as colunas do arquivo antigo e adiciona as novas ao final
                        colunas = list(df_existente.columns) + [
                            c for c in df_final_para_salvar.columns if c not in df_existente.columns
                        ]
                        df_existente = df_existente.reindex(columns=colunas)
                        df_candidatos = df_final_para_salvar.reindex(columns=colunas)

                        # Uma linha só é repetida se TODAS as colunas forem iguais
                        chaves_existentes = set(gerar_chaves(df_existente, colunas))
                        linha_ja_existe = gerar_chaves(df_candidatos, colunas).isin(chaves_existentes)
                        df_para_acrescentar = df_candidatos[~linha_ja_existe]

                        ignoradas = int(linha_ja_existe.sum())
                        if df_para_acrescentar.empty:
                            print(f"   -> Sem novidades em {caminho_existente.name} "
                                  f"({ignoradas} linha(s) já existente(s))")
                            continue

                        # Acrescenta abaixo dos dados antigos, sem removê-los
                        df_atualizado = pd.concat([df_existente, df_para_acrescentar], ignore_index=True)
                        proteger(caminho_existente)
                        df_atualizado.to_excel(caminho_existente, index=False)
                        print(f"   -> {caminho_existente.name}: {len(df_para_acrescentar)} linha(s) "
                              f"acrescentada(s), {ignoradas} já existente(s) ignorada(s)")
                    else:
                        # Se a pasta está vazia, cria um arquivo novo com o nome padrão
                        nome_novo = f"Base_{ncm}_{periodo}.xlsx"
                        proteger(caminho_destino / nome_novo)
                        df_final_para_salvar.to_excel(caminho_destino / nome_novo, index=False)
                        print(f"   -> Criado novo arquivo: {nome_novo}")

        except PermissionError as e:
            print(f"   -> ERRO de permissão (algum arquivo está aberto no Excel?): {e}")
        except Exception as e:
            print(f"   -> ERRO em {caminho_arquivo.name}: {e}")

    print("\n" + "=" * 40 + "\nCONCLUÍDO! Dados sincronizados.\n" + "=" * 40)
    # Só pausa quando roda como .exe (janela fecharia sozinha); no Python/rodar_organizadores não trava
    if getattr(sys, 'frozen', False):
        input("Pressione Enter para sair...")


if __name__ == "__main__":
    organizar_planilhas()
