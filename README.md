# excel-etl-orchestrator

![testes](https://github.com/gshomci-svg/excel-etl-orchestrator/actions/workflows/testes.yml/badge.svg)

Orquestrador ETL em Python para ambientes baseados em **Excel + OneDrive/SharePoint**: carga **incremental e idempotente** (sem duplicar registros), espera da **sincronização do OneDrive**, atualização de consultas **Power Query via automação COM**, relatórios **HTML/PDF**, **painel desktop** com previsão de término e **backup com "desfazer"** da última execução — tudo com **um clique**.

**Caso de uso implementado:** o ciclo mensal de dados de comércio exterior de vários países da América Latina — extrações brutas organizadas por **mês × código de produto (NCM)**, consolidadas em planilhas Power Query e acompanhadas por um relatório de qualidade de preenchimento.

> Todos os dados deste repositório são **fictícios**, gerados por `exemplos/gerar_dados_exemplo.py`. Nenhum dado real é versionado.

<p align="center"><img src="docs/img/painel.png" width="760" alt="Painel de atualização"></p>

---

## O problema (caso de uso)

Extrações de comércio exterior chegam em lotes (vários NCMs e meses misturados, layouts diferentes por país). Antes, era preciso separar tudo à mão em pastas por ano/mês/NCM, evitar duplicidades, abrir dezenas de Excel para atualizar consultas do Power Query e conferir quais NCMs estavam com a classificação de modelo em dia.

## A solução

| Etapa | O que acontece |
|---|---|
| **1. Backup** | Abre o backup da execução: antes de qualquer arquivo ser alterado, a versão anterior é guardada (permite **desfazer**). |
| **2. Organização** | Um organizador por país separa as extrações por mês e NCM, padroniza nomes de colunas e **acrescenta só linhas novas** (deduplicação por todas as colunas, imune a `10` × `10.0` × `"10"`). |
| **3. Atualização** | Espera o **OneDrive terminar de sincronizar** (lendo o estado de cada arquivo na API do Windows) e atualiza as consultas Power Query de cada Excel via **automação COM**, numa cópia local. |
| **4. Relatórios** | Calcula o % de preenchimento do modelo por NCM e os meses com dados, e gera **HTML + PDF A4** em layout executivo. Só roda se a etapa 3 deu certo. |

```mermaid
flowchart TD
    A[".temp<br/>{país}_*.xlsx"] --> P["Atualizar_Importacoes.bat<br/>(clique duplo → painel)"]
    P --> B["1 · Backup da execução<br/>.backup/ultima_execucao"]
    B --> O["2 · Organizadores por país<br/>Brasil · Argentina · …"]
    O --> Y["Pastas de ano<br/>País/ano/mês · 1 arquivo por NCM"]
    Y -->|OneDrive → SharePoint| U["3 · atualizar_normalizacao<br/>espera sync · Excel COM em cópia local"]
    U --> N["País/1.Normalização/NCM.xlsx<br/>aba Consulta1 (Power Query)"]
    N -->|só se a etapa 3 deu certo| R["4 · pipeline_normalizacao<br/>historico_ncm · gerar_html_preenchimento"]
    R --> X[".aux<br/>HTML + PDF por país · logs"]
```

## Relatório gerado

<p align="center"><img src="docs/img/relatorio_resumo.png" width="760" alt="Resumo do relatório"></p>
<p align="center"><img src="docs/img/relatorio_ncm.png" width="760" alt="Preenchimento por NCM"></p>
<p align="center"><img src="docs/img/relatorio_meses.png" width="760" alt="Meses com dados por NCM"></p>

Exemplo completo em PDF: [`docs/exemplo_relatorio.pdf`](docs/exemplo_relatorio.pdf).

---

## Destaques técnicos

- **Idempotência:** rodar de novo com os mesmos arquivos não duplica nada; a comparação normaliza tipos e vazios só para comparar, sem alterar o dado salvo.
- **Sincronização OneDrive sem API externa:** o estado "sincronizado/pendente" de cada arquivo é lido localmente via `cldapi.dll` (Cloud Files API) com `ctypes` — o mesmo que a coluna *Status* do Explorer mostra.
- **Automação do Excel robusta:** instância própria e invisível; repetição automática quando o Excel responde "ocupado" (`RPC_E_CALL_REJECTED`); trabalho em cópia local para evitar travas do OneDrive; o conteúdo volta ao original por cópia, preservando o histórico de versões do SharePoint.
- **Backup e desfazer transacionais:** manifesto gravado arquivo a arquivo (vale mesmo se a execução for interrompida); restaura alterados, apaga criados e impede desfazer duas vezes.
- **Painel desktop (Tkinter):** etapas com ✓/✗, log ao vivo colorido, **previsão de término** (mediana do histórico + ritmo real por arquivo), botões de desfazer e logs.
- **Distribuição sem dor:** um `.bat` cria, na primeira vez, um ambiente Python **local** por computador (uma `.venv` em pasta compartilhada não funciona em outra máquina).
- **Leitura tolerante:** nomes de colunas comparados sem maiúsculas/acentos/espaços; datas em vários formatos (AAAAMM, `dd/mm/aaaa`, ISO e **número serial do Excel, inclusive como texto**); diagnósticos que listam as colunas/abas existentes.
- **Relatório A4 de 3 folhas** gerado pelo Edge/Chrome headless, com ajuste automático de escala para nunca transbordar.

## Rodar a demonstração

Requer Python 3.10+.

```bash
pip install -r requirements.txt
python exemplos/gerar_dados_exemplo.py              # cria exemplos/dados_demo (fictício)
```

**Windows (PowerShell):**
```powershell
$env:IMPORTACOES_BASE = "$PWD\exemplos\dados_demo"
$env:IMPORTACOES_DEMO = "1"                          # simula a etapa do Excel/Power Query
python scripts/rodar_organizadores.py                # ou: pythonw scripts/painel_atualizacao.pyw
```

**Linux/macOS:**
```bash
IMPORTACOES_BASE="$PWD/exemplos/dados_demo" IMPORTACOES_DEMO=1 python scripts/rodar_organizadores.py
```

Os relatórios saem em `exemplos/dados_demo/.aux/`. Para testar o desfazer: `python scripts/backup_execucao.py --desfazer` (com as mesmas variáveis).

## Uso no ambiente real (Windows)

1. Coloque os scripts em `<pasta de dados>/.scripts` (ou `scripts`) e o `Atualizar_Importacoes.bat` na pasta de dados.
2. Salve as extrações na `.temp` com o nome começando pelo país (`brasil_…`, `argentina_…`).
3. Dê dois cliques em `Atualizar_Importacoes.bat` → **Iniciar atualização**.

Requisitos: Windows, Anaconda ou Python 3, Microsoft Excel. A etapa 3 requer `pywin32`.

## Estrutura

```
├── Atualizar_Importacoes.bat        # clique duplo: prepara o Python local e abre o painel
├── scripts/
│   ├── painel_atualizacao.pyw       # painel Tkinter (etapas, log, previsão, desfazer)
│   ├── rodar_organizadores.py       # orquestrador: log, backup e as 4 etapas
│   ├── backup_execucao.py           # backup da última execução e desfazer
│   ├── organizador_brasil_temp.py   # organizador por país (layout Brasil)
│   ├── organizador_argentina_temp.py# organizador por país (layout Argentina)
│   ├── atualizar_normalizacao.py    # espera o OneDrive e atualiza o Power Query via COM
│   ├── pipeline_normalizacao.py     # métricas de preenchimento por NCM
│   ├── historico_ncm.py             # meses com dados por NCM (janela retroativa)
│   └── gerar_html_preenchimento.py  # relatório HTML + PDF A4
├── exemplos/gerar_dados_exemplo.py  # dados fictícios com a mesma estrutura do real
├── tests/                           # pytest (rodam no GitHub Actions)
└── docs/                            # arquitetura, imagens e PDF de exemplo
```

## Testes

```bash
pip install -r requirements-dev.txt
pytest -q
```

Cobrem: conversão de datas, janela de meses, organização sem duplicidade, padronização de colunas, execução completa + desfazer, e a prioridade `Modelo_classificado` → `Modelo`.

## Configuração

| Variável | Para quê |
|---|---|
| `IMPORTACOES_BASE` | Pasta de dados (padrão: a pasta acima de `scripts/`) |
| `IMPORTACOES_DEMO=1` | Simula a etapa do Excel/Power Query |
| `IMPORTACOES_ORG` / `IMPORTACOES_MARCA` | Textos do cabeçalho do relatório e do painel |

Mais detalhes em [`docs/arquitetura.md`](docs/arquitetura.md).

## Tecnologias

Python · pandas · openpyxl · pywin32 (COM) · ctypes (Windows Cloud Files API) · Tkinter · HTML/CSS · Chrome/Edge headless · pytest · GitHub Actions
