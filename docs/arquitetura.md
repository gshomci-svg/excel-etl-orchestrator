# Arquitetura

## Estrutura de pastas (ambiente de dados)

```
<pasta de dados>/
├── Atualizar_Importacoes.bat
├── .scripts/                     # código (ou scripts/)
├── .temp/                        # entrada: {país}_*.xlsx
├── .aux/                         # saída: relatórios HTML/PDF e logs/
├── .backup/ultima_execucao/      # backup da última execução
├── Brasil/
│   ├── 2026/11/<NCM>/Base_<NCM>_<AAAAMM>.xlsx     # pastas de ano (histórico)
│   └── 1.Normalização/<NCM>/<NCM>.xlsx           # aba Consulta1 (Power Query)
└── Argentina/
    ├── 2026/11/Operacoes_<ano>_<mês>_<NCM>.xlsx
    └── 1.Normalização/<NCM>/<NCM>.xlsx
```

## Fluxo de execução

`Atualizar_Importacoes.bat` → `painel_atualizacao.pyw` → `rodar_organizadores.py`, que executa em ordem, cada etapa em processo separado:

1. **Backup** — `backup_execucao.iniciar_execucao()` substitui o backup anterior e abre o desta execução; toda a saída vai também para `.aux/logs/<data>_<usuário>.txt`.
2. **Organizadores** — um por país com arquivo na `.temp` (prefixo do nome = país).
3. **Atualização da 1.Normalização** — `atualizar_normalizacao.py` (simulada com `IMPORTACOES_DEMO=1`).
4. **Relatórios** — `pipeline_normalizacao.py`, **somente se a etapa 3 terminou com sucesso**.

O orquestrador termina com código ≠ 0 se alguma etapa não terminar em `ok`; o painel usa isso para mostrar o resultado.

## Organizadores

| | Brasil | Argentina |
|---|---|---|
| Aba lida | `Sheet1` | primeira aba |
| Período | `Ano/Mês da Operação` (AAAAMM) | `Data` (data, `dd/mm/aaaa` ou serial do Excel) |
| NCM | `NCM` | `NCM-SIM` (limpo: `8471.30.12` → `84713012`) |
| Destino | `Brasil/ano/mês/NCM/Base_NCM_AAAAMM.xlsx` | `Argentina/ano/mês/Operacoes_ano_mês_NCM.xlsx` |
| Extra | DE-PARA de nomes de colunas (`Valor FOB Total (Soma)` → `Valor FOB Total`) | modo `SIMULAR` |

**Deduplicação:** cada linha vira uma chave com **todas** as colunas, normalizadas só para comparação (vazio = NaN, números arredondados em 6 casas, datas em ISO, textos sem espaços nas pontas). Só entram linhas cuja chave não existe no arquivo de destino.

## Atualização da 1.Normalização

1. **Espera do OneDrive:** para cada Excel das pastas de ano, `CfGetPlaceholderInfo` (`cldapi.dll`) informa se o arquivo está sincronizado. Arquivos novos ainda não enviados aparecem como "fora do OneDrive". Verificação a cada 20 s, margem de 60 s após sincronizar, desistência em 20 min (sem atualizar).
2. **Por arquivo:** se estiver travado por outro programa, é pulado; senão, é copiado para uma pasta temporária local, aberto numa instância invisível do Excel (`DispatchEx`), `RefreshAll` com consultas em primeiro plano, `CalculateUntilAsyncQueriesDone`, salvo, fechado e o conteúdo é copiado de volta ao original (mesmo arquivo para o SharePoint).
3. **Excel ocupado:** chamadas recusadas (`RPC_E_CALL_REJECTED`, `RPC_E_SERVERCALL_RETRYLATER`) são repetidas por até ~60 s; no fim, só a instância criada pelo script é encerrada se não responder.

## Relatórios

- Coluna de modelo: `Modelo_classificado` ou `Modelo`; se houver as duas, vale `Modelo_classificado`.
- Preenchimento por NCM (total, com e sem modelo, %), NCMs sem linhas lidas no fim da tabela.
- Meses com dados: do mês atual (1ª coluna) até o mês mais antigo com registro; HTML com rolagem horizontal dupla, PDF com os 12 mais recentes.
- PDF: o HTML aberto com `#pdf` vira 3 folhas A4 fixas; um script reduz o conteúdo de cada folha se não couber. Gerado por Edge/Chrome headless.

## Backup e desfazer

`.backup/ultima_execucao/`:

| Arquivo | Conteúdo |
|---|---|
| `execucao.json` | id, início, usuário, computador, log |
| `manifesto.jsonl` | uma linha por arquivo mexido: caminho relativo + `alterado`/`criado` |
| `arquivos/` | cópias dos arquivos alterados, na mesma estrutura |
| `desfeito.json` | criado após um desfazer bem-sucedido (bloqueia repetir) |

`proteger(caminho)` é chamado **antes** de cada gravação. Desfazer percorre o manifesto de trás para frente: restaura alterados, apaga criados e remove pastas que ficaram vazias.

## Painel

- Etapas reconhecidas pelos cabeçalhos `=====` do log.
- **Previsão:** mediana das últimas 10 execuções em `.aux/logs/tempos_execucoes.json` (backup, segundos por arquivo da `.temp`, espera do OneDrive, segundos por arquivo da 1.Normalização, relatórios); na etapa 3, ritmo real `tempo decorrido / arquivos concluídos × restantes`.
- Avisos (linhas com `!`) não marcam falha; o resultado final vem do código de saída do processo.

## Incluir um novo país

1. Criar `<País>/1.Normalização/<NCM>/<NCM>.xlsx` com a consulta `Consulta1`.
2. Criar `scripts/organizador_<país>_temp.py` a partir de um existente (aba, colunas, `PREFIXO_PAIS`, destino).
3. Incluir o país em `ORGANIZADORES` (`rodar_organizadores.py`), `PAISES` (`atualizar_normalizacao.py` e `pipeline_normalizacao.py`) e `COLUNA_DATA` (`pipeline_normalizacao.py`).
