# Documentacao Tecnica

## 1. Arquitetura

A pasta de trabalho segue uma arquitetura em tres camadas:

### INPUT

- `PARAMETROS`: premissas globais de retorno, inflacao, aporte, FIRE e limites de concentracao.
- `ATIVOS`: master data multi-ativo.
- `METAS_ALOCACAO`: pesos alvo por ticker.
- `MOVIMENTACOES`: fato transacional da carteira.
- `DIVIDENDOS`: fato de renda.
- `PRECOS`: precos atuais.
- `PRECOS_HISTORICOS`: estrutura preparada para historico/API.

### PROCESSAMENTO

- `POSICAO_ATUAL`: quantidade, preco medio, preco atual, valor investido, mercado, lucro, participacao, DY e YOC.
- `HISTORICO_MENSAL`: evolucao patrimonial, aportes, dividendos e rentabilidade acumulada.
- `KPI_ENGINE`: camada semantica dos KPIs executivos.
- `CALC_DIVERSIFICACAO`: concentracao por ativo, setor, segmento e classe.
- `ALOCACAO`: rebalanceamento.
- `SIMULADOR_APORTES`: distribuicao sugerida de aportes.
- `FIRE`: independencia financeira.
- `PROJECOES`: horizontes de longo prazo.

### VISUALIZACAO

- `DASHBOARD_EXECUTIVO`
- `DASHBOARD_DIVERSIFICACAO`

Os dashboards nao dependem diretamente das abas de input; eles consomem as abas de processamento.

## 2. Modelo de dados

`MOVIMENTACOES` e a tabela fato principal. A posicao consolidada e derivada dela por ticker e operacao. `ATIVOS` funciona como dimensao mestre para enriquecer os calculos com classe, setor, segmento, pais e moeda.

## 3. Regras de calculo

- **Quantidade atual**: entradas menos vendas/grupamentos.
- **Preco medio**: custo de aquisicao dividido pela quantidade adquirida elegivel.
- **Valor investido**: quantidade atual multiplicada pelo preco medio.
- **Valor de mercado**: quantidade atual multiplicada pelo preco atual.
- **Retorno total**: considera valor de mercado e dividendos acumulados.
- **Yield on Cost**: dividendos de 12 meses sobre valor investido.
- **Dividend Yield**: dividendos de 12 meses sobre valor de mercado.
- **Concentracao**: participacao relativa no valor de mercado total.

## 4. Protecao e validacao

As abas de calculo e dashboard ficam protegidas. Campos editaveis usam preenchimento claro. Menus suspensos sao alimentados por `LISTAS`, reduzindo erro de digitacao.

## 5. Escalabilidade

O workbook foi dimensionado para:

- 1.000 ativos.
- 5.000 movimentacoes.
- 5.000 registros de dividendos.
- 10.000 registros de precos historicos.

## 6. Integracoes futuras

A estrutura permite integrar precos e indicadores com GOOGLEFINANCE, APIs financeiras, Status Invest, Fundamentus, B3 e Yahoo Finance sem alterar a camada de dashboard.
