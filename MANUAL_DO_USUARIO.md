# Manual do Usuario

## Fluxo operacional recomendado

1. **Cadastre os ativos** em `ATIVOS`.
   - Informe ticker, nome, categoria, segmento, setor, gestor, administrador, classe, pais e moeda.
   - Use os menus suspensos para manter padronizacao.

2. **Defina metas de alocacao** em `METAS_ALOCACAO`.
   - Informe apenas o peso alvo.
   - A aba `ALOCACAO` calcula automaticamente peso atual, diferenca, valor necessario, quantidade e prioridade.

3. **Lance movimentacoes** em `MOVIMENTACOES`.
   - Todas as compras, vendas, subscricoes, bonificacoes, grupamentos, desdobramentos, transferencias e ajustes devem ser registrados aqui.
   - Nenhuma posicao deve ser digitada manualmente em `POSICAO_ATUAL`.

4. **Atualize precos** em `PRECOS`.
   - O campo `Preco Atual` pode ser preenchido manualmente.
   - A coluna `Formula/Endpoint Futuro` prepara a substituicao por GOOGLEFINANCE ou APIs.

5. **Lance dividendos** em `DIVIDENDOS`.
   - Informe data, ticker, valor por cota, quantidade elegivel e valor recebido.
   - Os indicadores de dividendos mensal, anual, acumulado, DY e YOC sao calculados automaticamente.

6. **Analise a carteira**.
   - `POSICAO_ATUAL`: consolidacao por ativo.
   - `KPI_ENGINE`: patrimonio, retorno, yields, CAGR, volatilidade e concentracao.
   - `DASHBOARD_EXECUTIVO`: visao institucional.
   - `DASHBOARD_DIVERSIFICACAO`: concentracao e semaforos.

7. **Simule aportes e FIRE**.
   - `SIMULADOR_APORTES`: distribui o aporte entre ativos subalocados.
   - `FIRE`: calcula patrimonio alvo, renda passiva e tempo ate independencia financeira.
   - `PROJECOES`: cenarios de 1, 5, 10, 20 e 30 anos.

## Convencoes visuais

- Campos editaveis ficam destacados em bege.
- Formulas ficam protegidas para evitar edicoes acidentais.
- Dashboards usam layout escuro, cards e graficos.
- Alertas de diversificacao usam semaforo: verde, amarelo e vermelho.

## Cuidados de uso

- Registre eventos societarios como impacto liquido de quantidade.
- Padronize tickers exatamente como cadastrados em `ATIVOS`.
- Revise importacoes apos abrir no Google Sheets, pois validacoes/protecao podem variar entre Excel e Sheets.
