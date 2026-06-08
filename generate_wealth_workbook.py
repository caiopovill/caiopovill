from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter


OUTPUT_XLSX = Path("FIIs_Dashboard_Profissional_GoogleSheets.xlsx")

DARK = "0B1020"
DARK_2 = "111827"
DARK_3 = "1F2937"
BLUE = "2563EB"
CYAN = "22D3EE"
GREEN = "22C55E"
YELLOW = "FACC15"
RED = "EF4444"
ORANGE = "F97316"
PURPLE = "A855F7"
WHITE = "F8FAFC"
MUTED = "94A3B8"
INPUT_FILL = "FFF7ED"
FORMULA_FILL = "E0F2FE"
HEADER_FILL = "172554"
GRID = "334155"


def money_fmt(currency: str = "R$") -> str:
    return f'"{currency}" #,##0.00;[Red]-"{currency}" #,##0.00'


def percent_fmt() -> str:
    return "0.00%"


def qty_fmt() -> str:
    return "#,##0.0000"


def apply_base_style(ws, dark: bool = False) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center")
    if dark:
        ws.sheet_properties.tabColor = DARK
    else:
        ws.sheet_properties.tabColor = BLUE


def set_widths(ws, widths: dict[str, float]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def style_header_row(ws, row: int = 1, fill: str = HEADER_FILL) -> None:
    thin = Side(color=GRID, style="thin")
    for cell in ws[row]:
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=thin)


def style_input_area(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=INPUT_FILL)
            cell.protection = Protection(locked=False)


def add_table(ws, name: str, ref: str, style: str = "TableStyleMedium2") -> None:
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name=style,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)


def protect_formula_sheet(ws) -> None:
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def title(ws, cell: str, text: str, subtitle: str | None = None) -> None:
    ws[cell] = text
    ws[cell].font = Font(size=18, bold=True, color=WHITE)
    ws[cell].fill = PatternFill("solid", fgColor=DARK)
    ws[cell].alignment = Alignment(vertical="center")
    ws.row_dimensions[int("".join(filter(str.isdigit, cell)))].height = 28
    if subtitle:
        sub = ws.cell(row=ws[cell].row + 1, column=ws[cell].column)
        sub.value = subtitle
        sub.font = Font(size=10, color=MUTED)


def dark_sheet(ws) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = None
    ws.sheet_properties.tabColor = DARK
    for row in range(1, 110):
        for col in range(1, 18):
            cell = ws.cell(row=row, column=col)
            cell.fill = PatternFill("solid", fgColor=DARK)
            cell.font = Font(color=WHITE)


def card(ws, top_left: str, label: str, formula: str, number_format: str, accent: str = BLUE) -> None:
    row = ws[top_left].row
    col = ws[top_left].column
    for r in range(row, row + 3):
        for c in range(col, col + 3):
            ws.cell(r, c).fill = PatternFill("solid", fgColor=DARK_2)
            ws.cell(r, c).border = Border(
                left=Side(color=GRID, style="thin"),
                right=Side(color=GRID, style="thin"),
                top=Side(color=GRID, style="thin"),
                bottom=Side(color=GRID, style="thin"),
            )
    ws.cell(row, col).value = label
    ws.cell(row, col).font = Font(size=9, color=MUTED, bold=True)
    ws.cell(row + 1, col).value = formula
    ws.cell(row + 1, col).font = Font(size=16, color=WHITE, bold=True)
    ws.cell(row + 1, col).number_format = number_format
    ws.cell(row + 2, col).value = "Atualizacao automatica"
    ws.cell(row + 2, col).font = Font(size=8, color=accent)
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 2)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 2)
    ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + 2)


def add_text_rows(ws, start_row: int, rows: list[tuple[str, str]]) -> None:
    r = start_row
    for heading, body in rows:
        ws.cell(r, 1).value = heading
        ws.cell(r, 1).font = Font(bold=True, color=WHITE)
        ws.cell(r, 1).fill = PatternFill("solid", fgColor=HEADER_FILL)
        ws.cell(r, 2).value = body
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
        r += 1


def create_workbook() -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)

    sheet_names = [
        "DIAGNOSTICO_DA_PLANILHA",
        "MANUAL_USUARIO",
        "DOCUMENTACAO_TECNICA",
        "FLUXOGRAMA",
        "MELHORIAS_IMPLEMENTADAS",
        "EVOLUCAO_FUTURA",
        "PARAMETROS",
        "LISTAS",
        "ATIVOS",
        "METAS_ALOCACAO",
        "MOVIMENTACOES",
        "DIVIDENDOS",
        "PRECOS",
        "PRECOS_HISTORICOS",
        "POSICAO_ATUAL",
        "HISTORICO_MENSAL",
        "KPI_ENGINE",
        "CALC_DIVERSIFICACAO",
        "ALOCACAO",
        "SIMULADOR_APORTES",
        "FIRE",
        "PROJECOES",
        "DASHBOARD_EXECUTIVO",
        "DASHBOARD_DIVERSIFICACAO",
    ]
    sheets = {name: wb.create_sheet(name) for name in sheet_names}

    build_diagnostico(sheets["DIAGNOSTICO_DA_PLANILHA"])
    build_manual(sheets["MANUAL_USUARIO"])
    build_documentacao(sheets["DOCUMENTACAO_TECNICA"])
    build_fluxograma(sheets["FLUXOGRAMA"])
    build_melhorias(sheets["MELHORIAS_IMPLEMENTADAS"])
    build_evolucao(sheets["EVOLUCAO_FUTURA"])
    build_parametros(sheets["PARAMETROS"])
    build_listas(sheets["LISTAS"])
    build_ativos(sheets["ATIVOS"])
    build_metas(sheets["METAS_ALOCACAO"])
    build_movimentacoes(sheets["MOVIMENTACOES"])
    build_dividendos(sheets["DIVIDENDOS"])
    build_precos(sheets["PRECOS"])
    build_precos_historicos(sheets["PRECOS_HISTORICOS"])
    build_posicao(sheets["POSICAO_ATUAL"])
    build_historico(sheets["HISTORICO_MENSAL"])
    build_kpi_engine(sheets["KPI_ENGINE"])
    build_calc_diversificacao(sheets["CALC_DIVERSIFICACAO"])
    build_alocacao(sheets["ALOCACAO"])
    build_simulador(sheets["SIMULADOR_APORTES"])
    build_fire(sheets["FIRE"])
    build_projecoes(sheets["PROJECOES"])
    build_dashboard_executivo(sheets["DASHBOARD_EXECUTIVO"])
    build_dashboard_diversificacao(sheets["DASHBOARD_DIVERSIFICACAO"])

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.active = wb.sheetnames.index("DASHBOARD_EXECUTIVO")
    return wb


def build_diagnostico(ws) -> None:
    apply_base_style(ws)
    title(
        ws,
        "A1",
        "DIAGNOSTICO_DA_PLANILHA",
        "Relatorio tecnico de auditoria e premissas da reconstrução institucional.",
    )
    rows = [
        (
            "Status do arquivo original",
            "O workspace nao continha FIIs_Dashboard_Profissional_GoogleSheets.xlsx. A auditoria de abas, formulas, graficos, automacoes e referencias cruzadas reais nao foi tecnicamente possivel. A reconstrucao abaixo foi entregue como nova arquitetura premium, preservando rastreabilidade dessa limitacao.",
        ),
        (
            "Arquitetura atual auditavel",
            "Repositorio inicial continha apenas README.md. Nao havia workbook, scripts de automacao, modelos de dados, formulas ou graficos versionados.",
        ),
        (
            "Problemas encontrados",
            "Ausencia do arquivo-fonte; ausencia de base transacional; ausencia de master data de ativos; inexistencia de motor de calculo versionado; inexistencia de separacao entre input, processamento e visualizacao.",
        ),
        (
            "Riscos de manutencao",
            "Sem fonte versionada, qualquer planilha externa ficaria sujeita a formulas manuais, celulas digitadas em posicoes consolidadas, dashboards apontando diretamente para inputs e quebras silenciosas de referencias.",
        ),
        (
            "Riscos de performance",
            "Workbooks financeiros crescem rapidamente quando usam formulas volateis em colunas inteiras sem arquitetura. A nova versao limita tabelas, centraliza KPIs e usa abas de processamento para reduzir dependencias diretas.",
        ),
        (
            "Limitacoes de escalabilidade",
            "Uma planilha focada apenas em FIIs nao atende multi-ativos, moedas, renda fixa e ativos internacionais. A nova modelagem separa movimentacoes, ativos, precos, metas e dividendos para suportar classes futuras.",
        ),
        (
            "Possiveis erros de calculo",
            "Os maiores riscos historicos em carteiras sao preco medio digitado manualmente, vendas alterando custo medio de forma incorreta, dividendos sem quantidade elegivel, agrupamentos/desdobramentos sem ajuste e dashboards misturando valor investido com valor de mercado.",
        ),
        (
            "Recomendacoes",
            "Usar MOVIMENTACOES como unica fonte da posicao; manter ATIVOS como master data; atualizar PRECOS via API/GOOGLEFINANCE; registrar dividendos em base propria; consolidar KPIs em KPI_ENGINE; proteger formulas; usar validacoes de dados.",
        ),
        (
            "Melhorias implementadas",
            "Arquitetura em tres camadas, banco transacional, master data multi-ativo, posicao automatica, dividendos, rebalanceamento, simulador de aportes, FIRE, projecoes, dashboards escuros, alertas de diversificacao e documentacao interna.",
        ),
        (
            "Impacto esperado",
            "Reducao de erros manuais, melhoria de governanca, maior rastreabilidade, escalabilidade por classe de ativo, capacidade de evoluir para integracoes automaticas e experiencia comparavel a sistemas profissionais de wealth management.",
        ),
    ]
    add_text_rows(ws, 4, rows)
    set_widths(ws, {"A": 30, "B": 120})
    for row in range(4, 4 + len(rows)):
        ws.row_dimensions[row].height = 58
    ws["D4"] = "Camadas"
    ws["D4"].font = Font(bold=True, color=WHITE)
    ws["D4"].fill = PatternFill("solid", fgColor=HEADER_FILL)
    layers = [
        ("INPUT", "ATIVOS, MOVIMENTACOES, DIVIDENDOS, PRECOS, PRECOS_HISTORICOS, METAS_ALOCACAO, PARAMETROS"),
        ("PROCESSAMENTO", "POSICAO_ATUAL, HISTORICO_MENSAL, KPI_ENGINE, CALC_DIVERSIFICACAO, ALOCACAO, SIMULADOR, FIRE, PROJECOES"),
        ("VISUALIZACAO", "DASHBOARD_EXECUTIVO, DASHBOARD_DIVERSIFICACAO"),
    ]
    for i, (layer, desc) in enumerate(layers, 5):
        ws.cell(i, 4).value = layer
        ws.cell(i, 5).value = desc
        ws.cell(i, 4).font = Font(bold=True)
        ws.cell(i, 5).alignment = Alignment(wrap_text=True)
    set_widths(ws, {"D": 18, "E": 70})


def build_manual(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "MANUAL DO USUARIO", "Como operar a plataforma patrimonial.")
    rows = [
        ("1. Cadastre ativos", "Preencha ATIVOS com ticker, nome, categoria, segmento, setor, gestor, administrador, classe, pais e moeda."),
        ("2. Registre movimentacoes", "Use MOVIMENTACOES para compras, vendas, subscricoes, bonificacoes, grupamentos, desdobramentos, transferencias e ajustes. A posicao nunca deve ser digitada manualmente."),
        ("3. Atualize precos", "Preencha PRECOS manualmente ou substitua por GOOGLEFINANCE/API quando disponivel. PRECOS_HISTORICOS prepara a evolucao patrimonial real."),
        ("4. Lance dividendos", "Use DIVIDENDOS com data, ticker, valor por cota, quantidade elegivel e valor recebido."),
        ("5. Defina pesos alvo", "Use METAS_ALOCACAO para informar a alocacao desejada por ativo. ALOCACAO calcula diferencas e prioridades automaticamente."),
        ("6. Simule aportes", "Em SIMULADOR_APORTES, informe o aporte e veja distribuicao sugerida entre os ativos mais subalocados."),
        ("7. Planeje FIRE", "Em FIRE, ajuste patrimonio, aporte mensal, retorno, inflacao, dividend yield, taxa segura de retirada e renda desejada."),
        ("8. Consulte dashboards", "DASHBOARD_EXECUTIVO resume KPIs, evolucao e distribuicoes. DASHBOARD_DIVERSIFICACAO monitora concentracao e alertas."),
        ("9. Protecao", "Celulas de formula estao protegidas. Campos editaveis possuem preenchimento claro em tom bege."),
        ("10. Google Sheets", "Ao importar para Google Sheets, revise validacoes/protecao e substitua formulas de preco por integracoes nativas ou Apps Script."),
    ]
    ws.append(["Etapa", "Instrucao"])
    style_header_row(ws, 4)
    add_text_rows(ws, 5, rows)
    set_widths(ws, {"A": 28, "B": 110})
    for row in range(5, 5 + len(rows)):
        ws.row_dimensions[row].height = 46


def build_documentacao(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "DOCUMENTACAO TECNICA", "Governanca, camadas, bases e formulas principais.")
    rows = [
        ("Modelo de dados", "MOVIMENTACOES e a tabela fato transacional; ATIVOS e a dimensao mestre; PRECOS e PRECOS_HISTORICOS sao dimensoes de mercado; DIVIDENDOS e fato de renda; METAS_ALOCACAO guarda alvos."),
        ("Regra de posicao", "POSICAO_ATUAL calcula quantidade por ticker somando operacoes de entrada e subtraindo vendas/grupamentos. Eventos societarios devem ser registrados como quantidade liquida do evento."),
        ("Regra de custo", "Preco medio usa custo de aquisicao dividido por quantidade adquirida elegivel. Bonificacoes entram com custo zero quando registradas sem valor total."),
        ("Dashboards", "Dashboards leem KPI_ENGINE, HISTORICO_MENSAL, CALC_DIVERSIFICACAO e ALOCACAO. Eles nao apontam diretamente para abas de input."),
        ("Validacoes", "Listas centralizadas em LISTAS alimentam menus suspensos de categoria, operacao, moeda, pais, classe, setor e prioridade."),
        ("Protecao", "Abas de calculo sao protegidas com senha tecnica 'wealth' para evitar edicoes acidentais; campos editaveis ficam desbloqueados."),
        ("Escalabilidade", "As tabelas foram dimensionadas para 1.000 ativos, 5.000 movimentacoes, 5.000 dividendos e 10.000 precos historicos."),
        ("Integracoes futuras", "A estrutura separa preco atual, preco historico e cadastro para facilitar GoogleFinance, Status Invest, Fundamentus, B3, Yahoo Finance e APIs pagas."),
    ]
    add_text_rows(ws, 4, rows)
    set_widths(ws, {"A": 28, "B": 120})
    for row in range(4, 4 + len(rows)):
        ws.row_dimensions[row].height = 52


def build_fluxograma(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "FLUXOGRAMA DE FUNCIONAMENTO", "Fluxo de dados da plataforma.")
    flow = [
        ("1", "INPUT", "ATIVOS + MOVIMENTACOES + DIVIDENDOS + PRECOS + METAS + PARAMETROS"),
        ("2", "PROCESSAMENTO", "POSICAO_ATUAL calcula carteira, custos, lucro, yields e participacoes."),
        ("3", "PROCESSAMENTO", "KPI_ENGINE consolida patrimonio, retorno, dividendos, CAGR, volatilidade e concentracao."),
        ("4", "PROCESSAMENTO", "CALC_DIVERSIFICACAO mede concentracao por ativo, setor, segmento e classe."),
        ("5", "PROCESSAMENTO", "ALOCACAO e SIMULADOR_APORTES calculam rebalanceamento e aportes sugeridos."),
        ("6", "PROCESSAMENTO", "FIRE e PROJECOES simulam independencia financeira e cenarios de longo prazo."),
        ("7", "VISUALIZACAO", "DASHBOARD_EXECUTIVO e DASHBOARD_DIVERSIFICACAO exibem KPIs, graficos e alertas."),
    ]
    ws.append(["Ordem", "Camada", "Descricao"])
    style_header_row(ws, 4)
    for row in flow:
        ws.append(row)
    set_widths(ws, {"A": 12, "B": 24, "C": 120})
    for r in range(5, 5 + len(flow)):
        ws.row_dimensions[r].height = 44
        ws.cell(r, 2).font = Font(bold=True)
        ws.cell(r, 3).alignment = Alignment(wrap_text=True)


def build_melhorias(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "RELATORIO DAS MELHORIAS IMPLEMENTADAS", "Entregas estruturais da reconstrucao.")
    rows = [
        ("Arquitetura", "Separacao em INPUT, PROCESSAMENTO e VISUALIZACAO para reduzir acoplamento e risco operacional."),
        ("Banco transacional", "MOVIMENTACOES criado como unica fonte da posicao patrimonial."),
        ("Master data", "ATIVOS suporta FIIs, acoes, ETFs, BDRs, stocks, renda fixa, debentures e fundos."),
        ("Dividendos", "Base dedicada com indicadores mensais, anuais, acumulados, DY, YOC e CAGR."),
        ("Rebalanceamento", "ALOCACAO calcula peso atual, alvo, diferenca, valor necessario, quantidade e prioridade."),
        ("Simulador", "SIMULADOR_APORTES distribui aportes por subalocacao relativa."),
        ("FIRE", "Modelo com patrimonio alvo, renda passiva e tempo ate independencia financeira."),
        ("Projecoes", "Horizontes de 1, 5, 10, 20 e 30 anos com aportes, retorno, inflacao e dividendos."),
        ("UX", "Layout escuro, cards, graficos, validacoes, congelamento de paineis, campos editaveis destacados e documentacao interna."),
        ("Automacoes", "Estrutura pronta para GOOGLEFINANCE, APIs, Status Invest, Fundamentus, B3 e Yahoo Finance."),
    ]
    add_text_rows(ws, 4, rows)
    set_widths(ws, {"A": 28, "B": 120})
    for row in range(4, 4 + len(rows)):
        ws.row_dimensions[row].height = 42


def build_evolucao(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "SUGESTOES DE EVOLUCAO FUTURA", "Roadmap tecnico para elevar a plataforma.")
    rows = [
        ("Integracao B3", "Importar notas de corretagem e eventos de custodia para reduzir lancamentos manuais."),
        ("APIs de mercado", "Automatizar precos, DY, liquidez, vacancia, P/VP, duration e indices macroeconomicos."),
        ("Motor de IR", "Adicionar apuracao de imposto para acoes, ETFs, BDRs, FIIs e renda fixa."),
        ("Carteiras familiares", "Criar dimensao de titular, conta, corretora e objetivo para multi-carteiras."),
        ("Controle de risco", "Adicionar VaR, drawdown, beta, tracking error e comparacao contra benchmarks."),
        ("Apps Script", "Em Google Sheets, criar menu customizado para atualizar precos, importar CSVs e gerar backups."),
        ("Power BI/Looker", "Publicar a camada de processamento como dataset para dashboards corporativos."),
    ]
    add_text_rows(ws, 4, rows)
    set_widths(ws, {"A": 28, "B": 120})
    for row in range(4, 4 + len(rows)):
        ws.row_dimensions[row].height = 46


def build_parametros(ws) -> None:
    apply_base_style(ws)
    ws.append(["Parametro", "Valor", "Descricao"])
    params = [
        ("Data Base", "=TODAY()", "Data usada nos calculos."),
        ("Moeda Base", "BRL", "Moeda funcional da carteira."),
        ("Inflacao Anual Esperada", 0.04, "Usada em rentabilidade real, FIRE e projecoes."),
        ("Retorno Nominal Anual Esperado", 0.10, "Usado em FIRE e projecoes."),
        ("Dividend Yield Anual Esperado", 0.08, "Usado em FIRE e projecoes."),
        ("Crescimento Dividendos Anual", 0.05, "Usado nas projecoes de renda passiva."),
        ("Taxa Segura de Retirada", 0.04, "Regra de retirada anual do FIRE."),
        ("Aporte Mensal Padrao", 1000, "Entrada padrao para simuladores."),
        ("Renda Mensal Desejada", 5000, "Meta de renda passiva para FIRE."),
        ("Limite Ativo", 0.15, "Alerta de concentracao por ativo."),
        ("Limite Setor", 0.30, "Alerta de concentracao por setor."),
        ("Limite Segmento", 0.40, "Alerta de concentracao por segmento."),
        ("Limite Classe", 0.50, "Alerta de concentracao por classe."),
    ]
    for row in params:
        ws.append(row)
    style_header_row(ws)
    style_input_area(ws, 2, len(params) + 1, 2, 2)
    set_widths(ws, {"A": 32, "B": 22, "C": 75})
    for row in range(2, len(params) + 2):
        ws.cell(row, 3).alignment = Alignment(wrap_text=True)
    for row in [4, 5, 6, 7, 8, 11, 12, 13, 14]:
        ws.cell(row, 2).number_format = percent_fmt()
    for row in [9, 10]:
        ws.cell(row, 2).number_format = money_fmt()
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_listas(ws) -> None:
    apply_base_style(ws)
    lists = {
        "Categoria": ["FII Papel", "FII Tijolo", "ETF", "Ação", "Stock", "BDR", "Tesouro Direto", "CDB", "Debênture", "Fundo de Investimento", "Renda Fixa"],
        "Operacao": ["Compra", "Venda", "Subscrição", "Bonificação", "Grupamento", "Desdobramento", "Transferência", "Ajustes"],
        "Classe": ["FII", "Ação", "ETF", "BDR", "Stock", "Renda Fixa", "Fundo", "Caixa", "Alternativo"],
        "Setor": ["Logistico", "Shopping", "Lajes Corporativas", "Recebiveis", "Bancos", "Energia", "Saneamento", "Tecnologia", "Saude", "Consumo", "Renda Fixa", "Multissetorial"],
        "Segmento": ["FII Papel", "FII Tijolo", "Logistico", "Shopping", "Lajes Corporativas", "Recebiveis", "Indice", "Dividendos", "Crescimento", "Pos-fixado", "Prefixado", "IPCA+"],
        "Pais": ["Brasil", "Estados Unidos", "Global", "Europa", "Canada", "Outro"],
        "Moeda": ["BRL", "USD", "EUR", "GBP", "CAD"],
        "FontePreco": ["Manual", "GOOGLEFINANCE", "API", "Status Invest", "Fundamentus", "B3", "Yahoo Finance"],
    }
    for col, (name, values) in enumerate(lists.items(), 1):
        ws.cell(1, col).value = name
        ws.cell(1, col).fill = PatternFill("solid", fgColor=HEADER_FILL)
        ws.cell(1, col).font = Font(color=WHITE, bold=True)
        for row, value in enumerate(values, 2):
            ws.cell(row, col).value = value
    set_widths(ws, {get_column_letter(i): 24 for i in range(1, len(lists) + 1)})
    ws.sheet_state = "hidden"


def build_ativos(ws) -> None:
    apply_base_style(ws)
    headers = ["Ticker", "Nome", "Categoria", "Segmento", "Setor", "Gestor", "Administrador", "Classe", "Pais", "Moeda", "Status", "Observacoes"]
    ws.append(headers)
    examples = [
        ["HGLG11", "CSHG Logistica", "FII Tijolo", "Logistico", "Logistico", "Credit Suisse Hedging-Griffo", "Credit Suisse Hedging-Griffo", "FII", "Brasil", "BRL", "Ativo", "Exemplo editavel"],
        ["KNCR11", "Kinea Rendimentos Imobiliarios", "FII Papel", "Recebiveis", "Recebiveis", "Kinea", "Intrag", "FII", "Brasil", "BRL", "Ativo", "Exemplo editavel"],
        ["BOVA11", "iShares Ibovespa", "ETF", "Indice", "Multissetorial", "BlackRock", "Citibank", "ETF", "Brasil", "BRL", "Ativo", "Exemplo editavel"],
        ["PETR4", "Petrobras PN", "Ação", "Dividendos", "Energia", "", "", "Ação", "Brasil", "BRL", "Ativo", "Exemplo editavel"],
        ["AAPL", "Apple Inc.", "Stock", "Crescimento", "Tecnologia", "", "", "Stock", "Estados Unidos", "USD", "Ativo", "Exemplo editavel"],
    ]
    for row in examples:
        ws.append(row)
    for _ in range(7, 1002):
        ws.append([""] * len(headers))
    style_header_row(ws)
    style_input_area(ws, 2, 1001, 1, len(headers))
    set_widths(ws, {"A": 14, "B": 34, "C": 20, "D": 22, "E": 22, "F": 28, "G": 28, "H": 18, "I": 18, "J": 12, "K": 12, "L": 42})
    add_table(ws, "tblAtivos", "A1:L1001")
    validations = {
        "C2:C1001": "LISTAS!$A$2:$A$50",
        "D2:D1001": "LISTAS!$E$2:$E$50",
        "E2:E1001": "LISTAS!$D$2:$D$50",
        "H2:H1001": "LISTAS!$C$2:$C$50",
        "I2:I1001": "LISTAS!$F$2:$F$50",
        "J2:J1001": "LISTAS!$G$2:$G$50",
    }
    for rng, formula in validations.items():
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(rng)
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_metas(ws) -> None:
    apply_base_style(ws)
    headers = ["Ticker", "Peso Alvo", "Observacao"]
    ws.append(headers)
    for i in range(2, 1002):
        ws.cell(i, 1).value = f'=IF(ATIVOS!A{i}="","",ATIVOS!A{i})'
        ws.cell(i, 2).value = ""
        ws.cell(i, 3).value = ""
    style_header_row(ws)
    style_input_area(ws, 2, 1001, 2, 3)
    set_widths(ws, {"A": 14, "B": 16, "C": 48})
    for row in range(2, 1002):
        ws.cell(row, 2).number_format = percent_fmt()
    add_table(ws, "tblMetasAlocacao", "A1:C1001")
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_movimentacoes(ws) -> None:
    apply_base_style(ws)
    headers = ["Data", "Ticker", "Nome Ativo", "Categoria", "Operacao", "Quantidade", "Preco Unitario", "Corretagem", "Taxas", "Valor Total", "Conta/Corretora", "Observacoes"]
    ws.append(headers)
    for _ in range(2, 5002):
        ws.append([""] * len(headers))
    style_header_row(ws)
    style_input_area(ws, 2, 5001, 1, len(headers))
    set_widths(ws, {"A": 14, "B": 14, "C": 34, "D": 20, "E": 18, "F": 16, "G": 16, "H": 14, "I": 14, "J": 16, "K": 20, "L": 42})
    for row in range(2, 5002):
        ws.cell(row, 1).number_format = "dd/mm/yyyy"
        ws.cell(row, 6).number_format = qty_fmt()
        for col in [7, 8, 9, 10]:
            ws.cell(row, col).number_format = money_fmt()
    add_table(ws, "tblMovimentacoes", "A1:L5001", "TableStyleMedium4")
    for rng, formula in {
        "B2:B5001": "ATIVOS!$A$2:$A$1001",
        "D2:D5001": "LISTAS!$A$2:$A$50",
        "E2:E5001": "LISTAS!$B$2:$B$50",
    }.items():
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(rng)
    ws["N1"] = "Regra"
    ws["N2"] = "Valor Total deve incluir preco * quantidade + corretagem + taxas para compras e entradas. Para vendas, informe o valor bruto/liquido conforme sua politica; o motor usa a operacao para sinal."
    ws["N2"].alignment = Alignment(wrap_text=True)
    set_widths(ws, {"N": 70})
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_dividendos(ws) -> None:
    apply_base_style(ws)
    headers = ["Data", "Ticker", "Valor por Cota", "Quantidade Elegivel", "Valor Recebido", "Tipo", "Observacoes"]
    ws.append(headers)
    for _ in range(2, 5002):
        ws.append([""] * len(headers))
    style_header_row(ws)
    style_input_area(ws, 2, 5001, 1, len(headers))
    set_widths(ws, {"A": 14, "B": 14, "C": 16, "D": 20, "E": 18, "F": 16, "G": 42})
    for row in range(2, 5002):
        ws.cell(row, 1).number_format = "dd/mm/yyyy"
        ws.cell(row, 3).number_format = money_fmt()
        ws.cell(row, 4).number_format = qty_fmt()
        ws.cell(row, 5).number_format = money_fmt()
    add_table(ws, "tblDividendos", "A1:G5001", "TableStyleMedium7")
    dv = DataValidation(type="list", formula1="ATIVOS!$A$2:$A$1001", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("B2:B5001")
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_precos(ws) -> None:
    apply_base_style(ws)
    headers = ["Ticker", "Preco Atual", "Data Atualizacao", "Fonte", "Moeda", "Formula/Endpoint Futuro", "Observacoes"]
    ws.append(headers)
    for i in range(2, 1002):
        ws.cell(i, 1).value = f'=IF(ATIVOS!A{i}="","",ATIVOS!A{i})'
        ws.cell(i, 2).value = ""
        ws.cell(i, 3).value = ""
        ws.cell(i, 4).value = "Manual"
        ws.cell(i, 5).value = f'=IF(A{i}="","",XLOOKUP(A{i},ATIVOS!$A:$A,ATIVOS!$J:$J,"BRL"))'
        ws.cell(i, 6).value = f'=IF(A{i}="","","=GOOGLEFINANCE("""&A{i}&""",""price"")")'
        ws.cell(i, 7).value = ""
    style_header_row(ws)
    style_input_area(ws, 2, 1001, 2, 4)
    style_input_area(ws, 2, 1001, 7, 7)
    set_widths(ws, {"A": 14, "B": 16, "C": 18, "D": 18, "E": 12, "F": 34, "G": 42})
    for row in range(2, 1002):
        ws.cell(row, 2).number_format = money_fmt()
        ws.cell(row, 3).number_format = "dd/mm/yyyy"
    add_table(ws, "tblPrecos", "A1:G1001")
    dv = DataValidation(type="list", formula1="LISTAS!$H$2:$H$50", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("D2:D1001")
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_precos_historicos(ws) -> None:
    apply_base_style(ws)
    headers = ["Data", "Ticker", "Preco Fechamento", "Fonte", "Moeda", "Observacoes"]
    ws.append(headers)
    for _ in range(2, 10002):
        ws.append([""] * len(headers))
    style_header_row(ws)
    style_input_area(ws, 2, 10001, 1, len(headers))
    set_widths(ws, {"A": 14, "B": 14, "C": 18, "D": 18, "E": 12, "F": 42})
    for row in range(2, 10002):
        ws.cell(row, 1).number_format = "dd/mm/yyyy"
        ws.cell(row, 3).number_format = money_fmt()
    add_table(ws, "tblPrecosHistoricos", "A1:F10001", "TableStyleMedium9")
    for rng, formula in {
        "B2:B10001": "ATIVOS!$A$2:$A$1001",
        "D2:D10001": "LISTAS!$H$2:$H$50",
        "E2:E10001": "LISTAS!$G$2:$G$50",
    }.items():
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(rng)
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_posicao(ws) -> None:
    apply_base_style(ws)
    headers = [
        "Ticker", "Nome", "Categoria", "Segmento", "Setor", "Classe", "Pais", "Moeda",
        "Quantidade Atual", "Preco Medio", "Preco Atual", "Valor Investido", "Valor de Mercado",
        "Lucro Prejuizo", "Lucro %", "Participacao %", "Dividendos 12M", "Dividendos Acumulados",
        "Dividend Yield", "Yield on Cost", "Payback Dividendos",
    ]
    ws.append(headers)
    buy_ops = '{"Compra","Subscrição","Transferência","Ajustes","Desdobramento","Bonificação"}'
    cost_ops = '{"Compra","Subscrição","Transferência","Ajustes"}'
    sell_ops = '{"Venda","Grupamento"}'
    for i in range(2, 1002):
        ws.cell(i, 1).value = f'=IF(ATIVOS!A{i}="","",ATIVOS!A{i})'
        ws.cell(i, 2).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$B:$B,""))'
        ws.cell(i, 3).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$C:$C,""))'
        ws.cell(i, 4).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$D:$D,""))'
        ws.cell(i, 5).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$E:$E,""))'
        ws.cell(i, 6).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$H:$H,""))'
        ws.cell(i, 7).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$I:$I,""))'
        ws.cell(i, 8).value = f'=IF($A{i}="","",XLOOKUP($A{i},ATIVOS!$A:$A,ATIVOS!$J:$J,""))'
        ws.cell(i, 9).value = f'=IF($A{i}="","",SUM(SUMIFS(MOVIMENTACOES!$F:$F,MOVIMENTACOES!$B:$B,$A{i},MOVIMENTACOES!$E:$E,{buy_ops}))-SUM(SUMIFS(MOVIMENTACOES!$F:$F,MOVIMENTACOES!$B:$B,$A{i},MOVIMENTACOES!$E:$E,{sell_ops})))'
        ws.cell(i, 10).value = f'=IFERROR(SUM(SUMIFS(MOVIMENTACOES!$J:$J,MOVIMENTACOES!$B:$B,$A{i},MOVIMENTACOES!$E:$E,{cost_ops}))/SUM(SUMIFS(MOVIMENTACOES!$F:$F,MOVIMENTACOES!$B:$B,$A{i},MOVIMENTACOES!$E:$E,{cost_ops})),0)'
        ws.cell(i, 11).value = f'=IF($A{i}="","",XLOOKUP($A{i},PRECOS!$A:$A,PRECOS!$B:$B,0))'
        ws.cell(i, 12).value = f'=IFERROR($I{i}*$J{i},0)'
        ws.cell(i, 13).value = f'=IFERROR($I{i}*$K{i},0)'
        ws.cell(i, 14).value = f'=IFERROR($M{i}-$L{i},0)'
        ws.cell(i, 15).value = f'=IFERROR($N{i}/$L{i},0)'
        ws.cell(i, 16).value = f'=IFERROR($M{i}/SUM($M$2:$M$1001),0)'
        ws.cell(i, 17).value = f'=IF($A{i}="","",SUMIFS(DIVIDENDOS!$E:$E,DIVIDENDOS!$B:$B,$A{i},DIVIDENDOS!$A:$A,">="&EDATE(TODAY(),-12)))'
        ws.cell(i, 18).value = f'=IF($A{i}="","",SUMIFS(DIVIDENDOS!$E:$E,DIVIDENDOS!$B:$B,$A{i}))'
        ws.cell(i, 19).value = f'=IFERROR($Q{i}/$M{i},0)'
        ws.cell(i, 20).value = f'=IFERROR($Q{i}/$L{i},0)'
        ws.cell(i, 21).value = f'=IFERROR($L{i}/$R{i},0)'
    style_header_row(ws)
    set_widths(ws, {"A": 13, "B": 28, "C": 18, "D": 20, "E": 20, "F": 14, "G": 14, "H": 10, "I": 16, "J": 14, "K": 14, "L": 17, "M": 17, "N": 17, "O": 13, "P": 16, "Q": 16, "R": 18, "S": 15, "T": 15, "U": 18})
    for row in range(2, 1002):
        ws.cell(row, 9).number_format = qty_fmt()
        for col in [10, 11, 12, 13, 14, 17, 18]:
            ws.cell(row, col).number_format = money_fmt()
        for col in [15, 16, 19, 20]:
            ws.cell(row, col).number_format = percent_fmt()
        ws.cell(row, 21).number_format = "0.0x"
    add_table(ws, "tblPosicaoAtual", "A1:U1001", "TableStyleMedium6")
    ws.conditional_formatting.add("O2:O1001", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FEE2E2")))
    ws.conditional_formatting.add("P2:P1001", CellIsRule(operator="greaterThan", formula=["PARAMETROS!$B$11"], fill=PatternFill("solid", fgColor="FECACA")))
    protect_formula_sheet(ws)


def build_historico(ws) -> None:
    apply_base_style(ws)
    headers = ["Mes", "Aportes Acumulados", "Dividendos do Mes", "Dividendos Acumulados", "Valor de Mercado Estimado", "Retorno Acumulado", "Retorno Mensal Estimado"]
    ws.append(headers)
    for i in range(2, 122):
        idx = i - 2
        ws.cell(i, 1).value = f'=EOMONTH(TODAY(),-{119 - idx})'
        ws.cell(i, 2).value = f'=SUMIFS(MOVIMENTACOES!$J:$J,MOVIMENTACOES!$A:$A,"<="&A{i},MOVIMENTACOES!$E:$E,"Compra")+SUMIFS(MOVIMENTACOES!$J:$J,MOVIMENTACOES!$A:$A,"<="&A{i},MOVIMENTACOES!$E:$E,"Subscrição")+SUMIFS(MOVIMENTACOES!$J:$J,MOVIMENTACOES!$A:$A,"<="&A{i},MOVIMENTACOES!$E:$E,"Transferência")+SUMIFS(MOVIMENTACOES!$J:$J,MOVIMENTACOES!$A:$A,"<="&A{i},MOVIMENTACOES!$E:$E,"Ajustes")-SUMIFS(MOVIMENTACOES!$J:$J,MOVIMENTACOES!$A:$A,"<="&A{i},MOVIMENTACOES!$E:$E,"Venda")'
        ws.cell(i, 3).value = f'=SUMIFS(DIVIDENDOS!$E:$E,DIVIDENDOS!$A:$A,">="&EOMONTH(A{i},-1)+1,DIVIDENDOS!$A:$A,"<="&A{i})'
        ws.cell(i, 4).value = f'=SUM($C$2:C{i})'
        ws.cell(i, 5).value = f'=IFERROR(IF($B{i}=0,0,KPI_ENGINE!$B$4*($B{i}/MAX($B$2:$B$121))),0)'
        ws.cell(i, 6).value = f'=IFERROR(($E{i}+$D{i})/$B{i}-1,0)'
        ws.cell(i, 7).value = f'=IFERROR($E{i}/E{i-1}-1,0)' if i > 2 else "=0"
    ws["I1"] = "Ano"
    ws["J1"] = "Dividendos Ano"
    for row in range(2, 12):
        ws.cell(row, 9).value = f"=YEAR(TODAY())-{11 - row}"
        ws.cell(row, 10).value = f'=SUMIFS(DIVIDENDOS!$E:$E,DIVIDENDOS!$A:$A,">="&DATE(I{row},1,1),DIVIDENDOS!$A:$A,"<="&DATE(I{row},12,31))'
    style_header_row(ws)
    set_widths(ws, {"A": 14, "B": 20, "C": 18, "D": 22, "E": 24, "F": 18, "G": 20, "I": 12, "J": 18})
    for row in range(2, 122):
        ws.cell(row, 1).number_format = "mmm/yyyy"
        for col in [2, 3, 4, 5]:
            ws.cell(row, col).number_format = money_fmt()
        for col in [6, 7]:
            ws.cell(row, col).number_format = percent_fmt()
    for row in range(2, 12):
        ws.cell(row, 10).number_format = money_fmt()
    add_table(ws, "tblHistoricoMensal", "A1:G121", "TableStyleMedium5")
    protect_formula_sheet(ws)


def build_kpi_engine(ws) -> None:
    apply_base_style(ws)
    rows = [
        ("Patrimonio Total", "=SUM(POSICAO_ATUAL!$M$2:$M$1001)"),
        ("Patrimonio Investido", "=SUM(POSICAO_ATUAL!$L$2:$L$1001)"),
        ("Valor de Mercado", "=SUM(POSICAO_ATUAL!$M$2:$M$1001)"),
        ("Lucro Acumulado", "=SUM(POSICAO_ATUAL!$N$2:$N$1001)"),
        ("Lucro %", "=IFERROR(B5/B3,0)"),
        ("Dividendos Mensais", '=SUMIFS(DIVIDENDOS!$E:$E,DIVIDENDOS!$A:$A,">="&EOMONTH(TODAY(),-1)+1,DIVIDENDOS!$A:$A,"<="&EOMONTH(TODAY(),0))'),
        ("Dividendos Anuais", '=SUMIFS(DIVIDENDOS!$E:$E,DIVIDENDOS!$A:$A,">="&DATE(YEAR(TODAY()),1,1),DIVIDENDOS!$A:$A,"<="&TODAY())'),
        ("Dividendos Acumulados", "=SUM(DIVIDENDOS!$E:$E)"),
        ("Retorno Total", "=IFERROR((B4+B9)/B3-1,0)"),
        ("Rentabilidade Nominal", "=B6"),
        ("Rentabilidade Real", "=IFERROR((1+B11)/(1+PARAMETROS!$B$4)-1,0)"),
        ("Yield on Cost", "=IFERROR(SUM(POSICAO_ATUAL!$Q$2:$Q$1001)/B3,0)"),
        ("Dividend Yield", "=IFERROR(SUM(POSICAO_ATUAL!$Q$2:$Q$1001)/B4,0)"),
        ("CAGR Patrimonial", "=IFERROR((B4/INDEX(HISTORICO_MENSAL!$E$2:$E$121,MATCH(1,INDEX((HISTORICO_MENSAL!$E$2:$E$121>0)*1,0),0)))^(1/MAX(1,YEARFRAC(INDEX(HISTORICO_MENSAL!$A$2:$A$121,MATCH(1,INDEX((HISTORICO_MENSAL!$E$2:$E$121>0)*1,0),0)),TODAY())))-1,0)"),
        ("CAGR Dividendos", "=IFERROR((B8/INDEX(HISTORICO_MENSAL!$C$2:$C$121,MATCH(1,INDEX((HISTORICO_MENSAL!$C$2:$C$121>0)*1,0),0)))^(1/MAX(1,YEARFRAC(INDEX(HISTORICO_MENSAL!$A$2:$A$121,MATCH(1,INDEX((HISTORICO_MENSAL!$C$2:$C$121>0)*1,0),0)),TODAY())))-1,0)"),
        ("Volatilidade da Carteira", "=IFERROR(STDEV.S(HISTORICO_MENSAL!$G$2:$G$121)*SQRT(12),0)"),
        ("Indice de Concentracao", "=SUMSQ(POSICAO_ATUAL!$P$2:$P$1001)"),
        ("Payback por Dividendos", "=IFERROR(B3/B9,0)"),
        ("Atualizado em", "=NOW()"),
    ]
    ws.append(["KPI", "Valor"])
    for row in rows:
        ws.append(row)
    style_header_row(ws)
    set_widths(ws, {"A": 34, "B": 24})
    for row in range(2, len(rows) + 2):
        if row in [6, 10, 11, 12, 13, 14, 15, 16, 17, 18]:
            ws.cell(row, 2).number_format = percent_fmt()
        elif row == 20:
            ws.cell(row, 2).number_format = "dd/mm/yyyy hh:mm"
        elif row == 19:
            ws.cell(row, 2).number_format = "0.0x"
        else:
            ws.cell(row, 2).number_format = money_fmt()
    add_table(ws, "tblKPIEngine", "A1:B20", "TableStyleMedium2")
    protect_formula_sheet(ws)


def build_calc_diversificacao(ws) -> None:
    apply_base_style(ws)
    blocks = [
        ("Ativo", "POSICAO_ATUAL!$A$2:$A$101", "POSICAO_ATUAL!$P$2:$P$101", 1),
        ("Setor", "LISTAS!$D$2:$D$21", None, 5),
        ("Segmento", "LISTAS!$E$2:$E$21", None, 9),
        ("Classe", "LISTAS!$C$2:$C$21", None, 13),
    ]
    for name, source, participation, col in blocks:
        ws.cell(1, col).value = name
        ws.cell(1, col + 1).value = "Participacao"
        ws.cell(1, col + 2).value = "Limite"
        ws.cell(1, col + 3).value = "Alerta"
        for c in range(col, col + 4):
            ws.cell(1, c).fill = PatternFill("solid", fgColor=HEADER_FILL)
            ws.cell(1, c).font = Font(color=WHITE, bold=True)
        for i in range(2, 102):
            if name == "Ativo":
                ws.cell(i, col).value = f'=IF(POSICAO_ATUAL!A{i}="","",POSICAO_ATUAL!A{i})'
                ws.cell(i, col + 1).value = f'=IF({get_column_letter(col)}{i}="","",POSICAO_ATUAL!P{i})'
                limit = "PARAMETROS!$B$11"
            else:
                src_col = {"Setor": "E", "Segmento": "D", "Classe": "F"}[name]
                src_row = i
                list_col = {"Setor": "D", "Segmento": "E", "Classe": "C"}[name]
                ws.cell(i, col).value = f'=IF(LISTAS!${list_col}{src_row}="","",LISTAS!${list_col}{src_row})'
                ws.cell(i, col + 1).value = f'=IF({get_column_letter(col)}{i}="","",SUMIFS(POSICAO_ATUAL!$M:$M,POSICAO_ATUAL!${src_col}:${src_col},{get_column_letter(col)}{i})/SUM(POSICAO_ATUAL!$M:$M))'
                limit = {"Setor": "PARAMETROS!$B$12", "Segmento": "PARAMETROS!$B$13", "Classe": "PARAMETROS!$B$14"}[name]
            ws.cell(i, col + 2).value = f"={limit}"
            ws.cell(i, col + 3).value = f'=IFERROR(IF({get_column_letter(col+1)}{i}>{get_column_letter(col+2)}{i},"VERMELHO",IF({get_column_letter(col+1)}{i}>{get_column_letter(col+2)}{i}*0.8,"AMARELO","VERDE")),"")'
            ws.cell(i, col + 1).number_format = percent_fmt()
            ws.cell(i, col + 2).number_format = percent_fmt()
        ws.conditional_formatting.add(
            f"{get_column_letter(col+3)}2:{get_column_letter(col+3)}101",
            FormulaRule(formula=[f'{get_column_letter(col+3)}2="VERMELHO"'], fill=PatternFill("solid", fgColor="FECACA")),
        )
        ws.conditional_formatting.add(
            f"{get_column_letter(col+3)}2:{get_column_letter(col+3)}101",
            FormulaRule(formula=[f'{get_column_letter(col+3)}2="AMARELO"'], fill=PatternFill("solid", fgColor="FEF3C7")),
        )
        ws.conditional_formatting.add(
            f"{get_column_letter(col+3)}2:{get_column_letter(col+3)}101",
            FormulaRule(formula=[f'{get_column_letter(col+3)}2="VERDE"'], fill=PatternFill("solid", fgColor="BBF7D0")),
        )
    set_widths(ws, {get_column_letter(i): 16 for i in range(1, 17)})
    protect_formula_sheet(ws)


def build_alocacao(ws) -> None:
    apply_base_style(ws)
    headers = ["Ticker", "Nome", "Valor Atual", "Peso Atual", "Peso Alvo", "Diferenca", "Valor Necessario", "Quantidade Necessaria", "Prioridade"]
    ws.append(headers)
    for i in range(2, 1002):
        ws.cell(i, 1).value = f'=IF(POSICAO_ATUAL!A{i}="","",POSICAO_ATUAL!A{i})'
        ws.cell(i, 2).value = f'=IF($A{i}="","",POSICAO_ATUAL!B{i})'
        ws.cell(i, 3).value = f'=IF($A{i}="","",POSICAO_ATUAL!M{i})'
        ws.cell(i, 4).value = f'=IF($A{i}="","",POSICAO_ATUAL!P{i})'
        ws.cell(i, 5).value = f'=IF($A{i}="","",XLOOKUP($A{i},METAS_ALOCACAO!$A:$A,METAS_ALOCACAO!$B:$B,0))'
        ws.cell(i, 6).value = f'=IF($A{i}="","",$E{i}-$D{i})'
        ws.cell(i, 7).value = f'=IF($A{i}="","",MAX(0,$F{i})*KPI_ENGINE!$B$4)'
        ws.cell(i, 8).value = f'=IFERROR($G{i}/XLOOKUP($A{i},PRECOS!$A:$A,PRECOS!$B:$B,0),0)'
        ws.cell(i, 9).value = f'=IF($A{i}="","",IF($F{i}>=0.05,"🔥 Comprar Forte",IF($F{i}>=0.02,"🟢 Comprar",IF($F{i}>0,"🟡 Comprar Pouco","🔴 Não Comprar"))))'
    style_header_row(ws)
    set_widths(ws, {"A": 14, "B": 28, "C": 18, "D": 14, "E": 14, "F": 14, "G": 20, "H": 22, "I": 22})
    for row in range(2, 1002):
        ws.cell(row, 3).number_format = money_fmt()
        ws.cell(row, 7).number_format = money_fmt()
        ws.cell(row, 8).number_format = qty_fmt()
        for col in [4, 5, 6]:
            ws.cell(row, col).number_format = percent_fmt()
    add_table(ws, "tblAlocacao", "A1:I1001", "TableStyleMedium6")
    protect_formula_sheet(ws)


def build_simulador(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "SIMULADOR INTELIGENTE DE APORTES", "Distribui o aporte para os ativos mais subalocados.")
    ws["A4"] = "Valor do Aporte"
    ws["B4"] = "=PARAMETROS!$B$9"
    ws["A5"] = "Total Subalocacao Positiva"
    ws["B5"] = "=SUMIF(ALOCACAO!$F$2:$F$1001,\">0\",ALOCACAO!$F$2:$F$1001)"
    ws["A6"] = "Patrimonio Projetado"
    ws["B6"] = "=KPI_ENGINE!$B$4+B4"
    style_input_area(ws, 4, 4, 2, 2)
    for row in [4, 6]:
        ws.cell(row, 2).number_format = money_fmt()
    ws["B5"].number_format = percent_fmt()
    headers = ["Ticker", "Nome", "Peso Atual", "Peso Alvo", "Diferenca", "Valor por Ativo", "Quantidade Sugerida", "Nova Alocacao Projetada"]
    for col, header in enumerate(headers, 1):
        ws.cell(9, col).value = header
    style_header_row(ws, 9)
    for i in range(10, 1010):
        src = i - 8
        ws.cell(i, 1).value = f'=IF(ALOCACAO!A{src}="","",ALOCACAO!A{src})'
        ws.cell(i, 2).value = f'=IF($A{i}="","",ALOCACAO!B{src})'
        ws.cell(i, 3).value = f'=IF($A{i}="","",ALOCACAO!D{src})'
        ws.cell(i, 4).value = f'=IF($A{i}="","",ALOCACAO!E{src})'
        ws.cell(i, 5).value = f'=IF($A{i}="","",ALOCACAO!F{src})'
        ws.cell(i, 6).value = f'=IFERROR(IF($E{i}>0,$B$4*$E{i}/$B$5,0),0)'
        ws.cell(i, 7).value = f'=IFERROR($F{i}/XLOOKUP($A{i},PRECOS!$A:$A,PRECOS!$B:$B,0),0)'
        ws.cell(i, 8).value = f'=IFERROR((XLOOKUP($A{i},POSICAO_ATUAL!$A:$A,POSICAO_ATUAL!$M:$M,0)+$F{i})/$B$6,0)'
    set_widths(ws, {"A": 14, "B": 28, "C": 14, "D": 14, "E": 14, "F": 18, "G": 22, "H": 24})
    for row in range(10, 1010):
        for col in [3, 4, 5, 8]:
            ws.cell(row, col).number_format = percent_fmt()
        ws.cell(row, 6).number_format = money_fmt()
        ws.cell(row, 7).number_format = qty_fmt()
    add_table(ws, "tblSimuladorAportes", "A9:H1009", "TableStyleMedium5")
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_fire(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "SIMULADOR FIRE", "Independencia financeira com retorno real, dividendos e taxa segura de retirada.")
    inputs = [
        ("Patrimonio Atual", "=KPI_ENGINE!$B$4"),
        ("Aporte Mensal", "=PARAMETROS!$B$9"),
        ("Taxa de Retorno", "=PARAMETROS!$B$5"),
        ("Inflacao", "=PARAMETROS!$B$4"),
        ("Dividend Yield", "=PARAMETROS!$B$6"),
        ("Taxa Segura de Retirada", "=PARAMETROS!$B$8"),
        ("Renda Mensal Desejada", "=PARAMETROS!$B$10"),
    ]
    ws["A4"] = "Inputs"
    ws["A4"].fill = PatternFill("solid", fgColor=HEADER_FILL)
    ws["A4"].font = Font(color=WHITE, bold=True)
    for idx, (label, value) in enumerate(inputs, 5):
        ws.cell(idx, 1).value = label
        ws.cell(idx, 2).value = value
    style_input_area(ws, 5, 11, 2, 2)
    outputs = [
        ("Retorno Real Anual", "=IFERROR((1+B7)/(1+B8)-1,0)"),
        ("Patrimonio Alvo FIRE", "=IFERROR(B11*12/B10,0)"),
        ("Renda Passiva Atual", "=B5*B9/12"),
        ("Tempo ate Independencia (anos)", "=IFERROR(NPER((1+E5)^(1/12)-1,-B6,-B5,E6)/12,0)"),
        ("Patrimonio Futuro em 30 anos", "=FV((1+B7)^(1/12)-1,30*12,-B6,-B5)"),
        ("Renda Passiva Futura Mensal", "=E9*B9/12"),
    ]
    ws["D4"] = "Outputs"
    ws["D4"].fill = PatternFill("solid", fgColor=HEADER_FILL)
    ws["D4"].font = Font(color=WHITE, bold=True)
    for idx, (label, value) in enumerate(outputs, 5):
        ws.cell(idx, 4).value = label
        ws.cell(idx, 5).value = value
    set_widths(ws, {"A": 30, "B": 20, "D": 34, "E": 22})
    for row in [5, 6, 11]:
        ws.cell(row, 2).number_format = money_fmt()
    for row in [7, 8, 9, 10]:
        ws.cell(row, 2).number_format = percent_fmt()
    ws["E5"].number_format = percent_fmt()
    for cell in ["E6", "E7", "E9", "E10"]:
        ws[cell].number_format = money_fmt()
    ws["E8"].number_format = "0.0"
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.password = "wealth"


def build_projecoes(ws) -> None:
    apply_base_style(ws)
    title(ws, "A1", "PROJECOES PATRIMONIAIS", "Cenarios de 1, 5, 10, 20 e 30 anos.")
    headers = ["Horizonte", "Patrimonio Futuro", "Aportes Acumulados", "Dividendos Projetados Ano", "Patrimonio Real", "Renda Passiva Mensal", "Retorno Total Projetado"]
    for col, header in enumerate(headers, 1):
        ws.cell(4, col).value = header
    style_header_row(ws, 4)
    horizons = [1, 5, 10, 20, 30]
    for row, years in enumerate(horizons, 5):
        ws.cell(row, 1).value = years
        ws.cell(row, 2).value = f'=FV((1+PARAMETROS!$B$5)^(1/12)-1,A{row}*12,-PARAMETROS!$B$9,-KPI_ENGINE!$B$4)'
        ws.cell(row, 3).value = f'=PARAMETROS!$B$9*12*A{row}'
        ws.cell(row, 4).value = f'=KPI_ENGINE!$B$8*(1+PARAMETROS!$B$7)^A{row}'
        ws.cell(row, 5).value = f'=B{row}/((1+PARAMETROS!$B$4)^A{row})'
        ws.cell(row, 6).value = f'=B{row}*PARAMETROS!$B$6/12'
        ws.cell(row, 7).value = f'=IFERROR((B{row}+D{row})/(KPI_ENGINE!$B$4+C{row})-1,0)'
    set_widths(ws, {"A": 14, "B": 22, "C": 22, "D": 24, "E": 22, "F": 24, "G": 24})
    for row in range(5, 10):
        for col in [2, 3, 4, 5, 6]:
            ws.cell(row, col).number_format = money_fmt()
        ws.cell(row, 7).number_format = percent_fmt()
    add_table(ws, "tblProjecoes", "A4:G9", "TableStyleMedium4")
    chart = BarChart()
    chart.title = "Patrimonio Projetado"
    chart.y_axis.title = "Valor"
    chart.x_axis.title = "Anos"
    data = Reference(ws, min_col=2, min_row=4, max_row=9)
    cats = Reference(ws, min_col=1, min_row=5, max_row=9)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 8
    chart.width = 16
    ws.add_chart(chart, "I4")
    protect_formula_sheet(ws)


def build_dashboard_executivo(ws) -> None:
    dark_sheet(ws)
    set_widths(ws, {get_column_letter(i): 14 for i in range(1, 18)})
    ws["A1"] = "WEALTH MANAGEMENT DASHBOARD"
    ws["A1"].font = Font(size=22, bold=True, color=WHITE)
    ws["A2"] = "Visao executiva institucional | KPIs, patrimonio, dividendos e rentabilidade"
    ws["A2"].font = Font(size=10, color=MUTED)
    cards = [
        ("A4", "Patrimonio Total", "=KPI_ENGINE!B2", money_fmt(), CYAN),
        ("E4", "Patrimonio Investido", "=KPI_ENGINE!B3", money_fmt(), BLUE),
        ("I4", "Valor de Mercado", "=KPI_ENGINE!B4", money_fmt(), GREEN),
        ("M4", "Lucro Acumulado", "=KPI_ENGINE!B5", money_fmt(), PURPLE),
        ("A8", "Lucro %", "=KPI_ENGINE!B6", percent_fmt(), CYAN),
        ("E8", "Dividendos Mensais", "=KPI_ENGINE!B7", money_fmt(), GREEN),
        ("I8", "Dividendos Anuais", "=KPI_ENGINE!B8", money_fmt(), GREEN),
        ("M8", "Dividendos Acumulados", "=KPI_ENGINE!B9", money_fmt(), GREEN),
        ("A12", "Retorno Total", "=KPI_ENGINE!B10", percent_fmt(), ORANGE),
        ("E12", "Rentabilidade Real", "=KPI_ENGINE!B12", percent_fmt(), ORANGE),
        ("I12", "Yield on Cost", "=KPI_ENGINE!B13", percent_fmt(), YELLOW),
        ("M12", "Dividend Yield", "=KPI_ENGINE!B14", percent_fmt(), YELLOW),
    ]
    for args in cards:
        card(ws, *args)
    chart1 = LineChart()
    chart1.title = "Evolucao Patrimonial"
    chart1.y_axis.title = "R$"
    chart1.style = 13
    data = Reference(ws.parent["HISTORICO_MENSAL"], min_col=5, min_row=1, max_row=121)
    cats = Reference(ws.parent["HISTORICO_MENSAL"], min_col=1, min_row=2, max_row=121)
    chart1.add_data(data, titles_from_data=True)
    chart1.set_categories(cats)
    chart1.height = 8
    chart1.width = 18
    ws.add_chart(chart1, "A17")

    chart2 = LineChart()
    chart2.title = "Evolucao dos Dividendos"
    data = Reference(ws.parent["HISTORICO_MENSAL"], min_col=4, min_row=1, max_row=121)
    chart2.add_data(data, titles_from_data=True)
    chart2.set_categories(cats)
    chart2.height = 8
    chart2.width = 18
    ws.add_chart(chart2, "I17")

    chart3 = BarChart()
    chart3.title = "Aportes Acumulados"
    data = Reference(ws.parent["HISTORICO_MENSAL"], min_col=2, min_row=1, max_row=121)
    chart3.add_data(data, titles_from_data=True)
    chart3.set_categories(cats)
    chart3.height = 8
    chart3.width = 18
    ws.add_chart(chart3, "A34")

    chart4 = PieChart()
    chart4.title = "Patrimonio por Classe"
    labels = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=13, min_row=2, max_row=21)
    data = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=14, min_row=1, max_row=21)
    chart4.add_data(data, titles_from_data=True)
    chart4.set_categories(labels)
    chart4.dataLabels = DataLabelList()
    chart4.dataLabels.showPercent = True
    chart4.height = 8
    chart4.width = 14
    ws.add_chart(chart4, "I34")

    chart5 = BarChart()
    chart5.title = "Dividendos por Mes"
    data = Reference(ws.parent["HISTORICO_MENSAL"], min_col=3, min_row=1, max_row=121)
    chart5.add_data(data, titles_from_data=True)
    chart5.set_categories(cats)
    chart5.height = 8
    chart5.width = 18
    ws.add_chart(chart5, "A52")

    chart6 = LineChart()
    chart6.title = "Rentabilidade Acumulada"
    data = Reference(ws.parent["HISTORICO_MENSAL"], min_col=6, min_row=1, max_row=121)
    chart6.add_data(data, titles_from_data=True)
    chart6.set_categories(cats)
    chart6.height = 8
    chart6.width = 18
    ws.add_chart(chart6, "I52")

    chart7 = BarChart()
    chart7.title = "Dividendos por Ano"
    data = Reference(ws.parent["HISTORICO_MENSAL"], min_col=10, min_row=1, max_row=11)
    year_cats = Reference(ws.parent["HISTORICO_MENSAL"], min_col=9, min_row=2, max_row=11)
    chart7.add_data(data, titles_from_data=True)
    chart7.set_categories(year_cats)
    chart7.height = 8
    chart7.width = 18
    ws.add_chart(chart7, "A69")

    ws["A86"] = "Patrimonio por setor e por ativo ficam no Dashboard de Diversificacao, com limites e semaforos automaticos."
    ws["A86"].font = Font(color=MUTED, italic=True)
    protect_formula_sheet(ws)


def build_dashboard_diversificacao(ws) -> None:
    dark_sheet(ws)
    set_widths(ws, {get_column_letter(i): 14 for i in range(1, 18)})
    ws["A1"] = "DASHBOARD DE DIVERSIFICACAO"
    ws["A1"].font = Font(size=22, bold=True, color=WHITE)
    ws["A2"] = "Concentracao por ativo, setor, segmento e classe com semaforos automaticos"
    ws["A2"].font = Font(size=10, color=MUTED)

    chart1 = BarChart()
    chart1.title = "Concentracao por Ativo"
    data = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=2, min_row=1, max_row=21)
    cats = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=1, min_row=2, max_row=21)
    chart1.add_data(data, titles_from_data=True)
    chart1.set_categories(cats)
    chart1.height = 8
    chart1.width = 18
    ws.add_chart(chart1, "A4")

    chart2 = BarChart()
    chart2.title = "Concentracao por Setor"
    data = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=6, min_row=1, max_row=21)
    cats = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=5, min_row=2, max_row=21)
    chart2.add_data(data, titles_from_data=True)
    chart2.set_categories(cats)
    chart2.height = 8
    chart2.width = 18
    ws.add_chart(chart2, "I4")

    chart3 = BarChart()
    chart3.title = "Concentracao por Segmento"
    data = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=10, min_row=1, max_row=21)
    cats = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=9, min_row=2, max_row=21)
    chart3.add_data(data, titles_from_data=True)
    chart3.set_categories(cats)
    chart3.height = 8
    chart3.width = 18
    ws.add_chart(chart3, "A22")

    chart4 = BarChart()
    chart4.title = "Concentracao por Classe"
    data = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=14, min_row=1, max_row=21)
    cats = Reference(ws.parent["CALC_DIVERSIFICACAO"], min_col=13, min_row=2, max_row=21)
    chart4.add_data(data, titles_from_data=True)
    chart4.set_categories(cats)
    chart4.height = 8
    chart4.width = 18
    ws.add_chart(chart4, "I22")

    ws["A40"] = "Alertas"
    ws["A40"].font = Font(size=14, bold=True, color=WHITE)
    headers = ["Tipo", "Limite", "Acima do limite", "Semaforo"]
    for col, header in enumerate(headers, 1):
        ws.cell(42, col).value = header
        ws.cell(42, col).fill = PatternFill("solid", fgColor=HEADER_FILL)
        ws.cell(42, col).font = Font(color=WHITE, bold=True)
    alert_rows = [
        ("Ativo", "=PARAMETROS!$B$11", '=COUNTIF(CALC_DIVERSIFICACAO!$D$2:$D$101,"VERMELHO")', '=IF(C43>0,"VERMELHO",IF(COUNTIF(CALC_DIVERSIFICACAO!$D$2:$D$101,"AMARELO")>0,"AMARELO","VERDE"))'),
        ("Setor", "=PARAMETROS!$B$12", '=COUNTIF(CALC_DIVERSIFICACAO!$H$2:$H$101,"VERMELHO")', '=IF(C44>0,"VERMELHO",IF(COUNTIF(CALC_DIVERSIFICACAO!$H$2:$H$101,"AMARELO")>0,"AMARELO","VERDE"))'),
        ("Segmento", "=PARAMETROS!$B$13", '=COUNTIF(CALC_DIVERSIFICACAO!$L$2:$L$101,"VERMELHO")', '=IF(C45>0,"VERMELHO",IF(COUNTIF(CALC_DIVERSIFICACAO!$L$2:$L$101,"AMARELO")>0,"AMARELO","VERDE"))'),
        ("Classe", "=PARAMETROS!$B$14", '=COUNTIF(CALC_DIVERSIFICACAO!$P$2:$P$101,"VERMELHO")', '=IF(C46>0,"VERMELHO",IF(COUNTIF(CALC_DIVERSIFICACAO!$P$2:$P$101,"AMARELO")>0,"AMARELO","VERDE"))'),
    ]
    for row_idx, row in enumerate(alert_rows, 43):
        for col_idx, value in enumerate(row, 1):
            ws.cell(row_idx, col_idx).value = value
            ws.cell(row_idx, col_idx).fill = PatternFill("solid", fgColor=DARK_2)
            ws.cell(row_idx, col_idx).font = Font(color=WHITE)
        ws.cell(row_idx, 2).number_format = percent_fmt()
    for rng in ["D43:D46"]:
        ws.conditional_formatting.add(rng, FormulaRule(formula=['D43="VERMELHO"'], fill=PatternFill("solid", fgColor="7F1D1D")))
        ws.conditional_formatting.add(rng, FormulaRule(formula=['D43="AMARELO"'], fill=PatternFill("solid", fgColor="713F12")))
        ws.conditional_formatting.add(rng, FormulaRule(formula=['D43="VERDE"'], fill=PatternFill("solid", fgColor="14532D")))
    protect_formula_sheet(ws)


def write_docs() -> None:
    docs = {
        "DIAGNOSTICO_DA_PLANILHA.md": """# DIAGNOSTICO_DA_PLANILHA

## Status da auditoria

O arquivo `FIIs_Dashboard_Profissional_GoogleSheets.xlsx` nao estava presente no workspace. Por isso, nao foi possivel auditar abas, formulas, graficos, tabelas, automacoes e referencias cruzadas reais do workbook original.

## Achados tecnicos

- Repositorio inicial continha apenas `README.md`.
- Nao havia base transacional versionada.
- Nao havia master data de ativos.
- Nao havia formulas, graficos ou automacoes auditaveis.

## Recomendacao executada

Foi criada uma nova pasta de trabalho institucional com arquitetura em tres camadas: input, processamento e visualizacao. A posicao e calculada a partir de movimentacoes, com cadastro mestre de ativos, precos, dividendos, KPIs, rebalanceamento, simuladores, FIRE, projecoes e dashboards.
""",
        "MANUAL_DO_USUARIO.md": """# Manual do Usuario

1. Cadastre ativos em `ATIVOS`.
2. Lance todas as compras, vendas e eventos em `MOVIMENTACOES`.
3. Atualize `PRECOS` ou conecte formulas/API futuramente.
4. Lance rendimentos em `DIVIDENDOS`.
5. Defina pesos alvo em `METAS_ALOCACAO`.
6. Consulte `POSICAO_ATUAL`, `ALOCACAO`, `SIMULADOR_APORTES`, `FIRE`, `PROJECOES` e os dashboards.

Campos editaveis ficam destacados em bege. Formulas ficam protegidas para reduzir risco operacional.
""",
        "DOCUMENTACAO_TECNICA.md": """# Documentacao Tecnica

## Camadas

- INPUT: `ATIVOS`, `MOVIMENTACOES`, `DIVIDENDOS`, `PRECOS`, `PRECOS_HISTORICOS`, `METAS_ALOCACAO`, `PARAMETROS`.
- PROCESSAMENTO: `POSICAO_ATUAL`, `HISTORICO_MENSAL`, `KPI_ENGINE`, `CALC_DIVERSIFICACAO`, `ALOCACAO`, `SIMULADOR_APORTES`, `FIRE`, `PROJECOES`.
- VISUALIZACAO: `DASHBOARD_EXECUTIVO`, `DASHBOARD_DIVERSIFICACAO`.

Dashboards nao dependem diretamente das abas de input.
""",
        "FLUXOGRAMA_FUNCIONAMENTO.md": """# Fluxograma de Funcionamento

```mermaid
flowchart LR
  A[ATIVOS] --> P[POSICAO_ATUAL]
  M[MOVIMENTACOES] --> P
  D[DIVIDENDOS] --> P
  PR[PRECOS] --> P
  P --> K[KPI_ENGINE]
  P --> C[CALC_DIVERSIFICACAO]
  P --> AL[ALOCACAO]
  K --> DE[DASHBOARD_EXECUTIVO]
  C --> DD[DASHBOARD_DIVERSIFICACAO]
  AL --> S[SIMULADOR_APORTES]
  K --> F[FIRE]
  K --> PJ[PROJECOES]
```
""",
        "RELATORIO_MELHORIAS_IMPLEMENTADAS.md": """# Relatorio de Melhorias Implementadas

- Arquitetura profissional de tres camadas.
- Banco de dados transacional em `MOVIMENTACOES`.
- Master data multi-ativo em `ATIVOS`.
- Posicao consolidada automatica.
- Controle de dividendos e yields.
- Rebalanceamento e simulador de aportes.
- FIRE e projecoes de longo prazo.
- Dashboards escuros com KPIs, graficos e semaforos.
- Estrutura pronta para integracoes futuras.
""",
        "SUGESTOES_EVOLUCAO_FUTURA.md": """# Sugestoes de Evolucao Futura

- Importador de notas de corretagem B3.
- Apps Script para atualizar precos e dividendos.
- Integracao com Status Invest, Fundamentus, Yahoo Finance e APIs pagas.
- Apuracao fiscal multi-classe.
- Multi-carteira por titular, corretora e objetivo.
- Analises avancadas de risco: drawdown, VaR, beta e benchmarks.
""",
    }
    for filename, content in docs.items():
        path = Path(filename)
        if not path.exists():
            path.write_text(content, encoding="utf-8")


def main() -> None:
    wb = create_workbook()
    wb.save(OUTPUT_XLSX)
    # Load once to validate that the xlsx package is readable.
    load_workbook(OUTPUT_XLSX, data_only=False, read_only=True).close()
    write_docs()


if __name__ == "__main__":
    main()
