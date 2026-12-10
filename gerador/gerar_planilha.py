# -*- coding: utf-8 -*-
"""
GESTÃO BOVINA GARCIA - gerador do sistema em Excel (.xlsx)

Gera o arquivo GESTAO_BOVINA_GARCIA.xlsx com 15 abas interligadas, tabelas
estruturadas, validações, formatação condicional, indicadores e gráficos.

Uso:  python3 gerador/gerar_planilha.py [caminho_saida.xlsx]
"""
import re
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule, DataBarRule, CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.workbook.properties import CalcProperties
from openpyxl.comments import Comment

# ----------------------------------------------------------------------------
# Identidade visual
# ----------------------------------------------------------------------------
VERDE_ESC = "1B4332"
VERDE = "2D6A4F"
VERDE_MED = "52796F"
VERDE_CLARO = "D8F3DC"
VERDE_SUAVE = "EEF6F0"
DOURADO = "A47E3B"
DOURADO_CLARO = "F5EBD7"
CINZA = "F2F2F2"
CINZA_MED = "BFBFBF"
CINZA_ESC = "333333"
BRANCO = "FFFFFF"
LARANJA_CLARO = "FCE4D6"
LARANJA = "C55A11"
VERMELHO = "C00000"
VERMELHO_CLARO = "F8D7DA"
AZUL_CLARO = "DDEBF7"

FONTE = "Arial"

def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)

TAMANHOS = {7: 10, 8: 10, 8.5: 10, 9: 11, 10: 11, 11: 12, 12: 14, 13: 16, 15: 18, 16: 18, 18: 24, 22: 28}

def font(size=10, bold=False, color="000000", italic=False):
    """Letras maiores e sem itálico para facilitar a leitura."""
    return Font(name=FONTE, size=TAMANHOS.get(size, size), bold=bold, color=color, italic=False)

FINO = Side(style="thin", color=CINZA_MED)
BORDA = Border(left=FINO, right=FINO, top=FINO, bottom=FINO)
BORDA_BAIXO = Border(bottom=Side(style="medium", color=DOURADO))

F_DATA = "dd/mm/yyyy"
F_MES = "mmm/yyyy"
F_MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
F_INT = "#,##0"
F_KG = "#,##0.0"
F_ARROBA = "#,##0.00"
F_PCT = "0.0%"
F_GMD = "0.000"
F_HA = "#,##0.00"

# Tamanho inicial (linhas pré-formatadas) de cada tabela. As tabelas crescem
# automaticamente quando se digita logo abaixo da última linha (Excel).
N_LOTES = 200
N_MOV = 1000
N_COMPRAS = 500
N_PES = 1500
N_MED = 500
N_DESP = 2000
N_REC = 500
N_EST = 200
N_MOVEST = 1000
N_VIEW = 100   # linhas das telas CRIA / RECRIA / ENGORDA

S_PAINEL = "PAINEL PRINCIPAL"
S_LOTES = "CADASTRO DE LOTES"
S_REB = "REBANHO"
S_COMP = "COMPRAS DE ANIMAIS"
S_PES = "PESAGENS"
S_EVOL = "EVOLUÇÃO DE PESO"
S_CRIA = "CRIA"
S_RECRIA = "RECRIA"
S_ENG = "ENGORDA"
S_MED = "MEDICAMENTOS E TRATAMENTOS"
S_DESP = "DESPESAS"
S_REC = "RECEITAS"
S_EST = "ESTOQUE"
S_REL = "RELATÓRIOS"
S_CFG = "CONFIGURAÇÕES"

def q(sheet):
    return "'" + sheet + "'"

HDR_ROW = 8  # linha de cabeçalho padrão das tabelas de lançamento

# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def expand(tpl, tbl):
    """{@Coluna} -> linha atual da própria tabela; {Coluna} -> coluna inteira."""
    s = re.sub(r"\{@([^}]+)\}", lambda m: f"{tbl}[[#This Row],[{m.group(1)}]]", tpl)
    s = re.sub(r"\{([^}]+)\}", lambda m: f"{tbl}[[{m.group(1)}]]", s)
    return s

def col(tbl, c):
    return f"{tbl}[[{c}]]"

def set_widths(ws, widths):
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

SUBTITULOS = {
    "CONFIGURAÇÕES DO SISTEMA": "Células amarelas podem ser alteradas. Listas marcadas como FIXA não devem ser renomeadas.",
    "CADASTRO DE LOTES": "Um lote por linha. A quantidade atual é calculada automaticamente. Clique no  +  acima das colunas para ver detalhes.",
    "REBANHO – MOVIMENTAÇÕES E HISTÓRICO": "Nascimentos, mortes, transferências, ajustes e mudança de etapa. Compras e vendas têm abas próprias.",
    "COMPRAS DE ANIMAIS": "Cada compra entra automaticamente no lote de destino.",
    "PESAGENS": "Informe a quantidade de animais e o PESO TOTAL do grupo. O restante é automático.",
    "EVOLUÇÃO DE PESO E DESEMPENHO": "Escolha o lote na célula amarela. Tudo é calculado a partir da aba PESAGENS.",
    "CRIA – LOTES ATIVOS NA ETAPA": "Lotes ativos na etapa Cria. Nascimentos são lançados na aba REBANHO.",
    "RECRIA – LOTES ATIVOS NA ETAPA": "Lotes ativos na etapa Recria. Para mudar de etapa, lance 'Mudança de etapa' na aba REBANHO.",
    "ENGORDA – LOTES ATIVOS NA ETAPA": "Lotes ativos na etapa Engorda.",
    "MEDICAMENTOS E TRATAMENTOS": "Contador automático do período informado. Não substitui a orientação do veterinário.",
    "DESPESAS": "Todas as despesas, exceto a compra de animais (que vai em COMPRAS DE ANIMAIS).",
    "RECEITAS": "'Venda de animais' retira os animais do lote automaticamente.",
    "ESTOQUE DE INSUMOS": "Esquerda: produtos e saldo.  Direita: entradas e saídas.",
    "RELATÓRIOS GERENCIAIS": "Escolha um período nas células amarelas (em branco = todo o histórico).",
}

def title_block(ws, titulo, subtitulo, ncols, legenda=True):
    subtitulo = SUBTITULOS.get(titulo, subtitulo)
    last = L(ncols)
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value = titulo
    c.font = font(16, True, BRANCO)
    c.fill = fill(VERDE_ESC)
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    for i in range(1, ncols + 1):
        ws.cell(1, i).fill = fill(VERDE_ESC)
        ws.cell(2, i).fill = fill(DOURADO_CLARO)
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]
    c.value = subtitulo
    c.font = font(10, False, CINZA_ESC, True)
    c.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[2].height = 22
    if legenda:
        legend_row(ws, 3)

def legend_row(ws, r):
    c = ws.cell(r, 1, "Verde-escuro = obrigatório   •   Verde-claro = opcional   •   Dourado = automático (não digitar)")
    c.font = font(8, True, CINZA_ESC)


KPI_MANTER = {
    "CADASTRO DE LOTES": ["Lotes ativos", "Total de animais", "Lotes com pendências"],
    "REBANHO": ["Total de animais", "Nascimentos registrados", "Mortes registradas"],
    "COMPRAS DE ANIMAIS": ["Total investido em compras", "Animais comprados", "Valor médio por animal", "Lançamentos com pendência"],
    "PESAGENS": ["Pesagens registradas (linhas válidas)", "Data da pesagem mais recente", "Peso médio do rebanho (kg)", "Lançamentos com pendência"],
    "EVOLUÇÃO DE PESO": ["Categoria", "Quantidade atual", "Peso médio atual (kg)", "GMD acumulado (kg por dia)"],
    "CRIA": ["Animais na etapa", "Peso médio (kg)", "GMD médio ponderado (kg por dia)", "Despesas lançadas na etapa",
             "Matrizes na cria", "Bezerros(as) na cria", "Nascimentos – últimos 12 meses"],
    "RECRIA": ["Animais na etapa", "Peso médio (kg)", "GMD médio ponderado (kg por dia)", "Despesas lançadas na etapa"],
    "ENGORDA": ["Animais na etapa", "Peso médio (kg)", "GMD médio ponderado (kg por dia)", "Despesas lançadas na etapa"],
    "MEDICAMENTOS E TRATAMENTOS": ["Em andamento", "Próximos do término", "Agendados"],
    "DESPESAS": ["Despesas totais", "Despesas no mês atual", "Despesas no ano atual", "Lançamentos com pendência"],
    "RECEITAS": ["Receitas totais", "Venda de animais", "Animais vendidos", "Resultado financeiro"],
    "ESTOQUE": ["Produtos cadastrados", "Com estoque baixo", "Vencidos", "Próximos do vencimento"],
}

def kpi_strip(ws, row, items, start_col=1, span=2):
    """items: lista de (rótulo, fórmula, formato). Mostra só os indicadores essenciais da aba."""
    manter = KPI_MANTER.get(ws.title)
    if manter:
        items = [it for it in items if it[0] in manter]
    if len(items) <= 4:
        span = 3
    cidx = start_col
    for rot, f, fmt in items:
        a, b = L(cidx), L(cidx + span - 1)
        ws.merge_cells(f"{a}{row}:{b}{row}")
        ws.merge_cells(f"{a}{row+1}:{b}{row+1}")
        c = ws[f"{a}{row}"]
        c.value = rot
        c.font = font(8, True, CINZA_ESC)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v = ws[f"{a}{row+1}"]
        v.value = f
        v.font = font(13, True, VERDE_ESC)
        v.alignment = Alignment(horizontal="center", vertical="center")
        v.number_format = fmt
        for i in range(cidx, cidx + span):
            ws.cell(row, i).fill = fill(VERDE_SUAVE)
            ws.cell(row + 1, i).fill = fill(VERDE_SUAVE)
            ws.cell(row, i).border = Border(top=Side(style="medium", color=VERDE))
            ws.cell(row + 1, i).border = Border(bottom=Side(style="thin", color=CINZA_MED))
        cidx += span
    ws.row_dimensions[row].height = 24
    ws.row_dimensions[row + 1].height = 26

def section(ws, ref, text, color=VERDE):
    ws.merge_cells(ref)
    first = ref.split(":")[0]
    c = ws[first]
    c.value = text
    c.font = font(11, True, BRANCO)
    c.fill = fill(color)
    c.alignment = Alignment(vertical="center", indent=1)
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(ref)
    for cc in range(c1, c2 + 1):
        ws.cell(r1, cc).fill = fill(color)

def add_dv(ws, rng, kind, formula1=None, formula2=None, title=None, prompt=None,
           error=None, style="stop", allow_blank=True):
    if formula1 and formula1.startswith("="):
        formula1 = formula1[1:]   # no XML a fórmula da validação não leva "="
    if kind == "list":
        dv = DataValidation(type="list", formula1=formula1, allow_blank=allow_blank)
    elif kind == "date":
        dv = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)",
                            formula2="DATE(2100,12,31)", allow_blank=allow_blank)
    elif kind == "whole":
        dv = DataValidation(type="whole", operator="greaterThanOrEqual",
                            formula1=formula1 or "0", allow_blank=allow_blank)
    elif kind == "decimal":
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual",
                            formula1=formula1 or "0", allow_blank=allow_blank)
    elif kind == "decimal_gt0":
        dv = DataValidation(type="decimal", operator="greaterThan",
                            formula1="0", allow_blank=allow_blank)
    elif kind == "whole_gt0":
        dv = DataValidation(type="whole", operator="greaterThan",
                            formula1="0", allow_blank=allow_blank)
    else:
        raise ValueError(kind)
    dv.errorStyle = style
    dv.showErrorMessage = True
    dv.showInputMessage = bool(prompt)
    if title:
        dv.promptTitle = title[:32]
        dv.errorTitle = title[:32]
    if prompt:
        dv.prompt = prompt[:255]
    dv.error = (error or "Valor inválido para este campo.")[:255]
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv

STATUS_CF_DONE = set()

def status_cf(ws, rng, first_cell):
    """Formatação condicional padrão para colunas de situação / verificação."""
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=[f'LEFT({first_cell},1)="⚠"'],
                         fill=fill(LARANJA_CLARO), font=Font(name=FONTE, color=LARANJA, bold=True)))
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=[f'LEFT({first_cell},1)="⛔"'],
                         fill=fill(VERMELHO_CLARO), font=Font(name=FONTE, color=VERMELHO, bold=True)))
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=[f'LEFT({first_cell},1)="✔"'],
                         font=Font(name=FONTE, color=VERDE)))

def make_table(ws, tbl, header_row, start_col, cols, nrows, freeze=True):
    """Cria uma tabela estruturada pré-formatada.

    cols: lista de dicts com chaves
        n   nome do cabeçalho
        t   'req' | 'opt' | 'calc' | 'aux'
        f   fórmula (modelo com {@Col}/{Col}) para colunas calculadas
        w   largura
        fmt formato numérico
        dv  tupla (kind, formula1) para validação
        tip texto de ajuda (mensagem de entrada)
    """
    first = header_row + 1
    last = header_row + nrows
    hdr_colors = {"req": VERDE_ESC, "opt": VERDE_MED, "calc": DOURADO, "aux": CINZA_MED}
    info = {}
    for i, c in enumerate(cols):
        ci = start_col + i
        letter = L(ci)
        info[c["n"]] = letter
        h = ws.cell(header_row, ci, c["n"])
        h.fill = fill(hdr_colors[c["t"]])
        h.font = font(9, True, BRANCO if c["t"] != "aux" else "000000")
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        h.border = BORDA
        ws.column_dimensions[letter].width = max(c.get("w", 14), 16) if c["t"] == "calc" else c.get("w", 14)
        if c["t"] == "aux":
            ws.column_dimensions[letter].hidden = True
        tip = c.get("tip")
        if tip:
            h.comment = Comment(tip, "Gestão Bovina Garcia")
        formula = None
        if c.get("f"):
            formula = "=" + expand(c["f"], tbl)
        fmt = c.get("fmt")
        al = c.get("al")
        for r in range(first, last + 1):
            cell = ws.cell(r, ci)
            if formula:
                cell.value = formula
            if fmt:
                cell.number_format = fmt
            if c["t"] in ("calc", "aux"):
                cell.fill = fill(CINZA)
                cell.font = font(9, False, "333333")
            else:
                cell.font = font(10)
            if al:
                cell.alignment = Alignment(horizontal=al, vertical="center")
        if c.get("dv"):
            kind, f1 = c["dv"]
            req = c["t"] == "req"
            prompt = c.get("tip") or ""
            title = "Campo obrigatório" if req else c["n"]
            if req and not prompt:
                prompt = "Campo obrigatório."
            add_dv(ws, f"{letter}{first}:{letter}{last}", kind, f1, title=title,
                   prompt=prompt, style=c.get("dvstyle", "stop"))
    ws.row_dimensions[header_row].height = 42
    ref = f"{L(start_col)}{header_row}:{L(start_col + len(cols) - 1)}{last}"
    t = Table(displayName=tbl, ref=ref)
    tcs = []
    for i, c in enumerate(cols):
        tc = TableColumn(id=i + 1, name=c["n"])
        if c.get("f"):
            tc.calculatedColumnFormula = TableFormula(attr_text=expand(c["f"], tbl))
        tcs.append(tc)
    t.tableColumns = tcs
    from openpyxl.worksheet.filters import AutoFilter
    t.autoFilter = AutoFilter(ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True,
                                      showFirstColumn=False, showLastColumn=False,
                                      showColumnStripes=False)
    ws.add_table(t)
    if freeze:
        ws.freeze_panes = ws.cell(first, start_col + 1)
    return info, first, last

def std_status(blank, problema, chave_expr):
    """Colunas auxiliares padrão: problema, conta, chave e duplicidade + situação."""
    return [
        {"n": "Aux problema", "t": "aux", "f": f'IF({blank},"",{problema})', "w": 10},
        {"n": "Aux conta", "t": "aux", "f": f'IF({blank},"",IF({{@Aux problema}}="",1,0))', "w": 6},
        {"n": "Aux chave", "t": "aux", "f": f'IF({blank},"",{chave_expr})', "w": 10},
        {"n": "Aux duplicidade", "t": "aux",
         "f": 'IF({@Aux conta}=1,IF(SUMPRODUCT(--({Aux chave}={@Aux chave}))>1,1,0),"")', "w": 6},
    ]

def situacao_col(blank, nome="Situação do lançamento"):
    return {"n": nome, "t": "calc", "w": 46,
            "f": f'IF({blank},"",IF({{@Aux problema}}<>"",{{@Aux problema}}&" – NÃO contabilizado",'
                 f'IF({{@Aux duplicidade}}=1,"⚠ Possível duplicidade – confira (contabilizado)","✔ OK")))'}

def print_setup(ws, landscape=True):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    from openpyxl.worksheet.properties import PageSetupProperties
    if ws.sheet_properties.pageSetUpPr is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties()
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4


# ----------------------------------------------------------------------------
# Construção
# ----------------------------------------------------------------------------
def build(path):
    wb = Workbook()
    wb.remove(wb.active)
    order = [S_PAINEL, S_LOTES, S_REB, S_COMP, S_PES, S_EVOL, S_CRIA, S_RECRIA, S_ENG,
             S_MED, S_DESP, S_REC, S_EST, S_REL, S_CFG]
    ws_ = {n: wb.create_sheet(n) for n in order}
    for n, w in ws_.items():
        w.sheet_view.showGridLines = False
        w.sheet_properties.tabColor = DOURADO if n in (S_CFG, S_REL) else (VERDE_ESC if n == S_PAINEL else VERDE)
        w.sheet_view.zoomScale = 100

    def name(nm, ref):
        wb.defined_names[nm] = DefinedName(nm, attr_text=ref)

    # =====================================================================
    # 15. CONFIGURAÇÕES
    # =====================================================================
    ws = ws_[S_CFG]
    title_block(ws, "CONFIGURAÇÕES DO SISTEMA",
                "Parâmetros da propriedade, fatores de conversão, alertas e listas usadas nas caixas de seleção. "
                "Células com fundo amarelo-claro podem ser alteradas. Listas marcadas como FIXAS não devem ter os nomes alterados.",
                19, legenda=False)
    set_widths(ws, {"A": 2, "B": 34, "C": 16, "D": 44, "E": 3, "F": 36, "G": 14, "H": 44})
    INPUT_FILL = fill("FFF9DB")

    section(ws, "B4:D4", "DADOS DA PROPRIEDADE")
    prop = [
        ("Nome da propriedade", "GESTÃO BOVINA GARCIA", None, "cfgNome",
         "Pecuária bovina de corte · cria, recria e engorda · pequena ou média propriedade."),
        ("Área total (alqueires)", 25, F_HA, "cfgAlqTotal", "Informado pelo proprietário."),
        ("Área de pastagem (alqueires)", 22, F_HA, "cfgAlqPast", "Informado pelo proprietário."),
        ("Fator de conversão (hectares por alqueire)", 4.84, "0.0000", "cfgFator",
         "Alqueire goiano = 4,84 ha (padrão inicial). Paulista = 2,42 ha; mineiro = 4,84 ha. Ajuste se necessário."),
        ("Área restante (alqueires)", "=cfgAlqTotal-cfgAlqPast", F_HA, "cfgAlqRest",
         "Automático. Uso da área restante não informado (sede, reserva, lavoura etc.) – não é considerada pastagem."),
        ("Área total (hectares)", "=cfgAlqTotal*cfgFator", F_HA, "cfgHaTotal", "Automático."),
        ("Área de pastagem (hectares)", "=cfgAlqPast*cfgFator", F_HA, "cfgHaPast", "Automático. Base da taxa de lotação."),
        ("Área restante (hectares)", "=cfgAlqRest*cfgFator", F_HA, "cfgHaRest", "Automático."),
    ]
    r = 5
    for rot, val, fmt, nm, nota in prop:
        ws.cell(r, 2, rot).font = font(10, True)
        c = ws.cell(r, 3, val)
        c.font = font(11, True, VERDE_ESC)
        c.border = BORDA
        c.alignment = Alignment(horizontal="center")
        if fmt:
            c.number_format = fmt
        if not (isinstance(val, str) and val.startswith("=")):
            c.fill = INPUT_FILL
        else:
            c.fill = fill(CINZA)
        ws.cell(r, 4, nota).font = font(8, False, CINZA_ESC, True)
        ws.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="center")
        name(nm, f"{q(S_CFG)}!$C${r}")
        r += 1
    add_dv(ws, "C6:C8", "decimal", "0", title="Área / fator", prompt="Informe um número maior ou igual a zero.")
    ws.merge_cells("B13:D14")
    ws["B13"] = ("⚠ Áreas iniciais SUJEITAS A CONFIRMAÇÃO: entendido que 25 alqueires são a área total e 22 alqueires a pastagem, "
                 "em alqueire goiano (4,84 ha). Se estiver diferente, corrija as células amarelas acima.")
    ws["B13"].font = font(9, True, "7F6000")
    ws["B13"].fill = fill("FFF2CC")
    ws["B13"].alignment = Alignment(wrap_text=True, vertical="center")

    section(ws, "F4:H4", "PARÂMETROS E ALERTAS")
    params = [
        ("Quilos por arroba (kg)", 15, F_KG, "cfgKgArroba", "Padrão inicial: 15 kg. Altere se usar outra referência (ex.: 30 kg de peso vivo)."),
        ("Peso de 1 Unidade Animal – UA (kg)", 450, F_INT, "cfgPesoUA", "Referência usual: 450 kg de peso vivo. Usado na taxa de lotação (UA/ha)."),
        ("Aviso de término de tratamento (dias antes)", 3, F_INT, "cfgDiasAvisoTrat", "Tratamentos com até este nº de dias restantes ficam em alerta."),
        ("Aviso de vencimento de estoque (dias antes)", 30, F_INT, "cfgDiasAvisoVenc", "Produtos que vencem dentro deste prazo ficam em alerta."),
        ("Pesagem desatualizada após (dias)", 90, F_INT, "cfgDiasSemPesagem", "Lotes ativos sem pesagem há mais dias que isso geram alerta."),
        ("Peso médio mínimo aceito (kg por animal)", 20, F_INT, "cfgPesoMin", "Proteção contra confusão entre peso total e peso médio."),
        ("Peso médio máximo aceito (kg por animal)", 1500, F_INT, "cfgPesoMax", "Pesagens fora da faixa não são contabilizadas e geram aviso."),
        ("Data de referência (hoje)", "=TODAY()", F_DATA, "cfgHoje", "Automático: data atual do computador (função HOJE)."),
    ]
    r = 5
    for rot, val, fmt, nm, nota in params:
        ws.cell(r, 6, rot).font = font(10, True)
        c = ws.cell(r, 7, val)
        c.font = font(11, True, VERDE_ESC)
        c.border = BORDA
        c.alignment = Alignment(horizontal="center")
        c.number_format = fmt
        c.fill = fill(CINZA) if str(val).startswith("=") else INPUT_FILL
        ws.cell(r, 8, nota).font = font(8, False, CINZA_ESC, True)
        ws.cell(r, 8).alignment = Alignment(wrap_text=True, vertical="center")
        name(nm, f"{q(S_CFG)}!$G${r}")
        r += 1
    add_dv(ws, "G5:G11", "decimal_gt0", title="Parâmetro", prompt="Informe um número maior que zero.")
    for rr in range(5, 13):
        ws.row_dimensions[rr].height = 26

    # ---- Listas ---------------------------------------------------------
    LH = 45   # linha de cabeçalho das listas
    LF, LL = LH + 1, LH + 50
    section(ws, f"B{LH-2}:S{LH-2}", "LISTAS DAS CAIXAS DE SELEÇÃO  (acrescente itens nas linhas em branco, sem deixar linhas vazias no meio)")
    listas = [
        # (coluna, cabeçalho, itens, nome, fixa?)
        ("B", "Categorias de animais", ["Bezerros", "Bezerras", "Garrotes", "Novilhas", "Vacas", "Touros", "Bois em engorda"], "lstCategorias", False),
        ("C", "Grupo da categoria (indicadores de CRIA)", ["Bezerro(a)", "Bezerro(a)", "Outro", "Outro", "Matriz", "Reprodutor", "Outro"], None, False),
        ("E", "Sexo (FIXA)", ["Macho", "Fêmea", "Misto"], "lstSexo", True),
        ("F", "Finalidade", ["Cria", "Recria", "Engorda", "Reprodução", "Venda", "Outra"], "lstFinalidade", False),
        ("G", "Etapas produtivas (FIXA)", ["Cria", "Recria", "Engorda"], "lstEtapas", True),
        ("H", "Situação do lote (FIXA)", ["Ativo", "Encerrado"], "lstSituacao", True),
        ("I", "Tipo de pesagem (FIXA)", ["Coletiva", "Individual"], "lstTipoPesagem", True),
        ("J", "Categorias de despesa", ["Alimentação", "Medicamentos", "Vacinas", "Mão de obra", "Frete", "Combustível",
                                         "Manutenção", "Pastagem", "Reprodução", "Outros"], "lstCatDespesa", False),
        ("K", "Formas de pagamento", ["Dinheiro", "PIX", "Cartão de débito", "Cartão de crédito", "Boleto",
                                       "Transferência bancária", "Cheque", "A prazo"], "lstPagamento", False),
        ("L", "Etapa da despesa (FIXA)", ["Cria", "Recria", "Engorda", "Geral"], "lstEtapaDesp", True),
        ("M", "Tipos de receita (FIXA)", ["Venda de animais", "Outras receitas"], "lstTipoReceita", True),
        ("N", "Categorias de estoque", ["Medicamentos", "Vacinas", "Sal mineral", "Ração", "Suplementos",
                                         "Sementes", "Fertilizantes", "Combustível", "Outros"], "lstCatEstoque", False),
        ("O", "Unidades", ["kg", "g", "L", "mL", "dose", "frasco", "saco", "unidade", "t"], "lstUnidades", False),
        ("P", "Movimento de estoque (FIXA)", ["Entrada", "Saída"], "lstTipoMovEst", True),
        ("R", "Tipos de movimentação do rebanho (FIXA)",
         ["Nascimento", "Entrada diversa", "Ajuste de inventário (+)", "Morte", "Saída diversa",
          "Ajuste de inventário (-)", "Transferência entre lotes", "Mudança de etapa"], "lstTipoMov", True),
        ("S", "Efeito no lote (FIXA)",
         ["Entrada", "Entrada", "Entrada", "Saída", "Saída", "Saída", "Transferência", "Sem efeito"], None, True),
    ]
    for letter, hdr, itens, nm, fixa in listas:
        h = ws[f"{letter}{LH}"]
        h.value = hdr
        h.fill = fill(VERDE_ESC if not fixa else CINZA_ESC)
        h.font = font(9, True, BRANCO)
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i in range(50):
            c = ws[f"{letter}{LF+i}"]
            c.border = BORDA
            c.font = font(10)
            if i < len(itens):
                c.value = itens[i]
            if not fixa:
                c.fill = INPUT_FILL
            else:
                c.fill = fill(CINZA)
        if ws.column_dimensions[letter].width in (None, 13) or letter not in ("B", "C", "D", "F", "G", "H"):
            ws.column_dimensions[letter].width = 20
        if nm:
            name(nm, f"OFFSET({q(S_CFG)}!${letter}${LF},0,0,MAX(1,COUNTA({q(S_CFG)}!${letter}${LF}:${letter}${LL})),1)")
    ws.row_dimensions[LH].height = 44
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["R"].width = 30
    ws.column_dimensions["S"].width = 16
    add_dv(ws, f"C{LF}:C{LL}", "list", '"Matriz,Bezerro(a),Reprodutor,Outro"', title="Grupo",
           prompt="Matriz e Bezerro(a) alimentam os indicadores da aba CRIA.")
    name("cfgCatLista", f"{q(S_CFG)}!$B${LF}:$B${LL}")
    name("cfgCatGrupo", f"{q(S_CFG)}!$C${LF}:$C${LL}")
    name("cfgMovTipos", f"{q(S_CFG)}!$R${LF}:$R${LF+7}")
    name("cfgMovEfeito", f"{q(S_CFG)}!$S${LF}:$S${LF+7}")
    name("cfgCatDespLista", f"{q(S_CFG)}!$J${LF}:$J${LL}")
    CFG_LF = LF

    # =====================================================================
    # 2. CADASTRO DE LOTES
    # =====================================================================
    ws = ws_[S_LOTES]
    T = "tblLotes"
    id_ = "{@ID do lote}"
    lb = f'{id_}=""'
    cols = [
        {"n": "ID do lote", "t": "req", "w": 14, "tip": "Código único do lote (ex.: L01, RECRIA-2026-1). Não repita IDs."},
        {"n": "Categoria", "t": "req", "w": 16, "dv": ("list", "=lstCategorias"), "tip": "Escolha a categoria (lista editável em CONFIGURAÇÕES)."},
        {"n": "Sexo", "t": "req", "w": 9, "dv": ("list", "=lstSexo"), "tip": "Macho, Fêmea ou Misto (lote com machos e fêmeas)."},
        {"n": "Quantidade inicial", "t": "req", "w": 11, "fmt": F_INT, "dv": ("whole", "0"),
         "tip": "Animais que JÁ ESTAVAM na propriedade ao cadastrar o lote. Se o lote foi formado por compra, informe 0 e lance a compra em COMPRAS DE ANIMAIS (evita contagem dupla)."},
        {"n": "Data de entrada", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None), "tip": "Data de formação/entrada do lote."},
        {"n": "Origem", "t": "opt", "w": 16},
        {"n": "Finalidade", "t": "opt", "w": 12, "dv": ("list", "=lstFinalidade")},
        {"n": "Etapa inicial", "t": "req", "w": 10, "dv": ("list", "=lstEtapas"),
         "tip": "Etapa do lote no cadastro. Para mudar de etapa depois, lance 'Mudança de etapa' na aba REBANHO (mantém o histórico)."},
        {"n": "Situação", "t": "req", "w": 10, "dv": ("list", "=lstSituacao")},
        {"n": "Observações", "t": "opt", "w": 24},
        {"n": "Compras", "t": "calc", "w": 9, "fmt": F_INT,
         "f": f'IF({lb},"",SUMIFS(tblCompras[[Quantidade]],tblCompras[[Lote de destino]],{id_},tblCompras[[Aux conta]],1))'},
        {"n": "Nascimentos e entradas", "t": "calc", "w": 11, "fmt": F_INT,
         "f": f'IF({lb},"",SUMIFS(tblMov[[Quantidade]],tblMov[[Lote]],{id_},tblMov[[Aux efeito]],"Entrada",tblMov[[Aux conta]],1)'
              f'+SUMIFS(tblMov[[Quantidade]],tblMov[[Lote destino]],{id_},tblMov[[Aux efeito]],"Transferência",tblMov[[Aux conta]],1))',
         "tip": "Nascimentos, entradas diversas, ajustes (+) e transferências RECEBIDAS de outros lotes."},
        {"n": "Vendas", "t": "calc", "w": 8, "fmt": F_INT,
         "f": f'IF({lb},"",SUMIFS(tblRec[[Quantidade vendida]],tblRec[[Lote relacionado]],{id_},tblRec[[Tipo de receita]],"Venda de animais",tblRec[[Aux conta]],1))'},
        {"n": "Mortes", "t": "calc", "w": 8, "fmt": F_INT,
         "f": f'IF({lb},"",SUMIFS(tblMov[[Quantidade]],tblMov[[Lote]],{id_},tblMov[[Tipo de movimentação]],"Morte",tblMov[[Aux conta]],1))'},
        {"n": "Outras saídas e transferências", "t": "calc", "w": 12, "fmt": F_INT,
         "f": f'IF({lb},"",SUMIFS(tblMov[[Quantidade]],tblMov[[Lote]],{id_},tblMov[[Aux efeito]],"Saída",tblMov[[Aux conta]],1)-{{@Mortes}}'
              f'+SUMIFS(tblMov[[Quantidade]],tblMov[[Lote]],{id_},tblMov[[Aux efeito]],"Transferência",tblMov[[Aux conta]],1))',
         "tip": "Saídas diversas, ajustes (-) e transferências ENVIADAS para outros lotes."},
        {"n": "Quantidade atual", "t": "calc", "w": 10, "fmt": F_INT,
         "f": f'IF({lb},"",N({{@Quantidade inicial}})+{{@Compras}}+{{@Nascimentos e entradas}}-{{@Vendas}}-{{@Mortes}}-{{@Outras saídas e transferências}})'},
        {"n": "Etapa atual", "t": "calc", "w": 10,
         "f": f'IF({lb},"",IF(_xlfn.MAXIFS(tblMov[[Data]],tblMov[[Lote]],{id_},tblMov[[Tipo de movimentação]],"Mudança de etapa",tblMov[[Aux conta]],1)=0,{{@Etapa inicial}},'
              f'IFERROR(INDEX(tblMov[[Nova etapa]],MATCH({id_}&"|"&_xlfn.MAXIFS(tblMov[[Data]],tblMov[[Lote]],{id_},tblMov[[Tipo de movimentação]],"Mudança de etapa",tblMov[[Aux conta]],1),tblMov[[Aux chave etapa]],0))&"",{{@Etapa inicial}})))'},
        {"n": "Data da última pesagem", "t": "calc", "w": 12, "fmt": F_DATA, "al": "center",
         "f": f'IF({lb},"",IF(COUNTIF(tblEvol[[Lote]],{id_})=0,"Sem pesagem",_xlfn.MAXIFS(tblEvol[[Data da pesagem]],tblEvol[[Lote]],{id_})))'},
        {"n": "Peso médio atual (kg)", "t": "calc", "w": 11, "fmt": F_KG, "al": "center",
         "f": f'IF({lb},"",IF(ISNUMBER({{@Data da última pesagem}}),INDEX(tblEvol[[Peso médio atual (kg)]],MATCH({id_}&"|"&{{@Data da última pesagem}},tblEvol[[Aux chave]],0)),"Sem pesagem"))'},
        {"n": "Peso total estimado (kg)", "t": "calc", "w": 12, "fmt": F_KG, "al": "center",
         "f": f'IF({lb},"",IF(ISNUMBER({{@Peso médio atual (kg)}}),{{@Peso médio atual (kg)}}*MAX(0,{{@Quantidade atual}}),"Dados insuficientes"))',
         "tip": "Peso médio da última pesagem do lote × quantidade atual."},
        {"n": "Arrobas estimadas", "t": "calc", "w": 10, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({lb},"",IF(ISNUMBER({{@Peso total estimado (kg)}}),{{@Peso total estimado (kg)}}/cfgKgArroba,"Dados insuficientes"))'},
        {"n": "GMD último período (kg por dia)", "t": "calc", "w": 12, "fmt": F_GMD, "al": "center",
         "f": f'IF({lb},"",IF(ISNUMBER({{@Data da última pesagem}}),INDEX(tblEvol[[GMD (kg por animal por dia)]],MATCH({id_}&"|"&{{@Data da última pesagem}},tblEvol[[Aux chave]],0)),"Dados insuficientes"))'},
        {"n": "Aux primeira pesagem", "t": "aux", "fmt": F_DATA,
         "f": f'IF({lb},"",IF(ISNUMBER({{@Data da última pesagem}}),_xlfn.MINIFS(tblEvol[[Data da pesagem]],tblEvol[[Lote]],{id_}),""))'},
        {"n": "Aux peso primeira", "t": "aux",
         "f": f'IF(ISNUMBER({{@Aux primeira pesagem}}),INDEX(tblEvol[[Peso médio atual (kg)]],MATCH({id_}&"|"&{{@Aux primeira pesagem}},tblEvol[[Aux chave]],0)),"")'},
        {"n": "GMD acumulado (kg por dia)", "t": "calc", "w": 12, "fmt": F_GMD, "al": "center",
         "f": f'IF({lb},"",IF(AND(ISNUMBER({{@Aux primeira pesagem}}),ISNUMBER({{@Data da última pesagem}})),IF({{@Data da última pesagem}}>{{@Aux primeira pesagem}},'
              f'({{@Peso médio atual (kg)}}-{{@Aux peso primeira}})/({{@Data da última pesagem}}-{{@Aux primeira pesagem}}),"Dados insuficientes"),"Dados insuficientes"))',
         "tip": "(Peso médio da última pesagem − peso médio da primeira pesagem) ÷ dias entre elas."},
        {"n": "Arrobas produzidas (estimado)", "t": "calc", "w": 12, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({lb},"",IF(ISNUMBER({{@GMD acumulado (kg por dia)}}),({{@Peso médio atual (kg)}}-{{@Aux peso primeira}})*MAX(0,{{@Quantidade atual}})/cfgKgArroba,"Dados insuficientes"))',
         "tip": "Ganho de peso médio desde a primeira pesagem × quantidade atual ÷ kg por arroba."},
        {"n": "Valor de compra", "t": "calc", "w": 13, "fmt": F_MOEDA,
         "f": f'IF({lb},"",SUMIFS(tblCompras[[Valor total]],tblCompras[[Lote de destino]],{id_},tblCompras[[Aux conta]],1))'},
        {"n": "Despesas diretas", "t": "calc", "w": 13, "fmt": F_MOEDA,
         "f": f'IF({lb},"",SUMIFS(tblDesp[[Valor]],tblDesp[[Lote relacionado]],{id_},tblDesp[[Aux conta]],1))',
         "tip": "Despesas lançadas em DESPESAS com este lote informado."},
        {"n": "Custo direto por animal", "t": "calc", "w": 12, "fmt": F_MOEDA, "al": "center",
         "f": f'IF({lb},"",IF(N({{@Quantidade atual}})>0,{{@Despesas diretas}}/{{@Quantidade atual}},"Dados insuficientes"))',
         "tip": "Despesas diretas ÷ quantidade atual do lote (não inclui o valor de compra)."},
        {"n": "Custo por arroba produzida", "t": "calc", "w": 12, "fmt": F_MOEDA, "al": "center",
         "f": f'IF({lb},"",IF(AND(ISNUMBER({{@Arrobas produzidas (estimado)}}),N({{@Arrobas produzidas (estimado)}})>0),{{@Despesas diretas}}/{{@Arrobas produzidas (estimado)}},"Dados insuficientes"))'},
        {"n": "Verificação do cadastro", "t": "calc", "w": 46,
         "f": f'IF({lb},IF(COUNTA({{@Categoria}},{{@Sexo}},{{@Quantidade inicial}},{{@Data de entrada}})>0,"⚠ Informe o ID do lote",""),IF({{@Aux problemas}}="","✔ OK",LEFT({{@Aux problemas}},LEN({{@Aux problemas}})-2)))'},
        # auxiliares
        {"n": "Aux id duplicado", "t": "aux", "f": f'IF({lb},"",IF(COUNTIF({{ID do lote}},{id_})>1,1,0))'},
        {"n": "Aux incompleto", "t": "aux",
         "f": f'IF({lb},"",IF(OR({{@Categoria}}="",{{@Sexo}}="",{{@Quantidade inicial}}="",{{@Data de entrada}}="",{{@Etapa inicial}}="",{{@Situação}}=""),1,0))'},
        {"n": "Aux dupla contagem", "t": "aux",
         "f": f'IF({lb},"",IF(AND(N({{@Quantidade inicial}})>0,COUNTIFS(tblCompras[[Lote de destino]],{id_},tblCompras[[Data]],{{@Data de entrada}},tblCompras[[Aux conta]],1)>0),1,0))'},
        {"n": "Aux pesagem pendente", "t": "aux",
         "f": f'IF({lb},"",IF(AND({{@Situação}}="Ativo",N({{@Quantidade atual}})>0),IF(ISNUMBER({{@Data da última pesagem}}),IF(cfgHoje-{{@Data da última pesagem}}>cfgDiasSemPesagem,1,0),1),0))'},
        {"n": "Aux situação incoerente", "t": "aux",
         "f": f'IF({lb},"",IF(OR(AND({{@Situação}}="Ativo",{{@Quantidade atual}}=0),AND({{@Situação}}="Encerrado",{{@Quantidade atual}}>0)),1,0))'},
        {"n": "Aux problemas", "t": "aux",
         "f": f'IF({lb},"",IF({{@Aux id duplicado}}=1,"⛔ ID duplicado; ","")&IF({{@Aux incompleto}}=1,"⚠ Campos obrigatórios em branco; ","")'
              f'&IF({{@Quantidade atual}}<0,"⛔ Saldo negativo (saídas maiores que entradas); ","")'
              f'&IF({{@Aux dupla contagem}}=1,"⚠ Possível contagem dupla: quantidade inicial e compra na data de entrada; ","")'
              f'&IF(AND({{@Situação}}="Ativo",{{@Quantidade atual}}=0),"⚠ Lote ativo sem animais; ","")'
              f'&IF(AND({{@Situação}}="Encerrado",{{@Quantidade atual}}>0),"⚠ Lote encerrado com animais; ","")'
              f'&IF({{@Aux pesagem pendente}}=1,"⚠ Pesagem pendente ou desatualizada; ",""))'},
        {"n": "Aux grupo categoria", "t": "aux",
         "f": f'IF({lb},"",IFERROR(INDEX(cfgCatGrupo,MATCH({{@Categoria}},cfgCatLista,0))&"","Outro"))'},
        {"n": "Aux qtd com peso", "t": "aux",
         "f": f'IF({lb},0,IF(ISNUMBER({{@Peso médio atual (kg)}}),MAX(0,{{@Quantidade atual}}),0))'},
        {"n": "Aux gmd x qtd", "t": "aux",
         "f": f'IF({lb},0,IF(ISNUMBER({{@GMD último período (kg por dia)}}),{{@GMD último período (kg por dia)}}*MAX(0,{{@Quantidade atual}}),0))'},
        {"n": "Aux qtd com gmd", "t": "aux",
         "f": f'IF({lb},0,IF(ISNUMBER({{@GMD último período (kg por dia)}}),MAX(0,{{@Quantidade atual}}),0))'},
        {"n": "Aux chave etapa", "t": "aux",
         "f": f'IF(AND({id_}<>"",{{@Situação}}="Ativo"),{{@Etapa atual}}&"|"&COUNTIFS(INDEX({{Etapa atual}},1):{{@Etapa atual}},{{@Etapa atual}},INDEX({{Situação}},1):{{@Situação}},"Ativo",INDEX({{ID do lote}},1):{id_},"<>"),"")'},
        {"n": "Aux seq ativo", "t": "aux",
         "f": f'IF(AND({id_}<>"",{{@Situação}}="Ativo"),COUNTIFS(INDEX({{Situação}},1):{{@Situação}},"Ativo",INDEX({{ID do lote}},1):{id_},"<>"),"")'},
    ]
    title_block(ws, "CADASTRO DE LOTES",
                "Cadastre cada lote uma única vez. A quantidade atual é calculada automaticamente: quantidade inicial + compras + nascimentos/entradas − vendas − mortes − outras saídas. "
                "Não altere a quantidade inicial para registrar movimentações: use REBANHO, COMPRAS e RECEITAS.", 20)
    kpi_strip(ws, 5, [
        ("Lotes cadastrados", '=COUNTA(tblLotes[[ID do lote]])', F_INT),
        ("Lotes ativos", '=COUNTIFS(tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>")', F_INT),
        ("Lotes encerrados", '=COUNTIFS(tblLotes[[Situação]],"Encerrado",tblLotes[[ID do lote]],"<>")', F_INT),
        ("Total de animais", '=SUM(tblLotes[[Quantidade atual]])', F_INT),
        ("Peso total estimado (kg)", '=SUM(tblLotes[[Peso total estimado (kg)]])', F_KG),
        ("Lotes com pendências", '=SUMPRODUCT(--(tblLotes[[Aux problemas]]<>""))', F_INT),
    ])
    principais = ["ID do lote", "Categoria", "Sexo", "Quantidade inicial", "Data de entrada", "Origem", "Finalidade",
                  "Etapa inicial", "Situação", "Observações", "Quantidade atual", "Etapa atual", "Data da última pesagem",
                  "Peso médio atual (kg)", "GMD último período (kg por dia)", "Verificação do cadastro"]
    detalhes = ["Compras", "Nascimentos e entradas", "Vendas", "Mortes", "Outras saídas e transferências",
                "Peso total estimado (kg)", "Arrobas estimadas", "GMD acumulado (kg por dia)", "Arrobas produzidas (estimado)",
                "Valor de compra", "Despesas diretas", "Custo direto por animal", "Custo por arroba produzida"]
    by = {c["n"]: c for c in cols}
    cols = [by[n] for n in principais] + [by[n] for n in detalhes] + [c for c in cols if c["n"] not in principais + detalhes]
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_LOTES)
    d1, d2 = info[detalhes[0]], info[detalhes[-1]]
    ws.column_dimensions.group(d1, d2, hidden=True, outline_level=1)
    ws.column_dimensions[d1].width = 12
    ws[f"{d1}7"] = "Detalhes: entradas, saídas, peso, desempenho e custos  (clique no  +  acima)"
    ws[f"{d1}7"].font = font(8, True, DOURADO)
    ws.sheet_properties.outlinePr.summaryRight = False
    vc = info["Verificação do cadastro"]
    status_cf(ws, f"{vc}{f0}:{vc}{l0}", f"{vc}{f0}")
    qa = info["Quantidade atual"]
    ws.conditional_formatting.add(f"{qa}{f0}:{qa}{l0}",
                                  CellIsRule(operator="lessThan", formula=["0"], fill=fill(VERMELHO_CLARO), font=Font(name=FONTE, color=VERMELHO, bold=True)))
    # ID duplicado: validação personalizada
    dv = DataValidation(type="custom", formula1=f"COUNTIF($A${f0}:$A${l0},A{f0})=1", allow_blank=True)
    dv.error = "Este ID de lote já existe. Cada lote deve ter um ID único."
    dv.errorTitle = "ID duplicado"
    dv.promptTitle = "Campo obrigatório"
    dv.prompt = "Código único do lote (ex.: L01). Não repita IDs."
    dv.showInputMessage = True
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    dv.add(f"A{f0}:A{l0}")
    name("lstLotes", f"OFFSET({q(S_LOTES)}!$A${f0},0,0,MAX(1,COUNTA(tblLotes[[ID do lote]])),1)")
    print_setup(ws)

    # =====================================================================
    # 3. REBANHO (movimentações)
    # =====================================================================
    ws = ws_[S_REB]
    T = "tblMov"
    blank = 'AND({@Data}="",{@Tipo de movimentação}="",{@Lote}="",{@Quantidade}="")'
    problema = ('IF(OR({@Data}="",{@Tipo de movimentação}="",{@Lote}=""),"⚠ Incompleto: informe data, tipo e lote",'
                'IF(NOT(ISNUMBER({@Data})),"⚠ Data inválida",'
                'IF({@Aux efeito}="Inválido","⚠ Tipo de movimentação inválido",'
                'IF(COUNTIF(tblLotes[[ID do lote]],{@Lote})=0,"⚠ Lote não cadastrado",'
                'IF({@Aux efeito}="Sem efeito",IF({@Nova etapa}="","⚠ Informe a nova etapa",IF(COUNTIF(lstEtapas,{@Nova etapa})=0,"⚠ Etapa inválida","")),'
                'IF(NOT(ISNUMBER({@Quantidade})),"⚠ Informe a quantidade",'
                'IF(OR({@Quantidade}<=0,{@Quantidade}<>INT({@Quantidade})),"⚠ Quantidade deve ser número inteiro maior que zero",'
                'IF({@Aux efeito}="Transferência",IF({@Lote destino}="","⚠ Informe o lote destino",'
                'IF(COUNTIF(tblLotes[[ID do lote]],{@Lote destino})=0,"⚠ Lote destino não cadastrado",'
                'IF({@Lote destino}={@Lote},"⚠ Lote de origem e destino iguais",""))),""))))))))')
    chave = '{@Data}&"|"&{@Tipo de movimentação}&"|"&{@Lote}&"|"&{@Lote destino}&"|"&{@Quantidade}&"|"&{@Nova etapa}'
    cols = [
        {"n": "Data", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None), "tip": "Data da movimentação."},
        {"n": "Tipo de movimentação", "t": "req", "w": 24, "dv": ("list", "=lstTipoMov"),
         "tip": "Compras e vendas NÃO são lançadas aqui (use COMPRAS DE ANIMAIS e RECEITAS). Transferência: um único lançamento retira do lote e entrega no lote destino."},
        {"n": "Lote", "t": "req", "w": 14, "dv": ("list", "=lstLotes"), "tip": "Lote afetado (na transferência: lote de ORIGEM)."},
        {"n": "Lote destino", "t": "opt", "w": 14, "dv": ("list", "=lstLotes"), "tip": "Somente para 'Transferência entre lotes'."},
        {"n": "Quantidade", "t": "opt", "w": 11, "fmt": F_INT, "dv": ("whole_gt0", None),
         "tip": "Número de animais (obrigatório, exceto em 'Mudança de etapa')."},
        {"n": "Nova etapa", "t": "opt", "w": 11, "dv": ("list", "=lstEtapas"), "tip": "Somente para 'Mudança de etapa'."},
        {"n": "Observações", "t": "opt", "w": 30},
        {"n": "Aux efeito", "t": "aux",
         "f": 'IF({@Tipo de movimentação}="","",IFERROR(INDEX(cfgMovEfeito,MATCH({@Tipo de movimentação},cfgMovTipos,0))&"","Inválido"))'},
        situacao_col(blank),
        *std_status(blank, problema, chave),
        {"n": "Aux chave etapa", "t": "aux",
         "f": 'IF(AND({@Tipo de movimentação}="Mudança de etapa",{@Aux conta}=1),{@Lote}&"|"&{@Data},"")'},
    ]
    title_block(ws, "REBANHO – MOVIMENTAÇÕES E HISTÓRICO",
                "Registre aqui nascimentos, mortes, transferências entre lotes, ajustes de inventário, outras entradas/saídas e mudanças de etapa. "
                "Cada fato deve ser lançado UMA vez. Compras → aba COMPRAS DE ANIMAIS. Vendas → aba RECEITAS (tipo 'Venda de animais').", 12)
    kpi_strip(ws, 5, [
        ("Total de animais", '=SUM(tblLotes[[Quantidade atual]])', F_INT),
        ("Machos", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Sexo]],"Macho")', F_INT),
        ("Fêmeas", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Sexo]],"Fêmea")', F_INT),
        ("Lotes mistos (sexo não discriminado)", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Sexo]],"Misto")', F_INT),
        ("Nascimentos registrados", '=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Nascimento",tblMov[[Aux conta]],1)', F_INT),
        ("Mortes registradas", '=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Morte",tblMov[[Aux conta]],1)', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_MOV)
    sc = info["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    print_setup(ws)

    # =====================================================================
    # 4. COMPRAS DE ANIMAIS
    # =====================================================================
    ws = ws_[S_COMP]
    T = "tblCompras"
    blank = 'AND({@Data}="",{@Quantidade}="",{@Valor total}="",{@Lote de destino}="")'
    problema = ('IF(OR({@Data}="",{@Categoria}="",{@Sexo}="",{@Quantidade}="",{@Valor total}="",{@Lote de destino}=""),'
                '"⚠ Incompleto: informe data, categoria, sexo, quantidade, valor e lote",'
                'IF(NOT(ISNUMBER({@Data})),"⚠ Data inválida",'
                'IF(NOT(ISNUMBER({@Quantidade})),"⚠ Quantidade inválida",'
                'IF(OR({@Quantidade}<=0,{@Quantidade}<>INT({@Quantidade})),"⚠ Quantidade deve ser inteira e maior que zero",'
                'IF(NOT(ISNUMBER({@Valor total})),"⚠ Valor inválido",IF({@Valor total}<0,"⚠ Valor negativo",'
                'IF(AND({@Peso total (kg)}<>"",NOT(ISNUMBER({@Peso total (kg)}))),"⚠ Peso inválido",'
                'IF(COUNTIF(tblLotes[[ID do lote]],{@Lote de destino})=0,"⚠ Lote de destino não cadastrado",""))))))))')
    chave = '{@Data}&"|"&{@Origem}&"|"&{@Quantidade}&"|"&{@Valor total}&"|"&{@Lote de destino}'
    cols = [
        {"n": "Data", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None), "tip": "Data da compra."},
        {"n": "Origem", "t": "opt", "w": 22, "tip": "Vendedor / fazenda / leilão de origem."},
        {"n": "Categoria", "t": "req", "w": 15, "dv": ("list", "=lstCategorias")},
        {"n": "Sexo", "t": "req", "w": 9, "dv": ("list", "=lstSexo")},
        {"n": "Quantidade", "t": "req", "w": 10, "fmt": F_INT, "dv": ("whole_gt0", None), "tip": "Número de animais comprados."},
        {"n": "Peso total (kg)", "t": "opt", "w": 12, "fmt": F_KG, "dv": ("decimal_gt0", None),
         "tip": "Peso TOTAL do grupo comprado (não o peso médio). Opcional, mas necessário para o valor por arroba."},
        {"n": "Peso médio (kg)", "t": "calc", "w": 11, "fmt": F_KG, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Quantidade}}),N({{@Quantidade}})>0,ISNUMBER({{@Peso total (kg)}}),N({{@Peso total (kg)}})>0),{{@Peso total (kg)}}/{{@Quantidade}},"Dados insuficientes"))'},
        {"n": "Valor total", "t": "req", "w": 14, "fmt": F_MOEDA, "dv": ("decimal", "0"), "tip": "Valor total pago (R$)."},
        {"n": "Valor por animal", "t": "calc", "w": 13, "fmt": F_MOEDA, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Quantidade}}),N({{@Quantidade}})>0,ISNUMBER({{@Valor total}})),{{@Valor total}}/{{@Quantidade}},"Dados insuficientes"))'},
        {"n": "Valor por arroba", "t": "calc", "w": 13, "fmt": F_MOEDA, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Peso total (kg)}}),N({{@Peso total (kg)}})>0,ISNUMBER({{@Valor total}})),{{@Valor total}}/({{@Peso total (kg)}}/cfgKgArroba),"Dados insuficientes"))'},
        {"n": "Lote de destino", "t": "req", "w": 14, "dv": ("list", "=lstLotes"),
         "tip": "Lote que recebe os animais. Cadastre o lote antes (com quantidade inicial 0 se ele for formado só por esta compra)."},
        {"n": "Observações", "t": "opt", "w": 26},
        {"n": "Peso total (arrobas)", "t": "calc", "w": 11, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Peso total (kg)}}),N({{@Peso total (kg)}})>0),{{@Peso total (kg)}}/cfgKgArroba,"Dados insuficientes"))'},
        situacao_col(blank),
        *std_status(blank, problema, chave),
    ]
    title_block(ws, "COMPRAS DE ANIMAIS",
                "Cada compra lançada aqui entra automaticamente no lote de destino (aba CADASTRO DE LOTES). Não lance compras de animais em DESPESAS nem em REBANHO.", 16)
    kpi_strip(ws, 5, [
        ("Total investido em compras", '=SUMIFS(tblCompras[[Valor total]],tblCompras[[Aux conta]],1)', F_MOEDA),
        ("Animais comprados", '=SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1)', F_INT),
        ("Valor médio por animal", '=IFERROR(SUMIFS(tblCompras[[Valor total]],tblCompras[[Aux conta]],1)/SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1),"Dados insuficientes")', F_MOEDA),
        ("Peso médio comprado (kg)", '=IFERROR(SUMIFS(tblCompras[[Peso total (kg)]],tblCompras[[Aux conta]],1)/SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1,tblCompras[[Peso total (kg)]],">0"),"Dados insuficientes")', F_KG),
        ("Valor médio por arroba", '=IFERROR(SUMIFS(tblCompras[[Valor total]],tblCompras[[Aux conta]],1,tblCompras[[Peso total (kg)]],">0")/(SUMIFS(tblCompras[[Peso total (kg)]],tblCompras[[Aux conta]],1)/cfgKgArroba),"Dados insuficientes")', F_MOEDA),
        ("Lançamentos com pendência", '=COUNTIF(tblCompras[[Aux conta]],0)', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_COMPRAS)
    sc = info["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    print_setup(ws)

    # =====================================================================
    # 5. PESAGENS
    # =====================================================================
    ws = ws_[S_PES]
    T = "tblPes"
    blank = 'AND({@Data da pesagem}="",{@Identificação do lote}="",{@Quantidade de animais}="",{@Peso total (kg)}="")'
    problema = ('IF(OR({@Data da pesagem}="",{@Identificação do lote}="",{@Tipo de pesagem}="",{@Quantidade de animais}="",{@Peso total (kg)}=""),'
                '"⚠ Incompleto: informe data, lote, tipo, quantidade e peso total",'
                'IF(NOT(ISNUMBER({@Data da pesagem})),"⚠ Data inválida",'
                'IF(COUNTIF(lstTipoPesagem,{@Tipo de pesagem})=0,"⚠ Tipo de pesagem inválido",'
                'IF(COUNTIF(tblLotes[[ID do lote]],{@Identificação do lote})=0,"⚠ Lote não cadastrado",'
                'IF(NOT(ISNUMBER({@Quantidade de animais})),"⚠ Quantidade inválida",'
                'IF(OR({@Quantidade de animais}<=0,{@Quantidade de animais}<>INT({@Quantidade de animais})),"⚠ Quantidade deve ser inteira e maior que zero",'
                'IF(AND({@Tipo de pesagem}="Individual",{@Quantidade de animais}<>1),"⚠ Pesagem individual deve ter quantidade 1",'
                'IF(NOT(ISNUMBER({@Peso total (kg)})),"⚠ Peso inválido",IF({@Peso total (kg)}<=0,"⚠ Peso deve ser maior que zero",'
                'IF(OR({@Peso total (kg)}/{@Quantidade de animais}<cfgPesoMin,{@Peso total (kg)}/{@Quantidade de animais}>cfgPesoMax),'
                '"⚠ Peso médio fora da faixa aceita – confira se informou o PESO TOTAL do grupo",""))))))))))')
    chave = '{@Data da pesagem}&"|"&{@Identificação do lote}&"|"&{@Tipo de pesagem}&"|"&{@Identificação do animal}&"|"&{@Quantidade de animais}&"|"&{@Peso total (kg)}'
    ok = '{@Aux conta}=1'
    cols = [
        {"n": "Data da pesagem", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None)},
        {"n": "Identificação do lote", "t": "req", "w": 15, "dv": ("list", "=lstLotes")},
        {"n": "Categoria", "t": "opt", "w": 15, "dv": ("list", "=lstCategorias"),
         "tip": "Categoria dos animais pesados (registro histórico). Opcional."},
        {"n": "Tipo de pesagem", "t": "req", "w": 11, "dv": ("list", "=lstTipoPesagem"),
         "tip": "Coletiva = grupo inteiro pesado junto (priorizado). Individual = um animal por linha (quantidade 1)."},
        {"n": "Identificação do animal", "t": "opt", "w": 13, "tip": "Somente para pesagem individual (brinco/número). Opcional."},
        {"n": "Quantidade de animais", "t": "req", "w": 10, "fmt": F_INT, "dv": ("whole_gt0", None),
         "tip": "Quantos animais foram pesados nesta linha."},
        {"n": "Peso total (kg)", "t": "req", "w": 12, "fmt": F_KG, "dv": ("decimal_gt0", None),
         "tip": "PESO TOTAL do grupo pesado, em kg. Não informe o peso médio aqui: ele é calculado automaticamente."},
        {"n": "Peso médio (kg)", "t": "calc", "w": 11, "fmt": F_KG, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Quantidade de animais}}),N({{@Quantidade de animais}})>0,ISNUMBER({{@Peso total (kg)}})),{{@Peso total (kg)}}/{{@Quantidade de animais}},"Dados insuficientes"))'},
        {"n": "Peso médio (arrobas)", "t": "calc", "w": 11, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({blank},"",IF(ISNUMBER({{@Peso médio (kg)}}),{{@Peso médio (kg)}}/cfgKgArroba,"Dados insuficientes"))'},
        {"n": "Peso total (arrobas)", "t": "calc", "w": 11, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({blank},"",IF(ISNUMBER({{@Peso total (kg)}}),{{@Peso total (kg)}}/cfgKgArroba,"Dados insuficientes"))'},
        {"n": "Observações", "t": "opt", "w": 26},
        {"n": "Situação do lançamento", "t": "calc", "w": 46,
         "f": f'IF({blank},"",IF({{@Aux problema}}<>"",{{@Aux problema}}&" – NÃO contabilizado",'
              f'IF({{@Aux duplicidade}}=1,"⚠ Possível duplicidade – confira (contabilizado)",'
              f'IF({{@Aux mistura}}=1,"⚠ Pesagem coletiva e individual do mesmo lote na mesma data – confira","✔ OK"))))'},
        *std_status(blank, problema, chave),
        {"n": "Aux mistura", "t": "aux",
         "f": f'IF({ok},IF(COUNTIFS({{Identificação do lote}},{{@Identificação do lote}},{{Data da pesagem}},{{@Data da pesagem}},{{Aux conta}},1,{{Tipo de pesagem}},"<>"&{{@Tipo de pesagem}})>0,1,0),0)'},
        {"n": "Aux chave lote data", "t": "aux",
         "f": f'IF({ok},{{@Identificação do lote}}&"|"&{{@Data da pesagem}},"")'},
        {"n": "Aux primeira", "t": "aux",
         "f": f'IF({ok},IF(COUNTIF(INDEX({{Aux chave lote data}},1):{{@Aux chave lote data}},{{@Aux chave lote data}})=1,1,0),0)'},
        {"n": "Aux seq evolução", "t": "aux",
         "f": 'IF({@Aux primeira}=1,COUNTIF(INDEX({Aux primeira},1):{@Aux primeira},1),"")'},
    ]
    title_block(ws, "PESAGENS",
                "Lance o PESO TOTAL e a QUANTIDADE de animais pesados; o peso médio é calculado. Priorize pesagens coletivas por lote. "
                "Várias linhas do mesmo lote na mesma data (ex.: pesagens individuais) são somadas para formar o peso médio do lote naquela data.", 14)
    kpi_strip(ws, 5, [
        ("Pesagens registradas (linhas válidas)", '=COUNTIF(tblPes[[Aux conta]],1)', F_INT),
        ("Lotes com pesagem", '=SUMPRODUCT((tblLotes[[ID do lote]]<>"")*(tblLotes[[Data da última pesagem]]<>"Sem pesagem"))', F_INT),
        ("Data da pesagem mais recente", '=IF(COUNTIF(tblPes[[Aux conta]],1)=0,"Sem pesagens",_xlfn.MAXIFS(tblPes[[Data da pesagem]],tblPes[[Aux conta]],1))', F_DATA),
        ("Peso médio do rebanho (kg)", "=kpiPesoMedio", F_KG),
        ("Lançamentos com pendência", '=COUNTIF(tblPes[[Aux conta]],0)', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_PES)
    sc = info["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    print_setup(ws)

    # =====================================================================
    # 6. EVOLUÇÃO DE PESO
    # =====================================================================
    ws = ws_[S_EVOL]
    T = "tblEvol"
    EH = 48  # cabeçalho da tabela de evolução
    lt = '{@Lote}=""'
    m = 'MATCH({@Nº},tblPes[[Aux seq evolução]],0)'
    cols = [
        {"n": "Nº", "t": "aux", "w": 6, "f": f'ROW()-ROW({T}[[#Headers],[Nº]])'},
        {"n": "Lote", "t": "calc", "w": 14, "f": f'IFERROR(INDEX(tblPes[[Identificação do lote]],{m})&"","")'},
        {"n": "Data da pesagem", "t": "calc", "w": 12, "fmt": F_DATA, "al": "center",
         "f": f'IF({lt},"",INDEX(tblPes[[Data da pesagem]],{m}))'},
        {"n": "Categoria", "t": "calc", "w": 14,
         "f": f'IF({lt},"",IF(INDEX(tblPes[[Categoria]],{m})&""="",IFERROR(INDEX(tblLotes[[Categoria]],MATCH({{@Lote}},tblLotes[[ID do lote]],0))&"",""),INDEX(tblPes[[Categoria]],{m})&""))'},
        {"n": "Quantidade de animais", "t": "calc", "w": 10, "fmt": F_INT, "al": "center",
         "f": f'IF({lt},"",SUMIFS(tblPes[[Quantidade de animais]],tblPes[[Identificação do lote]],{{@Lote}},tblPes[[Data da pesagem]],{{@Data da pesagem}},tblPes[[Aux conta]],1))'},
        {"n": "Peso total (kg)", "t": "calc", "w": 12, "fmt": F_KG, "al": "center",
         "f": f'IF({lt},"",SUMIFS(tblPes[[Peso total (kg)]],tblPes[[Identificação do lote]],{{@Lote}},tblPes[[Data da pesagem]],{{@Data da pesagem}},tblPes[[Aux conta]],1))'},
        {"n": "Peso médio atual (kg)", "t": "calc", "w": 11, "fmt": F_KG, "al": "center",
         "f": f'IF({lt},"",{{@Peso total (kg)}}/{{@Quantidade de animais}})'},
        {"n": "Data da pesagem anterior", "t": "calc", "w": 12, "fmt": F_DATA, "al": "center",
         "f": f'IF({lt},"",IF(COUNTIFS({{Lote}},{{@Lote}},{{Data da pesagem}},"<"&{{@Data da pesagem}})=0,"Primeira pesagem",_xlfn.MAXIFS({{Data da pesagem}},{{Lote}},{{@Lote}},{{Data da pesagem}},"<"&{{@Data da pesagem}})))'},
        {"n": "Peso médio anterior (kg)", "t": "calc", "w": 11, "fmt": F_KG, "al": "center",
         "f": f'IF({lt},"",IF(ISNUMBER({{@Data da pesagem anterior}}),INDEX({{Peso médio atual (kg)}},MATCH({{@Lote}}&"|"&{{@Data da pesagem anterior}},{{Aux chave}},0)),"Dados insuficientes"))'},
        {"n": "Diferença de peso (kg por animal)", "t": "calc", "w": 12, "fmt": F_KG, "al": "center",
         "f": f'IF({lt},"",IF(ISNUMBER({{@Peso médio anterior (kg)}}),{{@Peso médio atual (kg)}}-{{@Peso médio anterior (kg)}},"Dados insuficientes"))'},
        {"n": "Crescimento percentual", "t": "calc", "w": 11, "fmt": F_PCT, "al": "center",
         "f": f'IF({lt},"",IF(AND(ISNUMBER({{@Peso médio anterior (kg)}}),N({{@Peso médio anterior (kg)}})>0),{{@Diferença de peso (kg por animal)}}/{{@Peso médio anterior (kg)}},"Dados insuficientes"))'},
        {"n": "Dias entre pesagens", "t": "calc", "w": 10, "fmt": F_INT, "al": "center",
         "f": f'IF({lt},"",IF(ISNUMBER({{@Data da pesagem anterior}}),{{@Data da pesagem}}-{{@Data da pesagem anterior}},"Dados insuficientes"))'},
        {"n": "GMD (kg por animal por dia)", "t": "calc", "w": 12, "fmt": F_GMD, "al": "center",
         "f": f'IF({lt},"",IF(AND(ISNUMBER({{@Dias entre pesagens}}),N({{@Dias entre pesagens}})>0),{{@Diferença de peso (kg por animal)}}/{{@Dias entre pesagens}},"Dados insuficientes"))',
         "tip": "GMD = diferença de peso médio (kg) ÷ dias entre as pesagens do MESMO lote."},
        {"n": "Peso médio atual (arrobas)", "t": "calc", "w": 11, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({lt},"",{{@Peso médio atual (kg)}}/cfgKgArroba)'},
        {"n": "Evolução em arrobas (por animal)", "t": "calc", "w": 12, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({lt},"",IF(ISNUMBER({{@Diferença de peso (kg por animal)}}),{{@Diferença de peso (kg por animal)}}/cfgKgArroba,"Dados insuficientes"))'},
        {"n": "Ganho estimado do lote (kg)", "t": "calc", "w": 12, "fmt": F_KG, "al": "center",
         "f": f'IF({lt},"",IF(ISNUMBER({{@Diferença de peso (kg por animal)}}),{{@Diferença de peso (kg por animal)}}*{{@Quantidade de animais}},"Dados insuficientes"))',
         "tip": "Diferença de peso médio × quantidade de animais pesados nesta data."},
        {"n": "Observação", "t": "calc", "w": 48,
         "f": f'IF({lt},"",IF(NOT(ISNUMBER({{@Data da pesagem anterior}})),"Primeira pesagem registrada do lote – sem comparação",'
              f'IF({{@Quantidade de animais}}<>INDEX({{Quantidade de animais}},MATCH({{@Lote}}&"|"&{{@Data da pesagem anterior}},{{Aux chave}},0)),'
              f'"⚠ Quantidade diferente da pesagem anterior – houve entradas/saídas; compare com cautela","✔ Mesmo grupo de animais")))'},
        {"n": "Aux chave", "t": "aux", "f": f'IF({lt},"",{{@Lote}}&"|"&{{@Data da pesagem}})'},
        {"n": "Aux ordem", "t": "aux",
         "f": f'IF({lt},"",COUNTIFS({{Lote}},{{@Lote}},{{Data da pesagem}},"<="&{{@Data da pesagem}}))'},
        {"n": "Aux chave ordem", "t": "aux", "f": f'IF({lt},"",{{@Lote}}&"|"&{{@Aux ordem}})'},
    ]
    title_block(ws, "EVOLUÇÃO DE PESO E DESEMPENHO",
                "Calculado automaticamente a partir de PESAGENS: cada linha é um lote em uma data. A comparação é sempre feita com a pesagem anterior do MESMO lote. "
                "Quando não há pesagem anterior, aparece 'Dados insuficientes'. Escolha um lote na célula amarela para ver o histórico.", 17)
    section(ws, "A4:Q4", "HISTÓRICO DO LOTE SELECIONADO")
    ws["A6"] = "Lote:"
    ws["A6"].font = font(11, True, VERDE_ESC)
    ws["A6"].alignment = Alignment(horizontal="right")
    sel = ws["B6"]
    sel.fill = fill("FFF9DB")
    sel.border = Border(left=Side(style="medium", color=DOURADO), right=Side(style="medium", color=DOURADO),
                        top=Side(style="medium", color=DOURADO), bottom=Side(style="medium", color=DOURADO))
    sel.font = font(12, True, VERDE_ESC)
    sel.alignment = Alignment(horizontal="center")
    add_dv(ws, "B6", "list", "=lstLotes", title="Selecione o lote", prompt="Escolha o lote para ver a evolução de peso.")
    name("selLoteEvol", f"{q(S_EVOL)}!$B$6")
    ws["B7"] = "◄ escolha o lote aqui"
    ws["B7"].font = font(8, False, CINZA_ESC, True)
    lk = 'MATCH(selLoteEvol,tblLotes[[ID do lote]],0)'
    kpi_strip(ws, 5, [
        ("Categoria", f'=IF(selLoteEvol="","",IFERROR(INDEX(tblLotes[[Categoria]],{lk})&"","Lote não encontrado"))', "@"),
        ("Etapa atual", f'=IF(selLoteEvol="","",IFERROR(INDEX(tblLotes[[Etapa atual]],{lk})&"",""))', "@"),
        ("Quantidade atual", f'=IF(selLoteEvol="","",IFERROR(INDEX(tblLotes[[Quantidade atual]],{lk}),""))', F_INT),
        ("Nº de pesagens", f'=IF(selLoteEvol="","",COUNTIF(tblEvol[[Lote]],selLoteEvol))', F_INT),
        ("Peso médio atual (kg)", f'=IF(selLoteEvol="","",IFERROR(INDEX(tblLotes[[Peso médio atual (kg)]],{lk}),""))', F_KG),
        ("GMD acumulado (kg por dia)", f'=IF(selLoteEvol="","",IFERROR(INDEX(tblLotes[[GMD acumulado (kg por dia)]],{lk}),""))', F_GMD),
        ("Arrobas produzidas (estimado)", f'=IF(selLoteEvol="","",IFERROR(INDEX(tblLotes[[Arrobas produzidas (estimado)]],{lk}),""))', F_ARROBA),
    ], start_col=3)
    hist_hdr = ["Nº", "Data", "Qtd de animais", "Peso médio (kg)", "Peso médio (@)", "Diferença (kg)",
                "Crescimento", "Dias", "GMD (kg/dia)", "Evolução (@)", "Observação"]
    hist_src = [None, "Data da pesagem", "Quantidade de animais", "Peso médio atual (kg)", "Peso médio atual (arrobas)",
                "Diferença de peso (kg por animal)", "Crescimento percentual", "Dias entre pesagens",
                "GMD (kg por animal por dia)", "Evolução em arrobas (por animal)", "Observação"]
    hist_fmt = [F_INT, F_DATA, F_INT, F_KG, F_ARROBA, F_KG, F_PCT, F_INT, F_GMD, F_ARROBA, "@"]
    HR = 9
    ws["A8"] = "Mostra as 30 pesagens mais recentes do lote, em ordem cronológica."
    ws["A8"].font = font(8, False, CINZA_ESC, True)
    for j, h in enumerate(hist_hdr):
        c = ws.cell(HR, 1 + j, h)
        c.fill = fill(VERDE)
        c.font = font(9, True, BRANCO)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDA
    ws.row_dimensions[HR].height = 30
    off = 'MAX(0,COUNTIF(tblEvol[[Lote]],selLoteEvol)-30)'
    for i in range(30):
        r = HR + 1 + i
        ws.cell(r, 1, f'=IF(selLoteEvol="","",IF({off}+{i+1}>COUNTIF(tblEvol[[Lote]],selLoteEvol),"",{off}+{i+1}))')
        for j in range(1, len(hist_hdr)):
            src = hist_src[j]
            ws.cell(r, 1 + j, f'=IF($A{r}="","",IFERROR(INDEX(tblEvol[[{src}]],MATCH(selLoteEvol&"|"&$A{r},tblEvol[[Aux chave ordem]],0)),""))')
        for j in range(len(hist_hdr)):
            c = ws.cell(r, 1 + j)
            c.number_format = hist_fmt[j]
            c.font = font(9)
            c.border = BORDA
            c.alignment = Alignment(horizontal="center" if j < 10 else "left")
            if i % 2:
                c.fill = fill(VERDE_SUAVE)
    status_cf(ws, f"K{HR+1}:K{HR+30}", f"K{HR+1}")
    # Gráfico do lote selecionado
    ch = BarChart()
    ch.type = "col"
    ch.title = "Peso médio por pesagem – lote selecionado (kg)"
    ch.y_axis.title = "kg por animal"
    data = Reference(ws, min_col=4, min_row=HR, max_row=HR + 30)
    cats = Reference(ws, min_col=2, min_row=HR + 1, max_row=HR + 30)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    style_chart(ch, [VERDE])
    ch.legend = None
    ch.width, ch.height = 15.5, 9.5
    ch.x_axis.number_format = "dd/mm/yy"
    ws.add_chart(ch, f"L{HR}")

    section(ws, f"A{EH-2}:Q{EH-2}", "TODAS AS PESAGENS POR LOTE E DATA (cálculo automático – não digitar)")
    info, f0, l0 = make_table(ws, T, EH, 1, cols, N_PES, freeze=False)
    ws.freeze_panes = None
    oc = info["Observação"]
    status_cf(ws, f"{oc}{f0}:{oc}{l0}", f"{oc}{f0}")
    ws.column_dimensions["A"].hidden = False   # Nº visível (também usado no histórico)
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["K"].width = 40
    for c_ in range(2, 18):
        if ws.column_dimensions[L(c_)].width < 12:
            ws.column_dimensions[L(c_)].width = 12
    print_setup(ws)

    # =====================================================================
    # 7-9. CRIA / RECRIA / ENGORDA
    # =====================================================================
    def etapa_sheet(sname, etapa, desc, extra=None):
        ws = ws_[sname]
        title_block(ws, f"{sname} – LOTES ATIVOS NA ETAPA", desc, 19, legenda=False)
        e = f'"{etapa}"'
        kpi_strip(ws, 5, [
            ("Lotes ativos na etapa", f'=COUNTIFS(tblLotes[[Etapa atual]],{e},tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>")', F_INT),
            ("Animais na etapa", f'=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],{e})', F_INT),
            ("Peso médio (kg)", f'=IFERROR(SUMIFS(tblLotes[[Peso total estimado (kg)]],tblLotes[[Etapa atual]],{e})/SUMIFS(tblLotes[[Aux qtd com peso]],tblLotes[[Etapa atual]],{e}),"Dados insuficientes")', F_KG),
            ("Arrobas estimadas", f'=IF(SUMIFS(tblLotes[[Aux qtd com peso]],tblLotes[[Etapa atual]],{e})=0,"Dados insuficientes",SUMIFS(tblLotes[[Peso total estimado (kg)]],tblLotes[[Etapa atual]],{e})/cfgKgArroba)', F_ARROBA),
            ("GMD médio ponderado (kg por dia)", f'=IFERROR(SUMIFS(tblLotes[[Aux gmd x qtd]],tblLotes[[Etapa atual]],{e})/SUMIFS(tblLotes[[Aux qtd com gmd]],tblLotes[[Etapa atual]],{e}),"Dados insuficientes")', F_GMD),
            ("Despesas lançadas na etapa", f'=SUMIFS(tblDesp[[Valor]],tblDesp[[Etapa considerada]],{e},tblDesp[[Aux conta]],1)', F_MOEDA),
            ("Despesa por animal atual", f'=IFERROR(SUMIFS(tblDesp[[Valor]],tblDesp[[Etapa considerada]],{e},tblDesp[[Aux conta]],1)/SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],{e}),"Dados insuficientes")', F_MOEDA),
        ], start_col=2)
        top = 8
        if extra:
            kpi_strip(ws, 8, extra, start_col=2)
            top = 11
        hdr = top + 1
        ws.row_dimensions[hdr].height = 42
        vcols = [("Lote", ["ID do lote"], "@", 13), ("Categoria", ["Categoria"], "@", 15), ("Sexo", ["Sexo"], "@", 8),
                 ("Qtd atual", ["Quantidade atual"], F_INT, 9),
                 ("Entradas", ["Compras", "Nascimentos e entradas"], F_INT, 9),
                 ("Saídas", ["Vendas", "Mortes", "Outras saídas e transferências"], F_INT, 9),
                 ("Última pesagem", ["Data da última pesagem"], F_DATA, 12),
                 ("Peso médio (kg)", ["Peso médio atual (kg)"], F_KG, 11),
                 ("GMD (kg/dia)", ["GMD último período (kg por dia)"], F_GMD, 11),
                 ("Arrobas estimadas", ["Arrobas estimadas"], F_ARROBA, 11),
                 ("Despesas do lote", ["Despesas diretas"], F_MOEDA, 13),
                 ("Custo por animal", ["Custo direto por animal"], F_MOEDA, 12),
                 ("Situação", ["Verificação do cadastro"], "@", 44)]
        ws.column_dimensions["A"].width = 4
        ws.column_dimensions["A"].hidden = True
        for j, (h, src, fmt, w) in enumerate(vcols):
            c = ws.cell(hdr, 2 + j, h)
            c.fill = fill(VERDE)
            c.font = font(9, True, BRANCO)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = BORDA
            ws.column_dimensions[L(2 + j)].width = w
        for i in range(N_VIEW):
            r = hdr + 1 + i
            ws.cell(r, 1, f'=IFERROR(MATCH({e}&"|"&{i+1},tblLotes[[Aux chave etapa]],0),"")')
            for j, (h, src, fmt, w) in enumerate(vcols):
                expr = "+".join(f"INDEX(tblLotes[[{x}]],$A{r})" for x in src)
                c = ws.cell(r, 2 + j, f'=IF($A{r}="","",{expr})')
                c.number_format = fmt
                c.font = font(9)
                c.border = Border(bottom=Side(style="hair", color=CINZA_MED))
                c.alignment = Alignment(horizontal="left" if j in (0, 1, len(vcols) - 1) else "center")
                if i % 2:
                    c.fill = fill(VERDE_SUAVE)
        lastc = L(1 + len(vcols))
        status_cf(ws, f"{lastc}{hdr+1}:{lastc}{hdr+N_VIEW}", f"{lastc}{hdr+1}")
        ws.cell(hdr + N_VIEW + 1, 2, f'=IF(COUNTIFS(tblLotes[[Etapa atual]],{e},tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>")>{N_VIEW},"⚠ Há mais de {N_VIEW} lotes nesta etapa: veja todos em CADASTRO DE LOTES (filtro Etapa atual).","")').font = font(9, True, LARANJA)
        ws.freeze_panes = ws.cell(hdr + 1, 3)
        ws.auto_filter.ref = f"B{hdr}:{lastc}{hdr+N_VIEW}"
        print_setup(ws)

    cria_extra = [
        ("Matrizes na cria", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],"Cria",tblLotes[[Aux grupo categoria]],"Matriz")', F_INT),
        ("Bezerros(as) na cria", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],"Cria",tblLotes[[Aux grupo categoria]],"Bezerro(a)")', F_INT),
        ("Nascimentos registrados (total)", '=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Nascimento",tblMov[[Aux conta]],1)', F_INT),
        ("Nascimentos – últimos 12 meses", '=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Nascimento",tblMov[[Aux conta]],1,tblMov[[Data]],">"&EDATE(cfgHoje,-12),tblMov[[Data]],"<="&cfgHoje)', F_INT),
        ("Nascimentos no ano atual", '=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Nascimento",tblMov[[Aux conta]],1,tblMov[[Data]],">="&DATE(YEAR(cfgHoje),1,1),tblMov[[Data]],"<="&cfgHoje)', F_INT),
        ("Mortes em lotes hoje na cria", '=SUMIFS(tblLotes[[Mortes]],tblLotes[[Etapa atual]],"Cria")', F_INT),
        ("Bezerros(as) por matriz (atual)", '=IFERROR(SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],"Cria",tblLotes[[Aux grupo categoria]],"Bezerro(a)")/SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],"Cria",tblLotes[[Aux grupo categoria]],"Matriz"),"Dados insuficientes")', "0.00"),
    ]
    etapa_sheet(S_CRIA, "Cria",
                "Lotes de matrizes e bezerros. Nascimentos são lançados em REBANHO (tipo 'Nascimento', no lote dos bezerros). "
                "Matriz / bezerro(a) seguem o 'Grupo da categoria' definido em CONFIGURAÇÕES. Indicadores de reprodução/genética não fazem parte desta versão.",
                cria_extra)
    etapa_sheet(S_RECRIA, "Recria",
                "Lotes em recria (etapa atual = Recria). Para levar um lote de/para outra etapa, lance 'Mudança de etapa' em REBANHO: o histórico é mantido.")
    etapa_sheet(S_ENG, "Engorda",
                "Lotes em engorda (etapa atual = Engorda). Desempenho calculado a partir das pesagens do lote; custos a partir das despesas lançadas com o lote ou a etapa.")

    # =====================================================================
    # 10. MEDICAMENTOS E TRATAMENTOS
    # =====================================================================
    ws = ws_[S_MED]
    T = "tblMed"
    blank = 'AND({@Nome do produto}="",{@Lote ou grupo tratado}="",{@Data da aplicação}="",{@Duração informada (dias)}="")'
    problema = ('IF(OR({@Lote ou grupo tratado}="",{@Data da aplicação}="",{@Duração informada (dias)}=""),'
                '"⚠ Incompleto: informe lote ou grupo, data e duração",'
                'IF(NOT(ISNUMBER({@Data da aplicação})),"⚠ Data inválida",'
                'IF(COUNTIF(tblLotes[[ID do lote]],{@Lote ou grupo tratado})+COUNTIF(cfgCatLista,{@Lote ou grupo tratado})=0,"⚠ Lote ou grupo não cadastrado",'
                'IF(NOT(ISNUMBER({@Duração informada (dias)})),"⚠ Duração inválida",'
                'IF(OR({@Duração informada (dias)}<=0,{@Duração informada (dias)}<>INT({@Duração informada (dias)})),"⚠ Duração deve ser inteira e maior que zero",'
                'IF(AND({@Quantidade de produto utilizada}<>"",NOT(ISNUMBER({@Quantidade de produto utilizada}))),"⚠ Quantidade de produto inválida",""))))))')
    chave = '{@Nome do produto}&"|"&{@Lote ou grupo tratado}&"|"&{@Data da aplicação}&"|"&{@Duração informada (dias)}'
    okm = '{@Aux conta}<>1'
    cols = [
        {"n": "Nome do produto", "t": "req", "w": 24, "dv": ("list", "=lstProdutos"), "dvstyle": "warning",
         "tip": "Escolha um produto do ESTOQUE (para dar baixa automática), digite outro nome ou escreva Não informado."},
        {"n": "Princípio ativo", "t": "opt", "w": 18, "tip": "Opcional. Deixe Não informado se não souber."},
        {"n": "Lote ou grupo tratado", "t": "req", "w": 16, "dv": ("list", "=lstLotes"), "dvstyle": "warning",
         "tip": "Escolha o lote ou digite uma categoria de CONFIGURAÇÕES (ex.: Novilhas) quando o tratamento foi informado por grupo."},
        {"n": "Data da aplicação", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None),
         "tip": "Pode ser alterada a qualquer momento (ex.: data aproximada). Os contadores se recalculam sozinhos."},
        {"n": "Duração informada (dias)", "t": "req", "w": 11, "fmt": F_INT, "dv": ("whole_gt0", None),
         "tip": "Duração do período informada (bula / orientação do veterinário). O sistema apenas acompanha a contagem."},
        {"n": "Data prevista de término", "t": "calc", "w": 12, "fmt": F_DATA, "al": "center",
         "f": f'IF({blank},"",IF({okm},"",{{@Data da aplicação}}+{{@Duração informada (dias)}}))',
         "tip": "Data da aplicação + duração informada (em dias)."},
        {"n": "Dias decorridos", "t": "calc", "w": 10, "fmt": F_INT, "al": "center",
         "f": f'IF({blank},"",IF({okm},"",MAX(0,MIN(cfgHoje-{{@Data da aplicação}},{{@Duração informada (dias)}}))))'},
        {"n": "Dias restantes", "t": "calc", "w": 10, "fmt": F_INT, "al": "center",
         "f": f'IF({blank},"",IF({okm},"",MAX(0,{{@Data prevista de término}}-MAX(cfgHoje,{{@Data da aplicação}}))))'},
        {"n": "Percentual do período transcorrido", "t": "calc", "w": 13, "fmt": F_PCT, "al": "center",
         "f": f'IF({blank},"",IF({okm},"",{{@Dias decorridos}}/{{@Duração informada (dias)}}))'},
        {"n": "Situação do tratamento", "t": "calc", "w": 18, "al": "center",
         "f": f'IF({blank},"",IF({okm},"",IF(cfgHoje<{{@Data da aplicação}},"Agendado",IF(cfgHoje>={{@Data prevista de término}},"Período concluído",'
              f'IF({{@Dias restantes}}<=cfgDiasAvisoTrat,"Próximo do término","Em andamento")))))'},
        {"n": "Responsável", "t": "opt", "w": 16},
        {"n": "Animais tratados", "t": "opt", "w": 10, "fmt": F_INT, "dv": ("whole_gt0", None), "tip": "Opcional: nº de animais tratados."},
        {"n": "Quantidade de produto utilizada", "t": "opt", "w": 12, "fmt": "#,##0.00", "dv": ("decimal_gt0", None),
         "tip": "Opcional. Se informada e o produto existir no ESTOQUE, a quantidade é baixada automaticamente (não lance a mesma saída de novo no estoque)."},
        {"n": "Observações", "t": "opt", "w": 26},
        {"n": "Situação do lançamento", "t": "calc", "w": 46,
         "f": f'IF({blank},"",IF({{@Aux problema}}<>"",{{@Aux problema}}&" – NÃO contabilizado",'
              f'IF({{@Aux duplicidade}}=1,"⚠ Possível duplicidade – confira",'
              f'IF(AND(N({{@Quantidade de produto utilizada}})>0,COUNTIF(tblEst[[Produto]],{{@Nome do produto}})=0),"⚠ Produto não está no ESTOQUE – baixa não realizada","✔ OK"))))'},
        *std_status(blank, problema, chave),
    ]
    title_block(ws, "MEDICAMENTOS E TRATAMENTOS",
                "Contador automático de cada aplicação (atualiza diariamente pela data do computador). IMPORTANTE: o contador apenas acompanha o período informado – "
                "não recomenda novas aplicações, não avalia eficácia do produto e não substitui a orientação do médico-veterinário.", 15)
    kpi_strip(ws, 5, [
        ("Tratamentos registrados", '=COUNTIF(tblMed[[Aux conta]],1)', F_INT),
        ("Em andamento", '=COUNTIF(tblMed[[Situação do tratamento]],"Em andamento")+COUNTIF(tblMed[[Situação do tratamento]],"Próximo do término")', F_INT),
        ("Próximos do término", '=COUNTIF(tblMed[[Situação do tratamento]],"Próximo do término")', F_INT),
        ("Agendados", '=COUNTIF(tblMed[[Situação do tratamento]],"Agendado")', F_INT),
        ("Período concluído", '=COUNTIF(tblMed[[Situação do tratamento]],"Período concluído")', F_INT),
        ("Dias de aviso (CONFIGURAÇÕES)", '=cfgDiasAvisoTrat', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_MED)
    st = info["Situação do tratamento"]
    rng = f"{st}{f0}:{st}{l0}"
    for txt, bg, fg in [("Próximo do término", "FFE699", "7F6000"), ("Em andamento", VERDE_CLARO, VERDE_ESC),
                        ("Agendado", AZUL_CLARO, "1F4E79"), ("Período concluído", "E7E6E6", CINZA_ESC)]:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{st}{f0}="{txt}"'], fill=fill(bg),
                                                       font=Font(name=FONTE, color=fg, bold=True)))
    pc = info["Percentual do período transcorrido"]
    ws.conditional_formatting.add(f"{pc}{f0}:{pc}{l0}",
                                  DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="74C69D"))
    sc = info["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    print_setup(ws)

    # =====================================================================
    # 11. DESPESAS
    # =====================================================================
    ws = ws_[S_DESP]
    T = "tblDesp"
    blank = 'AND({@Data}="",{@Descrição}="",{@Categoria}="",{@Valor}="")'
    problema = ('IF(OR({@Data}="",{@Descrição}="",{@Categoria}="",{@Valor}=""),"⚠ Incompleto: informe data, descrição, categoria e valor",'
                'IF(NOT(ISNUMBER({@Data})),"⚠ Data inválida",'
                'IF(NOT(ISNUMBER({@Valor})),"⚠ Valor inválido",IF({@Valor}<=0,"⚠ Valor deve ser maior que zero",'
                'IF(AND({@Lote relacionado}<>"",COUNTIF(tblLotes[[ID do lote]],{@Lote relacionado})=0),"⚠ Lote não cadastrado",'
                'IF(AND({@Etapa produtiva}<>"",COUNTIF(lstEtapaDesp,{@Etapa produtiva})=0),"⚠ Etapa inválida",""))))))')
    chave = '{@Data}&"|"&{@Categoria}&"|"&{@Valor}&"|"&LEFT({@Descrição},60)&"|"&{@Lote relacionado}'
    cols = [
        {"n": "Data", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None)},
        {"n": "Descrição", "t": "req", "w": 30},
        {"n": "Categoria", "t": "req", "w": 15, "dv": ("list", "=lstCatDespesa")},
        {"n": "Valor", "t": "req", "w": 14, "fmt": F_MOEDA, "dv": ("decimal_gt0", None), "tip": "Valor em R$ (maior que zero)."},
        {"n": "Forma de pagamento", "t": "opt", "w": 16, "dv": ("list", "=lstPagamento")},
        {"n": "Lote relacionado", "t": "opt", "w": 13, "dv": ("list", "=lstLotes"),
         "tip": "Opcional. Informe quando a despesa for de um lote específico (entra no custo do lote)."},
        {"n": "Etapa produtiva", "t": "opt", "w": 12, "dv": ("list", "=lstEtapaDesp"),
         "tip": "Cria, Recria, Engorda ou Geral. Em branco = Geral."},
        {"n": "Observações", "t": "opt", "w": 24},
        {"n": "Mês de referência", "t": "calc", "w": 11, "fmt": F_MES, "al": "center",
         "f": f'IF({blank},"",IF(ISNUMBER({{@Data}}),DATE(YEAR({{@Data}}),MONTH({{@Data}}),1),""))'},
        {"n": "Etapa considerada", "t": "calc", "w": 11, "al": "center",
         "f": f'IF({blank},"",IF({{@Etapa produtiva}}="","Geral",{{@Etapa produtiva}}))'},
        situacao_col(blank),
        *std_status(blank, problema, chave),
    ]
    title_block(ws, "DESPESAS",
                "Lance todas as despesas da atividade. NÃO lance aqui a compra de animais (use COMPRAS DE ANIMAIS) – assim nenhum valor é contado duas vezes.", 13)
    kpi_strip(ws, 5, [
        ("Despesas totais", '=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1)', F_MOEDA),
        ("Despesas no mês atual", '=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,tblDesp[[Data]],">="&DATE(YEAR(cfgHoje),MONTH(cfgHoje),1),tblDesp[[Data]],"<="&EOMONTH(cfgHoje,0))', F_MOEDA),
        ("Despesas no ano atual", '=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,tblDesp[[Data]],">="&DATE(YEAR(cfgHoje),1,1),tblDesp[[Data]],"<="&DATE(YEAR(cfgHoje),12,31))', F_MOEDA),
        ("Despesas ligadas a lotes", '=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,tblDesp[[Lote relacionado]],"<>")', F_MOEDA),
        ("Lançamentos válidos", '=COUNTIF(tblDesp[[Aux conta]],1)', F_INT),
        ("Lançamentos com pendência", '=COUNTIF(tblDesp[[Aux conta]],0)', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_DESP)
    sc = info["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    print_setup(ws)

    # =====================================================================
    # 12. RECEITAS
    # =====================================================================
    ws = ws_[S_REC]
    T = "tblRec"
    blank = 'AND({@Data}="",{@Descrição}="",{@Valor total}="",{@Quantidade vendida}="")'
    venda = '{@Tipo de receita}="Venda de animais"'
    problema = ('IF(OR({@Data}="",{@Tipo de receita}="",{@Descrição}="",{@Valor total}=""),"⚠ Incompleto: informe data, tipo, descrição e valor",'
                'IF(NOT(ISNUMBER({@Data})),"⚠ Data inválida",'
                'IF(COUNTIF(lstTipoReceita,{@Tipo de receita})=0,"⚠ Tipo de receita inválido",'
                'IF(NOT(ISNUMBER({@Valor total})),"⚠ Valor inválido",IF({@Valor total}<0,"⚠ Valor negativo",'
                f'IF({venda},IF({{@Lote relacionado}}="","⚠ Venda de animais: informe o lote",'
                'IF(COUNTIF(tblLotes[[ID do lote]],{@Lote relacionado})=0,"⚠ Lote não cadastrado",'
                'IF(NOT(ISNUMBER({@Quantidade vendida})),"⚠ Venda de animais: informe a quantidade",'
                'IF(OR({@Quantidade vendida}<=0,{@Quantidade vendida}<>INT({@Quantidade vendida})),"⚠ Quantidade deve ser inteira e maior que zero",'
                'IF(AND({@Peso total (kg)}<>"",NOT(ISNUMBER({@Peso total (kg)}))),"⚠ Peso inválido",""))))),'
                'IF(AND({@Lote relacionado}<>"",COUNTIF(tblLotes[[ID do lote]],{@Lote relacionado})=0),"⚠ Lote não cadastrado","")))))))')
    chave = '{@Data}&"|"&{@Tipo de receita}&"|"&{@Valor total}&"|"&{@Quantidade vendida}&"|"&{@Lote relacionado}'
    cols = [
        {"n": "Data", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None)},
        {"n": "Tipo de receita", "t": "req", "w": 16, "dv": ("list", "=lstTipoReceita"),
         "tip": "'Venda de animais' retira os animais do lote automaticamente. 'Outras receitas' não altera o rebanho."},
        {"n": "Descrição", "t": "req", "w": 28},
        {"n": "Quantidade vendida", "t": "opt", "w": 10, "fmt": F_INT, "dv": ("whole_gt0", None),
         "tip": "Obrigatória para 'Venda de animais'."},
        {"n": "Peso total (kg)", "t": "opt", "w": 12, "fmt": F_KG, "dv": ("decimal_gt0", None),
         "tip": "Peso TOTAL dos animais vendidos (kg). Necessário para o valor por arroba."},
        {"n": "Valor total", "t": "req", "w": 14, "fmt": F_MOEDA, "dv": ("decimal", "0")},
        {"n": "Valor por animal", "t": "calc", "w": 13, "fmt": F_MOEDA, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Quantidade vendida}}),N({{@Quantidade vendida}})>0,ISNUMBER({{@Valor total}})),{{@Valor total}}/{{@Quantidade vendida}},"Dados insuficientes"))'},
        {"n": "Valor por arroba", "t": "calc", "w": 13, "fmt": F_MOEDA, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Peso total (kg)}}),N({{@Peso total (kg)}})>0,ISNUMBER({{@Valor total}})),{{@Valor total}}/({{@Peso total (kg)}}/cfgKgArroba),"Dados insuficientes"))'},
        {"n": "Lote relacionado", "t": "opt", "w": 13, "dv": ("list", "=lstLotes"), "tip": "Obrigatório para 'Venda de animais'."},
        {"n": "Observações", "t": "opt", "w": 24},
        {"n": "Peso total (arrobas)", "t": "calc", "w": 11, "fmt": F_ARROBA, "al": "center",
         "f": f'IF({blank},"",IF(AND(ISNUMBER({{@Peso total (kg)}}),N({{@Peso total (kg)}})>0),{{@Peso total (kg)}}/cfgKgArroba,"Dados insuficientes"))'},
        situacao_col(blank),
        *std_status(blank, problema, chave),
    ]
    title_block(ws, "RECEITAS",
                "Vendas de animais (retiram os animais do lote automaticamente) e outras receitas. Resultado financeiro = receitas − despesas − compras de animais.", 14)
    kpi_strip(ws, 5, [
        ("Receitas totais", '=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1)', F_MOEDA),
        ("Venda de animais", '=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1,tblRec[[Tipo de receita]],"Venda de animais")', F_MOEDA),
        ("Outras receitas", '=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1,tblRec[[Tipo de receita]],"Outras receitas")', F_MOEDA),
        ("Animais vendidos", '=SUMIFS(tblRec[[Quantidade vendida]],tblRec[[Aux conta]],1,tblRec[[Tipo de receita]],"Venda de animais")', F_INT),
        ("Resultado financeiro", '=kpiResultado', F_MOEDA),
        ("Lançamentos com pendência", '=COUNTIF(tblRec[[Aux conta]],0)', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_REC)
    sc = info["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    print_setup(ws)

    # =====================================================================
    # 13. ESTOQUE (produtos + movimentações)
    # =====================================================================
    ws = ws_[S_EST]
    T = "tblEst"
    pb = '{@Produto}=""'
    cols = [
        {"n": "Produto", "t": "req", "w": 24, "tip": "Nome único do insumo. Use exatamente o mesmo nome nas movimentações e nos tratamentos."},
        {"n": "Categoria", "t": "req", "w": 14, "dv": ("list", "=lstCatEstoque")},
        {"n": "Quantidade inicial", "t": "req", "w": 10, "fmt": "#,##0.00", "dv": ("decimal", "0"), "tip": "Saldo existente ao cadastrar o produto."},
        {"n": "Entradas", "t": "calc", "w": 10, "fmt": "#,##0.00",
         "f": f'IF({pb},"",SUMIFS(tblMovEst[[Quantidade]],tblMovEst[[Produto]],{{@Produto}},tblMovEst[[Tipo]],"Entrada",tblMovEst[[Aux conta]],1))'},
        {"n": "Saídas", "t": "calc", "w": 10, "fmt": "#,##0.00",
         "f": f'IF({pb},"",SUMIFS(tblMovEst[[Quantidade]],tblMovEst[[Produto]],{{@Produto}},tblMovEst[[Tipo]],"Saída",tblMovEst[[Aux conta]],1)'
              f'+SUMIFS(tblMed[[Quantidade de produto utilizada]],tblMed[[Nome do produto]],{{@Produto}},tblMed[[Aux conta]],1))',
         "tip": "Saídas lançadas ao lado + quantidades usadas em MEDICAMENTOS E TRATAMENTOS."},
        {"n": "Estoque atual", "t": "calc", "w": 10, "fmt": "#,##0.00",
         "f": f'IF({pb},"",N({{@Quantidade inicial}})+{{@Entradas}}-{{@Saídas}})'},
        {"n": "Unidade", "t": "req", "w": 9, "dv": ("list", "=lstUnidades")},
        {"n": "Data de validade", "t": "opt", "w": 12, "fmt": F_DATA, "dv": ("date", None)},
        {"n": "Estoque mínimo", "t": "opt", "w": 10, "fmt": "#,##0.00", "dv": ("decimal", "0")},
        {"n": "Situação", "t": "calc", "w": 40,
         "f": f'IF({pb},"",IF({{@Aux alertas}}="","✔ OK",LEFT({{@Aux alertas}},LEN({{@Aux alertas}})-2)))'},
        {"n": "Observações", "t": "opt", "w": 20},
        {"n": "Aux baixo", "t": "aux", "f": f'IF({pb},0,IF(AND(ISNUMBER({{@Estoque mínimo}}),{{@Estoque atual}}<={{@Estoque mínimo}}),1,0))'},
        {"n": "Aux vencido", "t": "aux", "f": f'IF({pb},0,IF(AND(ISNUMBER({{@Data de validade}}),N({{@Data de validade}})<cfgHoje),1,0))'},
        {"n": "Aux vencendo", "t": "aux",
         "f": f'IF({pb},0,IF(AND(ISNUMBER({{@Data de validade}}),N({{@Data de validade}})>=cfgHoje,N({{@Data de validade}})-cfgHoje<=cfgDiasAvisoVenc),1,0))'},
        {"n": "Aux alertas", "t": "aux",
         "f": f'IF({pb},"",IF(COUNTIF({{Produto}},{{@Produto}})>1,"⛔ Produto cadastrado em duplicidade; ","")'
              f'&IF({{@Aux vencido}}=1,"⛔ Vencido; ","")&IF({{@Estoque atual}}<0,"⛔ Estoque negativo; ","")'
              f'&IF({{@Aux vencendo}}=1,"⚠ Vence em "&({{@Data de validade}}-cfgHoje)&" dia(s); ","")'
              f'&IF({{@Aux baixo}}=1,"⚠ Estoque baixo; ","")&IF(OR({{@Categoria}}="",{{@Unidade}}=""),"⚠ Informe categoria e unidade; ",""))'},
    ]
    title_block(ws, "ESTOQUE DE INSUMOS",
                "À esquerda: cadastro dos produtos (saldo calculado). À direita: entradas e saídas. Tratamentos com 'quantidade de produto utilizada' dão baixa automática – não lance a mesma saída duas vezes. "
                "Dica: não use o filtro das duas tabelas ao mesmo tempo (o filtro oculta linhas inteiras da planilha).", 24)
    kpi_strip(ws, 5, [
        ("Produtos cadastrados", '=COUNTA(tblEst[[Produto]])', F_INT),
        ("Com estoque baixo", '=SUM(tblEst[[Aux baixo]])', F_INT),
        ("Vencidos", '=SUM(tblEst[[Aux vencido]])', F_INT),
        ("Próximos do vencimento", '=SUM(tblEst[[Aux vencendo]])', F_INT),
        ("Movimentações válidas", '=COUNTIF(tblMovEst[[Aux conta]],1)', F_INT),
        ("Movimentações com pendência", '=COUNTIF(tblMovEst[[Aux conta]],0)', F_INT),
    ])
    info, f0, l0 = make_table(ws, T, HDR_ROW, 1, cols, N_EST, freeze=False)
    sc = info["Situação"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    name("lstProdutos", f"OFFSET({q(S_EST)}!$A${f0},0,0,MAX(1,COUNTA(tblEst[[Produto]])),1)")
    # movimentações de estoque à direita
    T = "tblMovEst"
    start = len(cols) + 2  # deixa uma coluna de separação
    blank = 'AND({@Data}="",{@Produto}="",{@Tipo}="",{@Quantidade}="")'
    problema = ('IF(OR({@Data}="",{@Produto}="",{@Tipo}="",{@Quantidade}=""),"⚠ Incompleto: informe data, produto, tipo e quantidade",'
                'IF(NOT(ISNUMBER({@Data})),"⚠ Data inválida",'
                'IF(COUNTIF(tblEst[[Produto]],{@Produto})=0,"⚠ Produto não cadastrado no estoque",'
                'IF(COUNTIF(lstTipoMovEst,{@Tipo})=0,"⚠ Tipo inválido",'
                'IF(NOT(ISNUMBER({@Quantidade})),"⚠ Quantidade inválida",IF({@Quantidade}<=0,"⚠ Quantidade deve ser maior que zero",""))))))')
    chave = '{@Data}&"|"&{@Produto}&"|"&{@Tipo}&"|"&{@Quantidade}'
    mcols = [
        {"n": "Data", "t": "req", "w": 12, "fmt": F_DATA, "dv": ("date", None)},
        {"n": "Produto", "t": "req", "w": 22, "dv": ("list", "=lstProdutos")},
        {"n": "Tipo", "t": "req", "w": 9, "dv": ("list", "=lstTipoMovEst")},
        {"n": "Quantidade", "t": "req", "w": 10, "fmt": "#,##0.00", "dv": ("decimal_gt0", None)},
        {"n": "Observações", "t": "opt", "w": 20},
        situacao_col(blank),
        *std_status(blank, problema, chave),
    ]
    ws.column_dimensions[L(start - 1)].width = 3
    info2, f0, l0 = make_table(ws, T, HDR_ROW, start, mcols, N_MOVEST, freeze=False)
    sc = info2["Situação do lançamento"]
    status_cf(ws, f"{sc}{f0}:{sc}{l0}", f"{sc}{f0}")
    section(ws, f"A7:{L(len(cols))}7", "PRODUTOS EM ESTOQUE")
    section(ws, f"{L(start)}7:{L(start+len(mcols)-1)}7", "ENTRADAS E SAÍDAS DE ESTOQUE")
    ws.freeze_panes = ws.cell(HDR_ROW + 1, 2)
    print_setup(ws)

    # =====================================================================
    # 14. RELATÓRIOS
    # =====================================================================
    ws = ws_[S_REL]
    title_block(ws, "RELATÓRIOS GERENCIAIS",
                "Resumos automáticos. Informe um período nas células amarelas (em branco = todo o histórico). Os gráficos do PAINEL PRINCIPAL usam estes dados.", 14, legenda=False)
    set_widths(ws, {"A": 2, "B": 34, "C": 16, "D": 12, "E": 3, "F": 22, "G": 13, "H": 13, "I": 13, "J": 13, "K": 15, "L": 12, "M": 13, "N": 13})
    section(ws, "B4:D4", "PERÍODO DO RELATÓRIO")
    ws["B5"], ws["B6"] = "Data inicial", "Data final"
    for c in ("C5", "C6"):
        ws[c].fill = fill("FFF9DB")
        ws[c].border = BORDA
        ws[c].number_format = F_DATA
        ws[c].font = font(11, True, VERDE_ESC)
    add_dv(ws, "C5:C6", "date", title="Período", prompt="Opcional. Em branco = todo o histórico.")
    ws["D5"] = '=IF(C5="",DATE(1900,1,1),C5)'
    ws["D6"] = '=IF(C6="",DATE(2999,12,31),C6)'
    ws["D5"].number_format = ws["D6"].number_format = F_DATA
    ws["D5"].font = ws["D6"].font = font(8, False, CINZA_ESC)
    ws["B7"] = '=IF(AND(C5="",C6=""),"Período: todo o histórico",IF(D5>D6,"⚠ Data inicial maior que a final","Período selecionado"))'
    ws["B7"].font = font(9, True, DOURADO)
    name("repIni", f"{q(S_REL)}!$D$5")
    name("repFim", f"{q(S_REL)}!$D$6")
    per = lambda tbl, dc="Data": f'{tbl}[[{dc}]],">="&repIni,{tbl}[[{dc}]],"<="&repFim'

    section(ws, "B9:C9", "RESUMO DO PERÍODO")
    resumo = [
        ("Compras – animais comprados", f'=SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1,{per("tblCompras")})', F_INT),
        ("Compras – valor investido", f'=SUMIFS(tblCompras[[Valor total]],tblCompras[[Aux conta]],1,{per("tblCompras")})', F_MOEDA),
        ("Vendas – animais vendidos", f'=SUMIFS(tblRec[[Quantidade vendida]],tblRec[[Aux conta]],1,tblRec[[Tipo de receita]],"Venda de animais",{per("tblRec")})', F_INT),
        ("Receita com venda de animais", f'=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1,tblRec[[Tipo de receita]],"Venda de animais",{per("tblRec")})', F_MOEDA),
        ("Outras receitas", f'=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1,tblRec[[Tipo de receita]],"Outras receitas",{per("tblRec")})', F_MOEDA),
        ("Receitas totais", "=C13+C14", F_MOEDA),
        ("Despesas totais", f'=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,{per("tblDesp")})', F_MOEDA),
        ("Resultado (receitas − despesas − compras)", "=C15-C16-C11", F_MOEDA),
        ("Nascimentos", f'=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Nascimento",tblMov[[Aux conta]],1,{per("tblMov")})', F_INT),
        ("Mortes", f'=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Morte",tblMov[[Aux conta]],1,{per("tblMov")})', F_INT),
        ("Pesagens (linhas válidas)", f'=COUNTIFS(tblPes[[Aux conta]],1,{per("tblPes", "Data da pesagem")})', F_INT),
        ("Tratamentos iniciados", f'=COUNTIFS(tblMed[[Aux conta]],1,{per("tblMed", "Data da aplicação")})', F_INT),
    ]
    for i, (rot, f, fmt) in enumerate(resumo):
        r = 10 + i
        ws.cell(r, 2, rot).font = font(10, rot.startswith("Resultado"))
        c = ws.cell(r, 3, f)
        c.number_format = fmt
        c.font = font(10, True, VERDE_ESC)
        c.border = Border(bottom=Side(style="hair", color=CINZA_MED))
        ws.cell(r, 2).border = Border(bottom=Side(style="hair", color=CINZA_MED))
    ws.conditional_formatting.add("C17", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONTE, color=VERMELHO, bold=True)))

    section(ws, "F9:H9", "INDICADORES DO REBANHO ATUAL")
    ind = [
        ("Total de animais", "=kpiTotal", F_INT),
        ("Animais com pesagem", "=kpiPesados", F_INT),
        ("Peso total estimado (kg)", "=kpiPesoTotal", F_KG),
        ("Peso médio (kg)", "=kpiPesoMedio", F_KG),
        ("Arrobas totais estimadas", "=kpiArrobas", F_ARROBA),
        ("Animais por hectare de pastagem", "=kpiAnimHa", "0.00"),
        ("Taxa de lotação (UA por ha)", "=kpiLotacao", "0.00"),
        ("Despesas do período por animal atual", '=IF(kpiTotal>0,C16/kpiTotal,"Dados insuficientes")', F_MOEDA),
        ("Despesas do período por arroba em estoque", '=IF(AND(ISNUMBER(kpiArrobas),N(kpiArrobas)>0),C16/kpiArrobas,"Dados insuficientes")', F_MOEDA),
        ("Arrobas produzidas (lotes com 2+ pesagens)", '=SUM(tblLotes[[Arrobas produzidas (estimado)]])', F_ARROBA),
        ("Custo por arroba produzida (desp. diretas de lotes)", '=IFERROR(SUMIFS(tblLotes[[Despesas diretas]],tblLotes[[Arrobas produzidas (estimado)]],">0")/SUMIFS(tblLotes[[Arrobas produzidas (estimado)]],tblLotes[[Arrobas produzidas (estimado)]],">0"),"Dados insuficientes")', F_MOEDA),
    ]
    for i, (rot, f, fmt) in enumerate(ind):
        r = 10 + i
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        ws.cell(r, 6, rot).font = font(10)
        c = ws.cell(r, 8, f)
        c.number_format = fmt
        c.font = font(10, True, VERDE_ESC)
        c.alignment = Alignment(horizontal="right")
        for cc in (6, 7, 8):
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))

    # Despesas por categoria (período)
    R0 = 24
    section(ws, f"B{R0}:D{R0}", "DESPESAS POR CATEGORIA (período)")
    for j, h in enumerate(["Categoria", "Valor", "% do total"]):
        c = ws.cell(R0 + 1, 2 + j, h)
        c.fill = fill(VERDE); c.font = font(9, True, BRANCO); c.alignment = Alignment(horizontal="center")
    NCAT = 20
    for i in range(NCAT):
        r = R0 + 2 + i
        ws.cell(r, 2, f"=IF({q(S_CFG)}!J{CFG_LF+i}=\"\",\"\",{q(S_CFG)}!J{CFG_LF+i})")
        ws.cell(r, 3, f'=IF(B{r}="","",SUMIFS(tblDesp[[Valor]],tblDesp[[Categoria]],B{r},tblDesp[[Aux conta]],1,{per("tblDesp")}))').number_format = F_MOEDA
        ws.cell(r, 4, f'=IF(OR(B{r}="",$C$16=0),"",C{r}/$C$16)').number_format = F_PCT
        for cc in (2, 3, 4):
            ws.cell(r, cc).font = font(9)
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))
    ws.conditional_formatting.add(f"C{R0+2}:C{R0+1+NCAT}", DataBarRule(start_type="min", end_type="max", color="B7E4C7"))
    DESP_CAT = (R0 + 2, R0 + 1 + NCAT)
    ws.cell(R0 + 2 + NCAT, 2, f'=IF(SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,{per("tblDesp")})<>SUM(C{R0+2}:C{R0+1+NCAT}),"⚠ Há despesas com categoria fora da lista (verifique)","")').font = font(8, True, LARANJA)

    # Animais por categoria (atual)
    section(ws, f"F{R0}:L{R0}", "ANIMAIS POR CATEGORIA (rebanho atual)")
    for j, h in enumerate(["Categoria", "Total", "Machos", "Fêmeas", "Lotes mistos", "Peso estimado (kg)", "% do rebanho"]):
        c = ws.cell(R0 + 1, 6 + j, h)
        c.fill = fill(VERDE); c.font = font(9, True, BRANCO); c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i in range(NCAT):
        r = R0 + 2 + i
        ws.cell(r, 6, f"=IF({q(S_CFG)}!B{CFG_LF+i}=\"\",\"\",{q(S_CFG)}!B{CFG_LF+i})")
        ws.cell(r, 7, f'=IF(F{r}="","",SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Categoria]],F{r}))').number_format = F_INT
        ws.cell(r, 8, f'=IF(F{r}="","",SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Categoria]],F{r},tblLotes[[Sexo]],"Macho"))').number_format = F_INT
        ws.cell(r, 9, f'=IF(F{r}="","",SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Categoria]],F{r},tblLotes[[Sexo]],"Fêmea"))').number_format = F_INT
        ws.cell(r, 10, f'=IF(F{r}="","",SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Categoria]],F{r},tblLotes[[Sexo]],"Misto"))').number_format = F_INT
        ws.cell(r, 11, f'=IF(F{r}="","",SUMIFS(tblLotes[[Peso total estimado (kg)]],tblLotes[[Categoria]],F{r}))').number_format = F_KG
        ws.cell(r, 12, f'=IF(OR(F{r}="",kpiTotal=0),"",G{r}/kpiTotal)').number_format = F_PCT
        for cc in range(6, 13):
            ws.cell(r, cc).font = font(9)
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))
    ANIM_CAT = (R0 + 2, R0 + 1 + NCAT)

    # Por etapa
    R1 = R0 + NCAT + 5
    section(ws, f"B{R1}:H{R1}", "RESUMO POR ETAPA PRODUTIVA")
    for j, h in enumerate(["Etapa", "Lotes ativos", "Animais", "Peso estimado (kg)", "Despesas (período)", "Despesa por animal", "GMD médio (kg/dia)"]):
        c = ws.cell(R1 + 1, 2 + j, h)
        c.fill = fill(VERDE); c.font = font(9, True, BRANCO); c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, et in enumerate(["Cria", "Recria", "Engorda", "Geral"]):
        r = R1 + 2 + i
        ws.cell(r, 2, et)
        if et != "Geral":
            ws.cell(r, 3, f'=COUNTIFS(tblLotes[[Etapa atual]],B{r},tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>")').number_format = F_INT
            ws.cell(r, 4, f'=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Etapa atual]],B{r})').number_format = F_INT
            ws.cell(r, 5, f'=SUMIFS(tblLotes[[Peso total estimado (kg)]],tblLotes[[Etapa atual]],B{r})').number_format = F_KG
            ws.cell(r, 8, f'=IFERROR(SUMIFS(tblLotes[[Aux gmd x qtd]],tblLotes[[Etapa atual]],B{r})/SUMIFS(tblLotes[[Aux qtd com gmd]],tblLotes[[Etapa atual]],B{r}),"Dados insuficientes")').number_format = F_GMD
        else:
            ws.cell(r, 3, "—"); ws.cell(r, 4, "—"); ws.cell(r, 5, "—"); ws.cell(r, 8, "—")
        ws.cell(r, 6, f'=SUMIFS(tblDesp[[Valor]],tblDesp[[Etapa considerada]],B{r},tblDesp[[Aux conta]],1,{per("tblDesp")})').number_format = F_MOEDA
        ws.cell(r, 7, f'=IF(B{r}="Geral","—",IF(N(D{r})>0,F{r}/D{r},"Dados insuficientes"))').number_format = F_MOEDA
        for cc in range(2, 9):
            ws.cell(r, cc).font = font(9, cc == 2)
            ws.cell(r, cc).alignment = Alignment(horizontal="center" if cc > 2 else "left")
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))

    # Últimos 12 meses
    R2 = R1 + 8
    section(ws, f"B{R2}:M{R2}", "ÚLTIMOS 12 MESES (base: data de hoje)")
    mh = ["Mês", "Rebanho no fim do mês", "Nascimentos", "Mortes", "Animais comprados", "Compras (R$)",
          "Animais vendidos", "Receitas (R$)", "Despesas (R$)", "Resultado (R$)", "Peso médio nas pesagens (kg)", "Despesas acumuladas"]
    for j, h in enumerate(mh):
        c = ws.cell(R2 + 1, 2 + j, h)
        c.fill = fill(VERDE); c.font = font(9, True, BRANCO); c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[R2 + 1].height = 32
    for i in range(12):
        r = R2 + 2 + i
        ws.cell(r, 2, f"=DATE(YEAR(cfgHoje),MONTH(cfgHoje)-{11-i},1)").number_format = F_MES
        fim = f"EOMONTH(B{r},0)"
        mes = lambda tbl, dc="Data": f'{tbl}[[{dc}]],">="&B{r},{tbl}[[{dc}]],"<="&{fim}'
        ate = lambda tbl, dc="Data": f'{tbl}[[{dc}]],"<="&{fim}'
        ws.cell(r, 3, f'=SUMIFS(tblLotes[[Quantidade inicial]],tblLotes[[Data de entrada]],"<="&{fim},tblLotes[[ID do lote]],"<>")'
                      f'+SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1,{ate("tblCompras")})'
                      f'+SUMIFS(tblMov[[Quantidade]],tblMov[[Aux efeito]],"Entrada",tblMov[[Aux conta]],1,{ate("tblMov")})'
                      f'-SUMIFS(tblMov[[Quantidade]],tblMov[[Aux efeito]],"Saída",tblMov[[Aux conta]],1,{ate("tblMov")})'
                      f'-SUMIFS(tblRec[[Quantidade vendida]],tblRec[[Tipo de receita]],"Venda de animais",tblRec[[Aux conta]],1,{ate("tblRec")})').number_format = F_INT
        ws.cell(r, 4, f'=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Nascimento",tblMov[[Aux conta]],1,{mes("tblMov")})').number_format = F_INT
        ws.cell(r, 5, f'=SUMIFS(tblMov[[Quantidade]],tblMov[[Tipo de movimentação]],"Morte",tblMov[[Aux conta]],1,{mes("tblMov")})').number_format = F_INT
        ws.cell(r, 6, f'=SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1,{mes("tblCompras")})').number_format = F_INT
        ws.cell(r, 7, f'=SUMIFS(tblCompras[[Valor total]],tblCompras[[Aux conta]],1,{mes("tblCompras")})').number_format = F_MOEDA
        ws.cell(r, 8, f'=SUMIFS(tblRec[[Quantidade vendida]],tblRec[[Tipo de receita]],"Venda de animais",tblRec[[Aux conta]],1,{mes("tblRec")})').number_format = F_INT
        ws.cell(r, 9, f'=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1,{mes("tblRec")})').number_format = F_MOEDA
        ws.cell(r, 10, f'=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,{mes("tblDesp")})').number_format = F_MOEDA
        ws.cell(r, 11, f"=I{r}-J{r}-G{r}").number_format = F_MOEDA
        ws.cell(r, 12, f'=IF(SUMIFS(tblPes[[Quantidade de animais]],tblPes[[Aux conta]],1,{mes("tblPes", "Data da pesagem")})=0,"",'
                       f'SUMIFS(tblPes[[Peso total (kg)]],tblPes[[Aux conta]],1,{mes("tblPes", "Data da pesagem")})/SUMIFS(tblPes[[Quantidade de animais]],tblPes[[Aux conta]],1,{mes("tblPes", "Data da pesagem")}))').number_format = F_KG
        ws.cell(r, 13, f"=SUM(J${R2+2}:J{r})").number_format = F_MOEDA
        for cc in range(2, 14):
            ws.cell(r, cc).font = font(9)
            ws.cell(r, cc).alignment = Alignment(horizontal="center")
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))
    MES = (R2 + 1, R2 + 2, R2 + 13)
    ws.conditional_formatting.add(f"K{R2+2}:K{R2+13}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONTE, color=VERMELHO)))
    ws.cell(R2 + 14, 2, "Rebanho no fim do mês = quantidades iniciais dos lotes já cadastrados + compras + entradas − saídas − vendas até o fim do mês. "
                        "Peso médio nas pesagens = média ponderada de todas as pesagens do mês (não é o peso do rebanho inteiro).").font = font(8, False, CINZA_ESC, True)
    ws.freeze_panes = "A4"
    print_setup(ws)

    # =====================================================================
    # 1. PAINEL PRINCIPAL
    # =====================================================================
    ws = ws_[S_PAINEL]
    set_widths(ws, {"A": 2})
    for i in range(2, 18):
        ws.column_dimensions[L(i)].width = 11.5
    ws.column_dimensions["R"].width = 4
    ws.merge_cells("B1:Q1")
    ws["B1"] = '=UPPER(cfgNome)'
    ws["B1"].font = font(22, True, BRANCO)
    ws["B1"].alignment = Alignment(vertical="center", indent=1)
    ws.merge_cells("B2:N2")
    ws["B2"] = "Painel principal – gestão de pecuária bovina de corte   |   Atualizado automaticamente a cada lançamento"
    ws["B2"].font = font(10, False, DOURADO_CLARO, True)
    ws["B2"].alignment = Alignment(vertical="center", indent=1)
    ws.merge_cells("O2:P2")
    ws["O2"] = "Data de referência:"
    ws["O2"].font = font(9, True, DOURADO_CLARO)
    ws["O2"].alignment = Alignment(horizontal="right", vertical="center")
    ws["Q2"] = "=cfgHoje"
    ws["Q2"].number_format = F_DATA
    ws["Q2"].font = font(10, True, BRANCO)
    for rr in (1, 2):
        for cc in range(1, 19):
            ws.cell(rr, cc).fill = fill(VERDE_ESC)
    for cc in range(1, 19):
        ws.cell(3, cc).fill = fill(DOURADO)
    ws.row_dimensions[1].height = 40
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 4

    # ---- cálculos de apoio (colunas ocultas U:W) ----------------------
    for col_ in ("S", "T", "U", "V", "W"):
        ws.column_dimensions[col_].hidden = True
    apoio = [
        ("kpiTotal", "=SUM(tblLotes[[Quantidade atual]])"),
        ("kpiMachos", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Sexo]],"Macho")'),
        ("kpiFemeas", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Sexo]],"Fêmea")'),
        ("kpiMistos", '=SUMIFS(tblLotes[[Quantidade atual]],tblLotes[[Sexo]],"Misto")'),
        ("kpiPesados", "=SUM(tblLotes[[Aux qtd com peso]])"),
        ("kpiPesoTotal", "=SUM(tblLotes[[Peso total estimado (kg)]])"),
        ("kpiPesoMedio", '=IF(kpiPesados>0,kpiPesoTotal/kpiPesados,"Dados insuficientes")'),
        ("kpiArrobas", '=IF(kpiPesados>0,kpiPesoTotal/cfgKgArroba,"Dados insuficientes")'),
        ("kpiAnimHa", '=IF(AND(kpiTotal>0,cfgHaPast>0),kpiTotal/cfgHaPast,"Dados insuficientes")'),
        ("kpiHaAnimal", '=IF(AND(kpiTotal>0,cfgHaPast>0),cfgHaPast/kpiTotal,"Dados insuficientes")'),
        ("kpiLotacao", '=IF(OR(kpiTotal<=0,cfgHaPast<=0,cfgPesoUA<=0,kpiPesados<kpiTotal),"Dados insuficientes",(kpiPesoTotal/cfgPesoUA)/cfgHaPast)'),
        ("kpiCompras", "=SUMIFS(tblCompras[[Valor total]],tblCompras[[Aux conta]],1)"),
        ("kpiDespesas", "=SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1)"),
        ("kpiReceitas", "=SUMIFS(tblRec[[Valor total]],tblRec[[Aux conta]],1)"),
        ("kpiResultado", "=kpiReceitas-kpiDespesas-kpiCompras"),
        ("kpiTratAndamento", '=COUNTIF(tblMed[[Situação do tratamento]],"Em andamento")+COUNTIF(tblMed[[Situação do tratamento]],"Próximo do término")'),
    ]
    for i, (nm, f) in enumerate(apoio):
        r = 40 + i
        ws.cell(r, 21, nm)
        ws.cell(r, 22, f)
        name(nm, f"{q(S_PAINEL)}!$V${r}")

    def cards(row, titulo, items):
        section(ws, f"B{row}:Q{row}", titulo)
        cidx = 2
        for rot, f, fmt, sub in items:
            a, b = L(cidx), L(cidx + 3)
            for rr in (row + 1, row + 2, row + 3):
                ws.merge_cells(f"{a}{rr}:{b}{rr}")
            c = ws[f"{a}{row+1}"]; c.value = rot
            c.font = font(9, True, CINZA_ESC); c.alignment = Alignment(horizontal="center", vertical="bottom")
            v = ws[f"{a}{row+2}"]; v.value = f; v.number_format = fmt
            v.font = font(18, True, VERDE_ESC); v.alignment = Alignment(horizontal="center", vertical="center")
            sb = ws[f"{a}{row+3}"]; sb.value = sub
            sb.font = font(8, False, CINZA_ESC, True); sb.alignment = Alignment(horizontal="center", vertical="top")
            for i in range(cidx, cidx + 4):
                first, lastc = i == cidx, i == cidx + 3
                for rr in (row + 1, row + 2, row + 3):
                    ws.cell(rr, i).fill = fill(VERDE_SUAVE)
                    ws.cell(rr, i).border = Border(
                        left=Side(style="medium", color=BRANCO) if first else None,
                        right=Side(style="medium", color=BRANCO) if lastc else None,
                        top=Side(style="thick", color=DOURADO) if rr == row + 1 else None)
            cidx += 4
        ws.row_dimensions[row + 1].height = 20
        ws.row_dimensions[row + 2].height = 34
        ws.row_dimensions[row + 3].height = 18

    cards(5, "REBANHO", [
        ("Total de animais", "=kpiTotal", F_INT, '=IF(kpiMistos>0,kpiMistos&" em lotes mistos (sexo não separado)","")'),
        ("Machos", "=kpiMachos", F_INT, ""),
        ("Fêmeas", "=kpiFemeas", F_INT, ""),
        ("Peso médio (kg)", "=kpiPesoMedio", F_KG, '=IF(kpiTotal=0,"",kpiPesados&" de "&kpiTotal&" animais com pesagem")'),
    ])
    cards(10, "PESO E ÁREA", [
        ("Peso total estimado (kg)", "=kpiPesoTotal", F_KG, ""),
        ("Arrobas totais", "=kpiArrobas", F_ARROBA, '="arroba de "&cfgKgArroba&" kg"'),
        ("Área de pastagem (ha)", "=cfgHaPast", F_HA, '="área total "&FIXED(cfgHaTotal,2)&" ha  •  restante "&FIXED(cfgHaRest,2)&" ha"'),
        ("Taxa de lotação (UA/ha)", "=kpiLotacao", "0.00",
         '=IF(ISNUMBER(kpiAnimHa),FIXED(kpiAnimHa,2)&" animais/ha  •  "&FIXED(kpiHaAnimal,2)&" ha/animal","")'),
    ])
    cards(15, "FINANCEIRO (acumulado)", [
        ("Compras de animais", "=kpiCompras", F_MOEDA, ""),
        ("Despesas", "=kpiDespesas", F_MOEDA, ""),
        ("Receitas", "=kpiReceitas", F_MOEDA, ""),
        ("Resultado", "=kpiResultado", F_MOEDA, "receitas − despesas − compras"),
    ])
    ws.conditional_formatting.add("N17", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONTE, size=24, color=VERMELHO, bold=True)))

    # ---- Alertas: mostra somente os que estão ativos ------------------
    section(ws, "B20:F20", "ALERTAS", color=DOURADO)
    ws.merge_cells("B21:E21")
    ws["B21"] = "Tratamentos em andamento"
    ws["B21"].font = font(9, True, VERDE_ESC)
    ws["F21"] = "=kpiTratAndamento"
    ws["F21"].font = font(10, True, VERDE_ESC)
    ws["F21"].alignment = Alignment(horizontal="center")
    for cc in range(2, 7):
        ws.cell(21, cc).fill = fill(VERDE_SUAVE)
    alertas = [
        ("Tratamentos perto do fim → MEDICAMENTOS", '=COUNTIF(tblMed[[Situação do tratamento]],"Próximo do término")'),
        ("Estoque baixo → ESTOQUE", "=SUM(tblEst[[Aux baixo]])"),
        ("Produtos vencidos → ESTOQUE", "=SUM(tblEst[[Aux vencido]])"),
        ("Produtos perto do vencimento → ESTOQUE", "=SUM(tblEst[[Aux vencendo]])"),
        ("Lotes com saldo negativo → LOTES", '=COUNTIF(tblLotes[[Quantidade atual]],"<0")'),
        ("Lotes sem pesagem recente → LOTES", "=SUM(tblLotes[[Aux pesagem pendente]])"),
        ("Possível contagem dupla → LOTES", "=SUM(tblLotes[[Aux dupla contagem]])"),
        ("Cadastro de lote incompleto/repetido → LOTES", '=SUMPRODUCT(((tblLotes[[Aux id duplicado]]=1)+(tblLotes[[Aux incompleto]]=1)>0)*1)'),
        ("Situação do lote incoerente → LOTES", "=SUM(tblLotes[[Aux situação incoerente]])"),
        ("Lançamentos não contabilizados",
         "=COUNTIF(tblMov[[Aux conta]],0)+COUNTIF(tblCompras[[Aux conta]],0)+COUNTIF(tblPes[[Aux conta]],0)+COUNTIF(tblMed[[Aux conta]],0)"
         "+COUNTIF(tblDesp[[Aux conta]],0)+COUNTIF(tblRec[[Aux conta]],0)+COUNTIF(tblMovEst[[Aux conta]],0)"),
        ("Possíveis lançamentos duplicados",
         "=SUM(tblMov[[Aux duplicidade]])+SUM(tblCompras[[Aux duplicidade]])+SUM(tblPes[[Aux duplicidade]])+SUM(tblMed[[Aux duplicidade]])"
         "+SUM(tblDesp[[Aux duplicidade]])+SUM(tblRec[[Aux duplicidade]])+SUM(tblMovEst[[Aux duplicidade]])"),
        ("Falhas na verificação → CONFIGURAÇÕES", "=chkFalhas"),
    ]
    A0 = 22
    for i, (rot, f) in enumerate(alertas):
        r = A0 + i
        ws.cell(r, 21, rot)
        ws.cell(r, 22, f)
        ws.cell(r, 23, f'=IF(N(V{r})>0,COUNTIF(V${A0}:V{r},">0"),"")')
    AL = f"$U${A0}:$U${A0+len(alertas)-1}"
    AV = f"$V${A0}:$V${A0+len(alertas)-1}"
    AW = f"$W${A0}:$W${A0+len(alertas)-1}"
    for i in range(10):
        r = 22 + i
        ws.merge_cells(f"B{r}:E{r}")
        ws.cell(r, 2, f'=IFERROR(INDEX({AL},MATCH({i+1},{AW},0)),IF({i+1}=1,"✔ Nenhum alerta no momento",""))').font = font(9)
        c = ws.cell(r, 6, f'=IFERROR(INDEX({AV},MATCH({i+1},{AW},0)),"")')
        c.font = font(10, True, LARANJA)
        c.alignment = Alignment(horizontal="center")
        for cc in range(2, 7):
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))
    ws.conditional_formatting.add("B22:E31", FormulaRule(formula=['LEFT($B22,1)="✔"'], font=Font(name=FONTE, color=VERDE, bold=True)))
    ws.conditional_formatting.add("B22:F31", FormulaRule(formula=['N($F22)>0'], fill=fill(LARANJA_CLARO)))

    # ---- Animais por categoria ----------------------------------------
    section(ws, "H20:K20", "ANIMAIS POR CATEGORIA")
    for j, h in enumerate(["Categoria", "", "Qtd", "%"]):
        c = ws.cell(21, 8 + j, h); c.fill = fill(VERDE_CLARO); c.font = font(9, True, VERDE_ESC)
        c.alignment = Alignment(horizontal="left" if j == 0 else "center")
    ws.merge_cells("H21:I21")
    for i in range(10):
        r = 22 + i
        src = ANIM_CAT[0] + i
        ws.merge_cells(f"H{r}:I{r}")
        ws.cell(r, 8, f"={q(S_REL)}!F{src}").font = font(9)
        ws.cell(r, 10, f"={q(S_REL)}!G{src}").number_format = F_INT
        ws.cell(r, 11, f"={q(S_REL)}!L{src}").number_format = F_PCT
        for cc in range(8, 12):
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))
            if cc > 9:
                ws.cell(r, cc).font = font(9, cc == 10)
                ws.cell(r, cc).alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add("J22:J31", DataBarRule(start_type="num", start_value=0, end_type="max", color="95D5B2"))

    # ---- Animais por lote ---------------------------------------------
    section(ws, "M20:Q20", "ANIMAIS POR LOTE (ativos)")
    for j, (h, c0) in enumerate([("Lote", 13), ("Categoria", 14), ("Qtd", 16), ("Peso médio", 17)]):
        c = ws.cell(21, c0, h); c.fill = fill(VERDE_CLARO); c.font = font(9, True, VERDE_ESC); c.alignment = Alignment(horizontal="center")
    ws.cell(21, 15).fill = fill(VERDE_CLARO)
    ws.merge_cells("N21:O21")
    for i in range(10):
        r = 22 + i
        ws.cell(r, 19, f'=IFERROR(MATCH({i+1},tblLotes[[Aux seq ativo]],0),"")')
        ws.merge_cells(f"N{r}:O{r}")
        for j, (src, c0, fmt) in enumerate([("ID do lote", 13, "@"), ("Categoria", 14, "@"), ("Quantidade atual", 16, F_INT), ("Peso médio atual (kg)", 17, F_KG)]):
            c = ws.cell(r, c0, f'=IF($S{r}="","",INDEX(tblLotes[[{src}]],$S{r}))')
            c.font = font(9, j == 2)
            c.alignment = Alignment(horizontal="center")
            c.number_format = fmt
        for cc in range(13, 18):
            ws.cell(r, cc).border = Border(bottom=Side(style="hair", color=CINZA_MED))
    ws["M32"] = '=IF(COUNTIFS(tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>")>10,"Mostrando 10 de "&COUNTIFS(tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>")&" lotes – veja todos em CADASTRO DE LOTES","")'
    ws["M32"].font = font(7, False, CINZA_ESC, True)

    # Gráficos
    section(ws, "B34:Q34", "GRÁFICOS")
    rel = ws_[S_REL]
    hr, m1, m2 = MES
    charts = []
    # 1 Evolução do rebanho
    c1 = LineChart()
    c1.title = "Evolução do rebanho (animais no fim do mês)"
    c1.add_data(Reference(rel, min_col=3, min_row=hr, max_row=m2), titles_from_data=True)
    c1.set_categories(Reference(rel, min_col=2, min_row=m1, max_row=m2))
    style_chart(c1, [VERDE])
    c1.legend = None
    c1.series[0].smooth = False
    c1.series[0].marker = Marker(symbol="circle", size=6)
    charts.append(c1)
    # 2 Evolução do peso
    c2 = BarChart(); c2.type = "col"
    c2.title = "Peso médio nas pesagens do mês (kg)"
    c2.add_data(Reference(rel, min_col=12, min_row=hr, max_row=m2), titles_from_data=True)
    c2.set_categories(Reference(rel, min_col=2, min_row=m1, max_row=m2))
    style_chart(c2, [DOURADO]); c2.legend = None
    charts.append(c2)
    # 3 Despesas por categoria
    c3 = BarChart(); c3.type = "bar"
    c3.title = "Despesas por categoria (período dos relatórios)"
    c3.add_data(Reference(rel, min_col=3, min_row=DESP_CAT[0] - 1, max_row=DESP_CAT[1]), titles_from_data=True)
    c3.set_categories(Reference(rel, min_col=2, min_row=DESP_CAT[0], max_row=DESP_CAT[1]))
    style_chart(c3, [VERDE_MED]); c3.legend = None
    c3.x_axis.scaling.orientation = "maxMin"
    charts.append(c3)
    # 4 Receitas e despesas
    c4 = BarChart(); c4.type = "col"
    c4.title = "Receitas × despesas × compras por mês (R$)"
    c4.add_data(Reference(rel, min_col=9, min_row=hr, max_row=m2), titles_from_data=True)
    c4.add_data(Reference(rel, min_col=10, min_row=hr, max_row=m2), titles_from_data=True)
    c4.add_data(Reference(rel, min_col=7, min_row=hr, max_row=m2), titles_from_data=True)
    c4.set_categories(Reference(rel, min_col=2, min_row=m1, max_row=m2))
    style_chart(c4, [VERDE, "B23A48", DOURADO])
    charts.append(c4)
    # 5 Distribuição por categoria
    c5 = BarChart(); c5.type = "bar"
    c5.title = "Distribuição dos animais por categoria"
    c5.add_data(Reference(rel, min_col=7, min_row=ANIM_CAT[0] - 1, max_row=ANIM_CAT[1]), titles_from_data=True)
    c5.set_categories(Reference(rel, min_col=6, min_row=ANIM_CAT[0], max_row=ANIM_CAT[1]))
    style_chart(c5, [VERDE]); c5.legend = None
    c5.x_axis.scaling.orientation = "maxMin"
    charts.append(c5)
    # 6 Evolução das compras
    c6 = BarChart(); c6.type = "col"
    c6.title = "Evolução das compras de animais (R$ por mês)"
    c6.add_data(Reference(rel, min_col=7, min_row=hr, max_row=m2), titles_from_data=True)
    c6.set_categories(Reference(rel, min_col=2, min_row=m1, max_row=m2))
    style_chart(c6, [DOURADO]); c6.legend = None
    charts.append(c6)
    pos = ["B35", "J35", "B53", "J53", "B71", "J71"]
    for ch, p in zip(charts, pos):
        ch.width, ch.height = 16.2, 8.6
        if ch is not c3 and ch is not c5:
            ch.x_axis.number_format = "mmm/yy"
        ws.add_chart(ch, p)
    print_setup(ws)
    ws.freeze_panes = "A4"

    # =====================================================================
    # Verificação do sistema e guia (CONFIGURAÇÕES)
    # =====================================================================
    ws = ws_[S_CFG]
    section(ws, "B15:D15", "VERIFICAÇÃO DO SISTEMA (automática)")
    total_indep = ('SUMIFS(tblLotes[[Quantidade inicial]],tblLotes[[ID do lote]],"<>")+SUMIFS(tblCompras[[Quantidade]],tblCompras[[Aux conta]],1)'
                   '+SUMIFS(tblMov[[Quantidade]],tblMov[[Aux efeito]],"Entrada",tblMov[[Aux conta]],1)'
                   '-SUMIFS(tblMov[[Quantidade]],tblMov[[Aux efeito]],"Saída",tblMov[[Aux conta]],1)'
                   '-SUMIFS(tblRec[[Quantidade vendida]],tblRec[[Tipo de receita]],"Venda de animais",tblRec[[Aux conta]],1)')
    checks = [
        ("Rebanho: soma dos lotes = cálculo independente",
         f'=IF(SUM(tblLotes[[Quantidade atual]])={total_indep},"✔ OK","⛔ Divergência: "&SUM(tblLotes[[Quantidade atual]])&" × "&({total_indep}))'),
        ("Transferências: entradas = saídas (soma zero)",
         '=IF(SUM(tblLotes[[Nascimentos e entradas]])-SUMIFS(tblMov[[Quantidade]],tblMov[[Aux efeito]],"Entrada",tblMov[[Aux conta]],1)='
         'SUM(tblLotes[[Outras saídas e transferências]])+SUM(tblLotes[[Mortes]])-SUMIFS(tblMov[[Quantidade]],tblMov[[Aux efeito]],"Saída",tblMov[[Aux conta]],1),"✔ OK","⛔ Divergência nas transferências")'),
        ("Lotes com saldo negativo",
         '=IF(COUNTIF(tblLotes[[Quantidade atual]],"<0")=0,"✔ OK","⛔ "&COUNTIF(tblLotes[[Quantidade atual]],"<0")&" lote(s) – ver CADASTRO DE LOTES")'),
        ("IDs de lote duplicados",
         '=IF(SUM(tblLotes[[Aux id duplicado]])=0,"✔ OK","⛔ "&SUM(tblLotes[[Aux id duplicado]])&" linha(s) com ID repetido")'),
        ("Despesas financeiras = soma por categoria",
         f'=IF(ROUND(SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1)-SUMPRODUCT(SUMIFS(tblDesp[[Valor]],tblDesp[[Aux conta]],1,tblDesp[[Categoria]],cfgCatDespLista)),2)=0,"✔ OK","⚠ Há despesas com categoria fora da lista")'),
        ("Pesagens cobertas pela EVOLUÇÃO DE PESO",
         '=IF(COUNTIF(tblPes[[Aux primeira]],1)<=ROWS(tblEvol[[Nº]]),"✔ OK","⛔ Aumente a tabela de EVOLUÇÃO DE PESO (arraste a alça da tabela)")'),
        ("Lotes exibidos nas telas CRIA/RECRIA/ENGORDA",
         f'=IF(MAX(COUNTIFS(tblLotes[[Etapa atual]],"Cria",tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>"),COUNTIFS(tblLotes[[Etapa atual]],"Recria",tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>"),COUNTIFS(tblLotes[[Etapa atual]],"Engorda",tblLotes[[Situação]],"Ativo",tblLotes[[ID do lote]],"<>"))<={N_VIEW},"✔ OK","⚠ Mais de {N_VIEW} lotes numa etapa: ver CADASTRO DE LOTES")'),
        ("Categorias de animais exibidas nos relatórios",
         f'=IF(COUNTA(cfgCatLista)<={NCAT},"✔ OK","⚠ Relatórios exibem só as {NCAT} primeiras categorias")'),
        ("Erros de fórmula nas tabelas principais",
         '=IF(SUMPRODUCT(--ISERROR(tblLotes[[Quantidade atual]]))+SUMPRODUCT(--ISERROR(tblLotes[[Peso total estimado (kg)]]))+SUMPRODUCT(--ISERROR(tblEvol[[GMD (kg por animal por dia)]]))'
         '+SUMPRODUCT(--ISERROR(tblMed[[Dias restantes]]))+SUMPRODUCT(--ISERROR(tblEst[[Estoque atual]]))=0,"✔ OK","⛔ Há erro de fórmula – verifique se colunas automáticas foram apagadas")'),
        ("Área de pastagem não maior que a área total",
         '=IF(cfgAlqPast<=cfgAlqTotal,"✔ OK","⛔ Pastagem maior que a área total")'),
    ]
    for i, (rot, f) in enumerate(checks):
        r = 16 + i
        ws.cell(r, 2, rot).font = font(9)
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c = ws.cell(r, 3, f)
        c.font = font(9, True)
        c.alignment = Alignment(vertical="center")
        ws.row_dimensions[r].height = 24
    status_cf(ws, f"C16:C{15+len(checks)}", "C16")
    ws.cell(16 + len(checks), 2, "Falhas encontradas:").font = font(9, True)
    fc = ws.cell(16 + len(checks), 3, f'=SUMPRODUCT(--(LEFT(C16:C{15+len(checks)},1)="⛔"))+SUMPRODUCT(--(LEFT(C16:C{15+len(checks)},1)="⚠"))')
    fc.font = font(10, True, VERMELHO)
    name("chkFalhas", f"{q(S_CFG)}!$C${16+len(checks)}")

    section(ws, "F15:S15", "COMO USAR O SISTEMA – GUIA RÁPIDO")
    guia = [
        "1. CADASTRO DE LOTES – cadastre cada lote (quantidade inicial = animais que já estão na fazenda).",
        "2. COMPRAS DE ANIMAIS – a compra soma no lote de destino. Lote formado só por compra: quantidade inicial 0.",
        "3. REBANHO – nascimentos, mortes, transferências, ajustes e mudança de etapa.",
        "4. RECEITAS – 'Venda de animais' retira os animais do lote.",
        "5. PESAGENS – quantidade de animais + PESO TOTAL. Peso médio, arrobas e GMD são automáticos.",
        "6. DESPESAS, MEDICAMENTOS E ESTOQUE – lance normalmente; totais e alertas se atualizam sozinhos.",
        "Novas linhas: digite na primeira linha vazia da tabela. Não apague colunas douradas.",
        "⚠ = conferir.  ⛔ = erro.  'NÃO contabilizado' = fica fora dos totais até ser corrigido.",
    ]
    for i, t in enumerate(guia):
        r = 16 + i
        ws.merge_cells(f"F{r}:S{r}")
        c = ws.cell(r, 6, f"• {t}")
        c.font = font(9)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 28 if r > 25 else max(ws.row_dimensions[r].height or 0, 26)
    ws.freeze_panes = "A4"
    print_setup(ws)

    # ---------------------------------------------------------------------
    # Letras maiores pedem colunas e linhas maiores
    for w in wb.worksheets:
        fator = 1.08 if w.title == S_PAINEL else 1.22
        for k, d in list(w.column_dimensions.items()):
            if d.width:
                d.width = round(d.width * fator, 1)
        for k, d in list(w.row_dimensions.items()):
            if d.height:
                d.height = round(d.height * 1.25, 1)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.active = 0
    wb.save(path)
    return path


def style_chart(ch, colors):
    ch.roundedCorners = False
    ch.style = 2
    for s, cor in zip(ch.series, colors):
        s.graphicalProperties.solidFill = cor
        s.graphicalProperties.line.solidFill = cor
    if ch.legend is not None:
        ch.legend.position = "b"
        ch.legend.overlay = False
    try:
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.majorGridlines.spPr = None
    except Exception:
        pass
    if ch.title is not None:
        try:
            ch.title.overlay = False
        except Exception:
            pass
    if ch.y_axis.title is not None:
        try:
            ch.y_axis.title.overlay = False
        except Exception:
            pass


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "GESTAO_BOVINA_GARCIA.xlsx"
    build(out)
    print("Gerado:", out)
