# -*- coding: utf-8 -*-
"""Teste automatizado: preenche uma CÓPIA da planilha com dados fictícios de
teste, recalcula com LibreOffice e confere os resultados com valores esperados.
Os dados de teste NÃO vão para o arquivo entregue."""
import sys, json, subprocess, datetime as dt
from openpyxl import load_workbook
from openpyxl.worksheet.table import TableFormula

SRC, OUT, RECALC = sys.argv[1], sys.argv[2], sys.argv[3]
D = dt.datetime
wb = load_workbook(SRC)

def tinfo(name):
    for ws in wb.worksheets:
        if name in ws.tables:
            t = ws.tables[name]
            from openpyxl.utils.cell import range_boundaries
            c1, r1, c2, r2 = range_boundaries(t.ref)
            hdr = {ws.cell(r1, c).value: c for c in range(c1, c2 + 1)}
            return ws, t, hdr, r1
    raise KeyError(name)

def put(tbl, rows):
    ws, t, hdr, r1 = tinfo(tbl)
    for i, row in enumerate(rows):
        for k, v in row.items():
            ws.cell(r1 + 1 + i, hdr[k], v)

put("tblLotes", [
    {"ID do lote": "L01", "Categoria": "Vacas", "Sexo": "Fêmea", "Quantidade inicial": 20, "Data de entrada": D(2026,1,10), "Etapa inicial": "Cria", "Situação": "Ativo"},
    {"ID do lote": "L02", "Categoria": "Bezerros", "Sexo": "Macho", "Quantidade inicial": 0, "Data de entrada": D(2026,3,1), "Etapa inicial": "Cria", "Situação": "Ativo"},
    {"ID do lote": "L03", "Categoria": "Garrotes", "Sexo": "Macho", "Quantidade inicial": 0, "Data de entrada": D(2026,5,1), "Etapa inicial": "Recria", "Situação": "Ativo"},
    {"ID do lote": "L04", "Categoria": "Bois em engorda", "Sexo": "Macho", "Quantidade inicial": 10, "Data de entrada": D(2026,2,1), "Etapa inicial": "Engorda", "Situação": "Ativo"},
    {"ID do lote": "L05", "Categoria": "Novilhas", "Sexo": "Fêmea", "Quantidade inicial": 5, "Data de entrada": D(2026,5,1), "Etapa inicial": "Recria", "Situação": "Ativo"},
])
put("tblCompras", [
    {"Data": D(2026,5,1), "Origem": "Faz. A", "Categoria": "Garrotes", "Sexo": "Macho", "Quantidade": 30, "Peso total (kg)": 6000, "Valor total": 75000, "Lote de destino": "L03"},
    {"Data": D(2026,5,1), "Origem": "Faz. B", "Categoria": "Novilhas", "Sexo": "Fêmea", "Quantidade": 3, "Peso total (kg)": 900, "Valor total": 9000, "Lote de destino": "L05"},
    {"Data": D(2026,6,1), "Categoria": "Garrotes", "Sexo": "Macho", "Quantidade": 5, "Valor total": 1000},  # sem lote
])
put("tblMov", [
    {"Data": D(2026,4,10), "Tipo de movimentação": "Nascimento", "Lote": "L02", "Quantidade": 8},
    {"Data": D(2026,6,15), "Tipo de movimentação": "Morte", "Lote": "L02", "Quantidade": 1},
    {"Data": D(2026,7,1), "Tipo de movimentação": "Transferência entre lotes", "Lote": "L03", "Lote destino": "L04", "Quantidade": 10},
    {"Data": D(2026,8,1), "Tipo de movimentação": "Mudança de etapa", "Lote": "L03", "Nova etapa": "Engorda"},
    {"Data": D(2026,9,1), "Tipo de movimentação": "Morte", "Lote": "L01", "Quantidade": 1},
    {"Data": D(2026,9,1), "Tipo de movimentação": "Morte", "Lote": "L01", "Quantidade": 1},
    {"Data": D(2026,9,2), "Tipo de movimentação": "Transferência entre lotes", "Lote": "L04", "Lote destino": "L04", "Quantidade": 5},
])
put("tblRec", [
    {"Data": D(2026,10,1), "Tipo de receita": "Venda de animais", "Descrição": "Venda bois", "Quantidade vendida": 5, "Peso total (kg)": 2750, "Valor total": 30000, "Lote relacionado": "L04"},
    {"Data": D(2026,10,5), "Tipo de receita": "Outras receitas", "Descrição": "Aluguel de pasto", "Valor total": 2000},
    {"Data": D(2026,10,6), "Tipo de receita": "Venda de animais", "Descrição": "Venda sem lote", "Quantidade vendida": 2, "Valor total": 5000},
])
put("tblPes", [
    {"Data da pesagem": D(2026,5,1), "Identificação do lote": "L03", "Tipo de pesagem": "Coletiva", "Quantidade de animais": 30, "Peso total (kg)": 6000},
    {"Data da pesagem": D(2026,7,1), "Identificação do lote": "L03", "Tipo de pesagem": "Coletiva", "Quantidade de animais": 30, "Peso total (kg)": 7800},
    {"Data da pesagem": D(2026,9,1), "Identificação do lote": "L03", "Tipo de pesagem": "Coletiva", "Quantidade de animais": 20, "Peso total (kg)": 6000},
    {"Data da pesagem": D(2026,8,1), "Identificação do lote": "L04", "Tipo de pesagem": "Individual", "Identificação do animal": "A1", "Quantidade de animais": 1, "Peso total (kg)": 450},
    {"Data da pesagem": D(2026,8,1), "Identificação do lote": "L04", "Tipo de pesagem": "Individual", "Identificação do animal": "A2", "Quantidade de animais": 1, "Peso total (kg)": 470},
    {"Data da pesagem": D(2026,10,1), "Identificação do lote": "L04", "Tipo de pesagem": "Coletiva", "Quantidade de animais": 15, "Peso total (kg)": 7500},
    {"Data da pesagem": D(2026,6,1), "Identificação do lote": "L01", "Tipo de pesagem": "Coletiva", "Quantidade de animais": 18, "Peso total (kg)": 300},
])
put("tblDesp", [
    {"Data": D(2026,6,10), "Descrição": "Ração", "Categoria": "Alimentação", "Valor": 5000, "Lote relacionado": "L03", "Etapa produtiva": "Recria"},
    {"Data": D(2026,7,10), "Descrição": "Vacina", "Categoria": "Vacinas", "Valor": 800, "Lote relacionado": "L01", "Etapa produtiva": "Cria"},
    {"Data": D(2026,11,5), "Descrição": "Diesel", "Categoria": "Combustível", "Valor": 600},
    {"Data": D(2026,12,1), "Descrição": "Sal", "Categoria": "Alimentação", "Valor": 1200, "Etapa produtiva": "Engorda"},
    {"Data": D(2026,12,2), "Descrição": "Errado", "Categoria": "Outros", "Valor": 0},
])
put("tblMed", [
    {"Nome do produto": "Ivermectina", "Lote ou grupo tratado": "L04", "Data da aplicação": D(2026,12,8), "Duração informada (dias)": 5, "Quantidade de produto utilizada": 50},
    {"Nome do produto": "Vermífugo", "Lote ou grupo tratado": "L01", "Data da aplicação": D(2026,11,1), "Duração informada (dias)": 10},
    {"Nome do produto": "Produto X", "Lote ou grupo tratado": "L03", "Data da aplicação": D(2026,12,5), "Duração informada (dias)": 30},
    {"Nome do produto": "Produto Y", "Lote ou grupo tratado": "L02", "Data da aplicação": D(2026,12,20), "Duração informada (dias)": 3},
])
put("tblEst", [
    {"Produto": "Ivermectina", "Categoria": "Medicamentos", "Quantidade inicial": 500, "Unidade": "mL", "Data de validade": D(2027,12,31), "Estoque mínimo": 100},
    {"Produto": "Sal mineral", "Categoria": "Sal mineral", "Quantidade inicial": 20, "Unidade": "saco", "Estoque mínimo": 25},
    {"Produto": "Vacina Y", "Categoria": "Vacinas", "Quantidade inicial": 10, "Unidade": "dose", "Data de validade": D(2026,12,20)},
    {"Produto": "Ração Z", "Categoria": "Ração", "Quantidade inicial": 5, "Unidade": "saco", "Data de validade": D(2026,11,1)},
])
put("tblMovEst", [
    {"Data": D(2026,11,1), "Produto": "Ivermectina", "Tipo": "Entrada", "Quantidade": 200},
    {"Data": D(2026,11,15), "Produto": "Ivermectina", "Tipo": "Saída", "Quantidade": 100},
])
# Teste de crescimento: estende tblDesp 1 linha além do tamanho inicial
ws, t, hdr, r1 = tinfo("tblDesp")
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils import get_column_letter as L
c1, rr1, c2, rr2 = range_boundaries(t.ref)
newr = rr2 + 1
t.ref = f"{L(c1)}{rr1}:{L(c2)}{newr}"
t.autoFilter.ref = t.ref
for tc, c in zip(t.tableColumns, range(c1, c2 + 1)):
    if tc.calculatedColumnFormula is not None:
        ws.cell(newr, c, "=" + tc.calculatedColumnFormula.attr_text)
ws.cell(newr, hdr["Data"], D(2026,12,3)); ws.cell(newr, hdr["Descrição"], "Linha nova"); ws.cell(newr, hdr["Categoria"], "Outros"); ws.cell(newr, hdr["Valor"], 400)
wb["EVOLUÇÃO DE PESO"]["B6"] = "L03"
wb.save(OUT)

res = json.loads(subprocess.run([sys.executable, RECALC, OUT, "300"], capture_output=True, text=True).stdout)
print("recalc:", res)
v = load_workbook(OUT, data_only=True)
def row_of(tbl, key_col, key):
    for w in v.worksheets:
        if tbl in w.tables:
            pass
    ws, t, hdr, r1 = tinfo(tbl)
    w = v[ws.title]
    r = r1 + 1
    while True:
        if w.cell(r, hdr[key_col]).value == key:
            return {h: w.cell(r, c).value for h, c in hdr.items()}
        r += 1
def rows(tbl):
    ws, t, hdr, r1 = tinfo(tbl); w = v[ws.title]
    out = []
    for r in range(r1 + 1, r1 + 30):
        out.append({h: w.cell(r, c).value for h, c in hdr.items()})
    return out

fails = []
def chk(label, got, exp, tol=1e-6):
    ok = (abs(got - exp) <= tol) if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    print(("OK   " if ok else "FALHA"), label, "=>", got, "(esperado", exp, ")")
    if not ok: fails.append(label)

today = dt.date.today()
L1, L2, L3, L4, L5 = (row_of("tblLotes", "ID do lote", x) for x in ("L01", "L02", "L03", "L04", "L05"))
chk("L01 qtd", L1["Quantidade atual"], 18); chk("L01 mortes (duplicata contada)", L1["Mortes"], 2)
chk("L02 qtd", L2["Quantidade atual"], 7)
chk("L03 qtd", L3["Quantidade atual"], 20); chk("L03 etapa atual", L3["Etapa atual"], "Engorda")
chk("L04 qtd", L4["Quantidade atual"], 15); chk("L05 qtd", L5["Quantidade atual"], 8)
chk("L05 alerta dupla contagem", L5["Aux dupla contagem"], 1)
chk("L03 peso médio atual", L3["Peso médio atual (kg)"], 300)
chk("L03 peso total est", L3["Peso total estimado (kg)"], 6000)
chk("L03 GMD último", L3["GMD último período (kg por dia)"], 40 / 62)
chk("L03 GMD acumulado", L3["GMD acumulado (kg por dia)"], 100 / 123)
chk("L03 arrobas produzidas", L3["Arrobas produzidas (estimado)"], 100 * 20 / 15)
chk("L03 custo por arroba produzida", L3["Custo por arroba produzida"], 5000 / (100 * 20 / 15))
chk("L03 custo direto por animal", L3["Custo direto por animal"], 250)
chk("L04 peso médio (coletiva 01/10)", L4["Peso médio atual (kg)"], 500)
chk("L04 GMD (vs média individuais 460)", L4["GMD último período (kg por dia)"], 40 / 61)
chk("L01 sem pesagem válida", L1["Peso médio atual (kg)"], "Sem pesagem")
chk("L01 peso total", L1["Peso total estimado (kg)"], "Dados insuficientes")
c = rows("tblCompras")
chk("Compra1 peso médio", c[0]["Peso médio (kg)"], 200); chk("Compra1 valor/@", c[0]["Valor por arroba"], 187.5)
chk("Compra1 valor/animal", c[0]["Valor por animal"], 2500); chk("Compra3 não contabilizada", c[2]["Aux conta"], 0)
m = rows("tblMov")
chk("Mov duplicada sinalizada", m[5]["Aux duplicidade"], 1); chk("Transf origem=destino rejeitada", m[6]["Aux conta"], 0)
r_ = rows("tblRec")
chk("Venda valor/@", r_[0]["Valor por arroba"], 30000 / (2750 / 15)); chk("Venda sem lote rejeitada", r_[2]["Aux conta"], 0)
p = rows("tblPes")
chk("Pesagem fora de faixa rejeitada", p[6]["Aux conta"], 0)
chk("Pesagem L03 peso médio @", p[1]["Peso médio (arrobas)"], 260 / 15)
ev = [x for x in rows("tblEvol") if x["Lote"]]
chk("Evolução: nº de linhas lote-data", len(ev), 5)
e3 = [x for x in ev if x["Lote"] == "L03"]
e3.sort(key=lambda x: x["Data da pesagem"])
chk("Evol L03 #1 anterior", e3[0]["Peso médio anterior (kg)"], "Dados insuficientes")
chk("Evol L03 #2 dif", e3[1]["Diferença de peso (kg por animal)"], 60); chk("Evol L03 #2 dias", e3[1]["Dias entre pesagens"], 61)
chk("Evol L03 #2 GMD", e3[1]["GMD (kg por animal por dia)"], 60 / 61); chk("Evol L03 #2 cresc", e3[1]["Crescimento percentual"], 0.3)
chk("Evol L03 #3 obs qtd", e3[2]["Observação"][:1], "⚠")
e4 = sorted([x for x in ev if x["Lote"] == "L04"], key=lambda x: x["Data da pesagem"])
chk("Evol L04 individual agregada qtd", e4[0]["Quantidade de animais"], 2); chk("Evol L04 média 460", e4[0]["Peso médio atual (kg)"], 460)
d = rows("tblDesp"); chk("Despesa valor 0 rejeitada", d[4]["Aux conta"], 0)
chk("Despesa etapa Geral", d[2]["Etapa considerada"], "Geral")
med = rows("tblMed")
def st(i): return med[i]["Situação do tratamento"]
dias_iv = (dt.date(2026,12,13) - today).days
exp_iv = "Período concluído" if dias_iv <= 0 else ("Próximo do término" if dias_iv <= 3 else "Em andamento")
chk("Med Ivermectina situação", st(0), exp_iv)
chk("Med Ivermectina término", med[0]["Data prevista de término"], D(2026,12,13))
chk("Med Ivermectina decorridos", med[0]["Dias decorridos"], max(0, min((today - dt.date(2026,12,8)).days, 5)))
chk("Med Vermífugo concluído", st(1), "Período concluído")
chk("Med agendado", st(3), "Agendado" if today < dt.date(2026,12,20) else st(3))
e = rows("tblEst")
chk("Estoque Ivermectina", e[0]["Estoque atual"], 550); chk("Estoque Sal baixo", e[1]["Aux baixo"], 1)
chk("Ração Z vencida", e[3]["Aux vencido"], 1)
P = v["PAINEL PRINCIPAL"]
chk("Painel total", P["B7"].value, 68); chk("Painel machos", P["F7"].value, 42); chk("Painel fêmeas", P["J7"].value, 26)
RL = v["RELATÓRIOS"]
chk("Animais com pesagem", RL["H11"].value, 35); chk("Painel peso total", P["B12"].value, 13500); chk("Painel peso médio", P["N7"].value, 13500 / 35)
chk("Painel lotação sem dados", P["N12"].value, "Dados insuficientes"); chk("Animais/ha", RL["H15"].value, 68 / 106.48)
chk("Painel compras", P["B17"].value, 84000); chk("Painel despesas (inclui linha nova)", P["F17"].value, 8000)
chk("Painel receitas", P["J17"].value, 32000); chk("Painel resultado", P["N17"].value, 32000 - 8000 - 84000)
chk("Painel 1º alerta ativo", P["B22"].value, "Tratamentos perto do fim → MEDICAMENTOS"); chk("Painel tratamentos em andamento", P["F21"].value, 2)
cfg = v["CONFIGURAÇÕES"]
for r in range(16, 26):
    chk("Verificação: " + cfg.cell(r, 2).value, cfg.cell(r, 3).value, "✔ OK")
R = v["RELATÓRIOS"]
mes = {R.cell(r, 2).value.date().replace(day=1): r for r in range(59, 71)}
rmay = mes[dt.date(2026, 5, 1)]
chk("Rel rebanho fim maio (20+8+30+10+5+3)", R.cell(rmay, 3).value, 76)
rdez = mes[dt.date(2026, 12, 1)]
chk("Rel rebanho fim dez", R.cell(rdez, 3).value, 68)
chk("Rel peso médio maio", R.cell(rmay, 12).value, 200)
EV = v["EVOLUÇÃO DE PESO"]
chk("Histórico L03 linha 3 GMD", EV["I12"].value, 40 / 62)
C = v["RECRIA"]; E_ = v["ENGORDA"]; CR = v["CRIA"]
chk("RECRIA lista L05", C["B10"].value, "L05")
chk("ENGORDA lotes", sorted([E_.cell(r, 2).value for r in (10, 11)]), ["L03", "L04"])
chk("CRIA matrizes", CR["B9"].value, 18); chk("CRIA bezerros", CR["E9"].value, 7)
print("\nTOTAL DE FALHAS:", len(fails), fails)
