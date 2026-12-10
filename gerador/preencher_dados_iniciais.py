# -*- coding: utf-8 -*-
"""Lança na planilha gerada SOMENTE os dados reais informados pelo proprietário.
Nada aqui é dado de demonstração. Uso: python preencher_dados_iniciais.py ARQUIVO.xlsx"""
import sys, datetime as dt
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

ARQ = sys.argv[1]
wb = load_workbook(ARQ)

def put(tbl, rows):
    for ws in wb.worksheets:
        if tbl in ws.tables:
            c1, r1, c2, _ = range_boundaries(ws.tables[tbl].ref)
            hdr = {ws.cell(r1, c).value: c for c in range(c1, c2 + 1)}
            for i, row in enumerate(rows):
                for k, v in row.items():
                    ws.cell(r1 + 1 + i, hdr[k], v)
            return
    raise KeyError(tbl)

# Dados da propriedade (25 alq total, 22 alq pastagem, fator 4,84) já são o padrão
# de CONFIGURAÇÕES; conferidos aqui para não haver divergência.
cfg = wb["CONFIGURAÇÕES"]
assert cfg["C5"].value == "GESTÃO BOVINA GARCIA" and cfg["C6"].value == 25 and cfg["C7"].value == 22 and cfg["C8"].value == 4.84

# Tratamento das novilhas (informado pelo proprietário em 10/12/2026)
put("tblMed", [{
    "Nome do produto": "Não informado",
    "Princípio ativo": "Não informado",
    "Lote ou grupo tratado": "Novilhas",
    "Data da aplicação": dt.datetime(2026, 10, 15),
    "Duração informada (dias)": 119,
    "Responsável": "Não informado",
    "Observações": "Tratamento informado pelo proprietário. Data da aplicação APROXIMADA – corrija se souber a data exata.",
}])
wb.save(ARQ)
print("Dados iniciais lançados em", ARQ)
