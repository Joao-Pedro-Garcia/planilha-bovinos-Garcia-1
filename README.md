# GESTÃO BOVINA GARCIA – Sistema de gestão de pecuária de corte (Excel)

Arquivo principal: **`GESTAO_BOVINA_GARCIA.xlsx`** (Microsoft Excel 2019 / Microsoft 365).
O arquivo é entregue **sem dados fictícios**: só os parâmetros da propriedade (25 alq. de área total e 22 alq. de pastagem) e as listas de seleção vêm preenchidos.

## Abas

| # | Aba | Função |
|---|-----|--------|
| 1 | PAINEL PRINCIPAL | Indicadores, alertas, animais por categoria/lote e 6 gráficos |
| 2 | CADASTRO DE LOTES | Cadastro dos lotes; quantidade atual, peso, GMD e custos calculados |
| 3 | REBANHO | Histórico de movimentações (nascimento, morte, transferência, ajustes, mudança de etapa) |
| 4 | COMPRAS DE ANIMAIS | Compras: somam automaticamente no lote de destino |
| 5 | PESAGENS | Pesagens coletivas (prioridade) e individuais |
| 6 | EVOLUÇÃO DE PESO | Peso anterior/atual, diferença, %, dias, GMD, arrobas, histórico por lote + gráfico |
| 7–9 | CRIA / RECRIA / ENGORDA | Lotes ativos em cada etapa, indicadores e custos |
| 10 | MEDICAMENTOS E TRATAMENTOS | Contador diário de cada tratamento (apenas acompanha o período informado) |
| 11 | DESPESAS | Despesas por categoria, mês, lote e etapa |
| 12 | RECEITAS | Vendas de animais (baixam o lote) e outras receitas |
| 13 | ESTOQUE | Produtos e entradas/saídas; alertas de mínimo e validade |
| 14 | RELATÓRIOS | Resumo por período, por categoria, por etapa e últimos 12 meses |
| 15 | CONFIGURAÇÕES | Áreas, fator do alqueire (4,84), kg/arroba (15), UA (450 kg), alertas, listas, verificação do sistema e guia |

## Regras que evitam contagem dupla

* Cada fato tem **um único lugar** de lançamento: compras → COMPRAS; vendas → RECEITAS; nascimentos/mortes/transferências/ajustes → REBANHO.
* Transferência é **uma linha** (lote origem → lote destino).
* *Quantidade inicial* do lote = animais que já estavam na fazenda. Lote formado por compra: quantidade inicial 0.
* Lançamentos incompletos ou inválidos ficam marcados "⚠ … – NÃO contabilizado" e não entram em nenhum total.
* Possíveis duplicidades são sinalizadas (e contadas no painel de alertas) para conferência.

## Regenerar / testar

```bash
python3 gerador/gerar_planilha.py GESTAO_BOVINA_GARCIA.xlsx
# lança os dados reais informados pelo proprietário (tratamento das novilhas):
python3 gerador/preencher_dados_iniciais.py GESTAO_BOVINA_GARCIA.xlsx
# teste: preenche uma CÓPIA com dados de teste, recalcula no LibreOffice e confere 82 resultados
python3 gerador/testar_planilha.py GESTAO_BOVINA_GARCIA.xlsx /tmp/teste.xlsx caminho/para/recalc.py
```

Fora do escopo desta versão (preparado para expansão futura): genética, genealogia, cruzamentos, cadastro individual detalhado e divisões por marcas/siglas (PP, JP, LC).
