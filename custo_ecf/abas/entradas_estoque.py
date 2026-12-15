from ..layout import *
from ..formatos import entrada
from .comum import nova,definir
LABELS=['Entradas / compras / produção','Crédito PIS','Crédito Cofins','Crédito ICMS','Crédito IPI','Devolução de compras','ICMS sobre devolução','Reentrada por devolução de vendas','Ajuste de inventário (+/-)','Inventário físico (opcional)']
def gerar(wb,cfg,ctx):
    for slug in ctx['slugs']:
        ws=nova(wb,nome_aba('Entradas_Estoque',slug),'Entradas de estoque — '+slug+(' — EXEMPLO' if ctx['exemplo'] else ''))
        for s,seg in enumerate(SEGMENTOS):
            for campo,label in zip(ENT_EST,LABELS):
                r=entrada_estoque(s,campo); ws.cell(r,1,f'{seg} — {label}')
                for c in COL_MESES: entrada(ws,f'{letra(c)}{r}',None if campo=='fisico' else 30000 if ctx['exemplo'] and campo=='entradas' else 0,negativo=campo=='ajuste')
            definir(wb,f'Entrada_Estoque_{slug}_{s}',ws.title,f'$B${entrada_estoque(s,"entradas")}:$M${entrada_estoque(s,"ajuste")}');ctx['limpar'].append((f'Entrada_Estoque_{slug}_{s}','zero'))
            definir(wb,f'Entrada_Fisico_{slug}_{s}',ws.title,f'$B${entrada_estoque(s,"fisico")}:$M${entrada_estoque(s,"fisico")}');ctx['limpar'].append((f'Entrada_Fisico_{slug}_{s}','vazio'))
