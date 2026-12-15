from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L
from ..layout import MESES, ref
from ..formatos import bloco

def definir(wb,nome,aba,faixa): wb.defined_names.add(DefinedName(nome,attr_text=f"'{aba}'!{faixa}"))
def nova(wb,nome,titulo,periodos='mes'):
    ws=wb.create_sheet(nome); bloco(ws,1,titulo,18 if periodos=='dre' else 14)
    labels=list(MESES)+(['T1','T2','T3','T4','Ano'] if periodos=='dre' else ['Ano'])
    if periodos=='tri': labels=['T1','T2','T3','T4','Ano']
    if periodos!='livre':
        for c,v in enumerate(labels,2): ws.cell(4,c,v)
    return ws

def somas(ws,linha,dre=False,percentual=None):
    if dre:
        for q in range(4):
            a=2+q*3; ws.cell(linha,14+q,f'=SUM({L(a)}{linha}:{L(a+2)}{linha})')
        ws.cell(linha,18,f'=SUM(B{linha}:M{linha})')
    else: ws.cell(linha,14,f'=SUM(B{linha}:M{linha})')
def mensal_data(c): return f'DATE(Ano,{c-1},1)'
def fim_mes(c): return f'EOMONTH({mensal_data(c)},0)'
def periodo_soma(aba,linha,q):
    a=2+q*3; return f"SUM('{aba}'!{L(a)}{linha}:{L(a+2)}{linha})"
def lalur(tributo,tipo,inicio,fim):
    # SUMIFS explícito para evitar critérios OR matriciais.
    def s(t): return f'SUMIFS(Lalur_Valor,Lalur_Tributo,"{t}",Lalur_Tipo,"{tipo}",Lalur_Data,">="&{inicio},Lalur_Data,"<="&{fim})'
    return f'({s(tributo)}+{s("Ambos")})'
