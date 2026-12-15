from ..layout import *
from .comum import nova,somas
from ..formatos import entrada

def gerar(wb,cfg,ctx):
    if len(ctx['slugs'])==1:return
    ws=nova(wb,'Rateio_Matriz','Rateio gerencial — transferência de despesas já incluídas na matriz')
    ws['A6']='Despesa central a redistribuir (já na DRE da matriz)'
    for c in COL_MESES: entrada(ws,f'{letra(c)}6',250 if ctx['exemplo'] else 0)
    from .comum import definir
    definir(wb,'Entrada_Rateio',ws.title,'$B$6:$M$6');ctx['limpar'].append(('Entrada_Rateio','zero'))
    for i,slug in enumerate(ctx['slugs']):
        r=8+i;ws.cell(r,1,slug)
        for c in COL_MESES:
            L=letra(c)
            if i==0:f=f'-SUM({L}9:{L}{7+len(ctx["slugs"])})'
            else:
                def peso(s):
                    dre=nome_aba('DRE',s);row=ctx['est_rows'][s]
                    custo='+'.join(ref(dre,DRE[k],c) for k in ('cpv','cmv','csp'))
                    return f'IF(Rateio_Central="Fixo",Parametros!K{row},IF(Rateio_Central="Custo",MAX(0,{custo}),MAX(0,{ref(dre,DRE["liquida"],c)})))'
                den='+'.join(peso(s) for s in ctx['slugs'][1:]);f=f'IF(({den})=0,0,{L}6*{peso(slug)}/({den}))'
            ws.cell(r,c,'='+f)
        somas(ws,r)
