from openpyxl.chart import BarChart, LineChart, Reference
from ..layout import *
from .comum import nova
from ..formatos import PERCENTUAL

def grafico(ws,titulo,minrow,maxrow,pos,tipo=LineChart,catsrow=4,mincol=2,maxcol=13):
    chart=tipo();chart.title=titulo;chart.height=8;chart.width=20
    for r in range(minrow,maxrow+1):chart.add_data(Reference(ws,min_col=1,max_col=maxcol,min_row=r,max_row=r),from_rows=True,titles_from_data=True)
    chart.set_categories(Reference(ws,min_col=mincol,max_col=maxcol,min_row=catsrow,max_row=catsrow));ws.add_chart(chart,pos)
def gerar(wb,cfg,ctx):
    ws=nova(wb,'Painel','Painel gerencial — '+cfg.empresa+(' — EXEMPLO' if ctx['exemplo'] else ''))
    ws['A3']='Situação geral';ws['B3']='=Resumo_Verificacoes'
    for r,label in enumerate(['Receita líquida','Custo total','Lucro bruto','Margem bruta','Estoque final','IRPJ devido do ano','CSLL devida do ano','Percentual de custo estimado','Percentual de custo realizado'],6):ws.cell(r,1,label)
    for c in COL_MESES:
        L=letra(c);forms={6:ref('DRE_Consolidado',DRE['liquida'],c),7:'+'.join(ref('DRE_Consolidado',DRE[k],c) for k in ('cpv','cmv','csp')),8:ref('DRE_Consolidado',DRE['lucro'],c),9:f'IF({L}6=0,0,{L}8/{L}6)',10:'+'.join(ref(nome_aba('Estoque',slug),estoque(s,'final'),c) for slug in ctx['slugs'] for s in range(3)),11:'0',12:'0',13:f'IF({L}6=0,0,{L}7/{L}6)',14:f'IF({L}6=0,0,({L}7+('+ '+'.join(ref(nome_aba('Estoque',slug),estoque(s,'diferenca'),c) for slug in ctx['slugs'] for s in range(3))+f'))/{L}6)'}
        for r,f in forms.items():ws.cell(r,c,'='+f)
    for r in range(6,15):ws.cell(r,14,f'=SUM(B{r}:M{r})')
    ws['N9']='=IF(N6=0,0,N8/N6)';ws['N10']='=M10';ws['N11']='=DRE_Consolidado!R23';ws['N12']='=DRE_Consolidado!R24';ws['N13']='=IF(N6=0,0,N7/N6)'
    dif='+'.join(ref(nome_aba('Estoque',slug),estoque(s,'diferenca'),14) for slug in ctx['slugs'] for s in range(3));ws['N14']=f'=IF(N6=0,0,(N7+({dif}))/N6)'
    for r in (9,13,14):
        for c in range(2,15):ws.cell(r,c).number_format=PERCENTUAL
    for s,seg in enumerate(SEGMENTOS):
        r=18+s;ws.cell(r,1,'Estoque — '+seg)
        for c in COL_MESES:ws.cell(r,c,'='+'+'.join(ref(nome_aba('Estoque',slug),estoque(s,'final'),c) for slug in ctx['slugs']))
    for q in range(4):ws.cell(24,q+2,'T'+str(q+1))
    for r,label in ((25,'IRPJ'),(26,'CSLL')):
        ws.cell(r,1,label)
        for q in range(4):ws.cell(r,q+2,'='+ref('DRE_Consolidado',DRE['irpj' if r==25 else 'csll'],14+q))
    grafico(ws,'Receita líquida × custo × lucro bruto',6,8,'A32',BarChart)
    grafico(ws,'Percentual estimado × realizado',13,14,'K32')
    grafico(ws,'Saldo dos estoques',18,20,'A48')
    grafico(ws,'IRPJ e CSLL por trimestre',25,26,'K48',BarChart,catsrow=24,maxcol=5)
    if len(ctx['slugs'])>1:
        for c,label in enumerate(['Estabelecimento','Receita líquida','Lucro bruto','Margem bruta','Estoque final','Participação no resultado'],1):ws.cell(65,c,label)
        for i,slug in enumerate(ctx['slugs']):
            r=66+i;ws.cell(r,1,slug);dre=nome_aba('DRE',slug)
            ws.cell(r,2,'='+ref(dre,DRE['liquida'],18));ws.cell(r,3,'='+ref(dre,DRE['lucro'],18));ws.cell(r,4,f'=IF(B{r}=0,0,C{r}/B{r})');ws.cell(r,5,'='+'+'.join(ref(nome_aba('Estoque',slug),estoque(s,'final'),14) for s in range(3)));ws.cell(r,6,f'=IF(DRE_Consolidado!R22=0,0,{ref(dre,DRE["resultado"],18)}/DRE_Consolidado!R22)')
            ws.cell(r,4).number_format=PERCENTUAL;ws.cell(r,6).number_format=PERCENTUAL
        chart=BarChart();chart.title='Comparativo por estabelecimento (antes das eliminações)';chart.grouping='clustered';chart.add_data(Reference(ws,min_col=2,max_col=3,min_row=65,max_row=65+len(ctx['slugs'])),titles_from_data=True);chart.set_categories(Reference(ws,min_col=1,min_row=66,max_row=65+len(ctx['slugs'])));ws.add_chart(chart,'H65')
