from openpyxl.worksheet.table import Table,TableStyleInfo
from ..formatos import entrada,lista
from .comum import nova,definir

def gerar(wb,cfg,ctx):
    if len(ctx['slugs'])==1:return
    ws=nova(wb,'Transferencias','Transferências internas a custo contábil — sem margem interna','livre')
    for c,v in enumerate(['Data','Origem','Destino','Segmento','Valor','ICMS destacado','Origem válida','Destino válido','Distintos'],1):ws.cell(5,c,v)
    for r in range(6,206):
        for c in range(1,7): entrada(ws,f'{chr(64+c)}{r}',None if c<5 else 0,texto=c in (2,3,4),data=c==1)
        ws.cell(r,1).number_format='dd/mm/yyyy'
        lista(ws,f'D{r}',['Produtos','Mercadorias','Serviços'])
        for col in ('B','C'):
            from openpyxl.worksheet.datavalidation import DataValidation
            dv=DataValidation(type='list',formula1='Cadastro_Estabelecimentos',allow_blank=True); ws.add_data_validation(dv);dv.add(ws[f'{col}{r}'])
        ws.cell(r,7,f'=IF(E{r}=0,1,IF(COUNTIF(Cadastro_Estabelecimentos,B{r})=1,1,0))')
        ws.cell(r,8,f'=IF(E{r}=0,1,IF(COUNTIF(Cadastro_Estabelecimentos,C{r})=1,1,0))')
        ws.cell(r,9,f'=IF(E{r}=0,1,IF(B{r}<>C{r},1,0))')
    if ctx['exemplo']:
        from datetime import date
        valores=[date(cfg.ano,1,10),cfg.estabelecimentos[0].nome,cfg.estabelecimentos[1].nome,'Produtos',10000,0]
        for c,v in enumerate(valores,1):ws.cell(6,c,v)
    t=Table(displayName='TabelaTransferencias',ref='A5:I205');t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True);ws.add_table(t)
    for name,col in [('Data','A'),('Origem','B'),('Destino','C'),('Segmento','D'),('Valor','E'),('ICMS','F')]: definir(wb,'Transf_'+name,ws.title,f'${col}$6:${col}$205')
    definir(wb,'Entrada_Transferencias',ws.title,'$A$6:$F$205');ctx['limpar'].append(('Entrada_Transferencias','vazio'))
def soma(slug,s,c,lado):
    from ..layout import SEGMENTOS
    return f'SUMIFS(Transf_Valor,Transf_{lado},Est_{slug},Transf_Segmento,"{SEGMENTOS[s]}",Transf_Data,">="&DATE(Ano,{c-1},1),Transf_Data,"<="&EOMONTH(DATE(Ano,{c-1},1),0))'
