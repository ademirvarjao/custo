from openpyxl.worksheet.table import Table,TableStyleInfo
from ..formatos import entrada,lista
from .comum import nova,definir

def gerar(wb,cfg,ctx):
    ws=nova(wb,'Lancamentos_LALUR','Parte A — lançamentos de adição e exclusão','livre')
    for c,v in enumerate(['Data','Trimestre','Tributo','Tipo','Código / natureza','Conta contábil','Descrição','Valor'],1):ws.cell(5,c,v)
    for r in range(6,206):
        for c in (1,3,4,5,6,7,8): entrada(ws,f'{chr(64+c)}{r}',0 if c==8 else None,texto=c in (3,4,5,6,7),data=c==1)
        ws.cell(r,1).number_format='dd/mm/yyyy';ws.cell(r,2,f'=IF(ISNUMBER(A{r}),ROUNDUP(MONTH(A{r})/Meses_Trimestre,0),0)')
        lista(ws,f'C{r}',['IRPJ','CSLL','Ambos']);lista(ws,f'D{r}',['Adição','Exclusão'])
        lista(ws,f'E{r}',['Provisões','Multas','Brindes','Depreciação','JCP','Lucros e dividendos','Equivalência patrimonial','Ajuste a valor presente','Outros'])
    t=Table(displayName='TabelaLalur',ref='A5:H205');t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True);ws.add_table(t)
    for name,col in [('Data','A'),('Trimestre','B'),('Tributo','C'),('Tipo','D'),('Valor','H')]:definir(wb,'Lalur_'+name,ws.title,f'${col}$6:${col}$205')
    for faixa in ('A','C:G','H'):
        a,b=faixa.split(':') if ':' in faixa else (faixa,faixa); name='Entrada_Lalur_'+a
        definir(wb,name,ws.title,f'${a}$6:${b}$205');ctx['limpar'].append((name,'vazio'))
