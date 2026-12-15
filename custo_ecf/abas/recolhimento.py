from ..layout import letra
from .comum import nova,definir
from ..formatos import entrada

def gerar(wb,cfg,ctx):
    ws=nova(wb,'Recolhimento','Recolhimento trimestral — confirmar códigos, cotas, juros e vencimentos','livre')
    heads=['Tributo','Trimestre','Imposto a pagar','Código DARF','Número de cotas','Vencimento cota 1','Principal por cota','Selic cota 2','Selic cota 3','Total com Selic','Vencimento cota 2','Vencimento cota 3']
    for c,v in enumerate(heads,1):ws.cell(5,c,v)
    for off,trib in ((0,'IRPJ'),(4,'CSLL')):
        for q in range(4):
            r=6+off+q;L=letra(q+2);ws.cell(r,1,trib);ws.cell(r,2,q+1)
            forms={3:f'IF(Regime="Trimestral",Apuracao_IRPJ_CSLL!{L}{20 if off==0 else 40},0)',4:f'DARF_{trib}',5:f'IF(Regime="Trimestral",IF(OR(C{r}<Minimo_Parcelar,Minimo_Cota<=0),1,MAX(1,MIN(Cotas,Meses_Trimestre,INT(C{r}/Minimo_Cota)))),0)',6:f'IF(Regime="Trimestral",WORKDAY(EOMONTH(DATE(Ano,B{r}*Meses_Trimestre,1),1)+1,-1,Feriados),0)',7:f'IF(E{r}=0,0,C{r}/E{r})',10:f'C{r}+IF(E{r}>1,G{r}*H{r},0)+IF(E{r}>Casas_Moeda,G{r}*I{r},0)',11:f'IF(E{r}>1,WORKDAY(EOMONTH(F{r},1)+1,-1,Feriados),0)',12:f'IF(E{r}>Casas_Moeda,WORKDAY(EOMONTH(F{r},Casas_Moeda)+1,-1,Feriados),0)'}
            for c,f in forms.items():ws.cell(r,c,'='+f)
            for col in ('H','I'):entrada(ws,f'{col}{r}',0,True)
            ws.cell(r,4).number_format='General'
            for c in (6,11,12):ws.cell(r,c).number_format='dd/mm/yyyy'
    definir(wb,'Entrada_Selic_Cotas',ws.title,'$H$6:$I$13');ctx['limpar'].append(('Entrada_Selic_Cotas','zero'))
    ws['A16']='Regime anual: estimativas não são parceladas. Consulte Apuracao_Estimativa_Mensal.'
