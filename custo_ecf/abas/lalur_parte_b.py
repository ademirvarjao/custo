from ..layout import *
from .comum import nova,definir
from ..formatos import entrada

def gerar(wb,cfg,ctx):
    ws=nova(wb,'LALUR_Parte_B','Parte B — prejuízo fiscal e base negativa','tri')
    for base,off,saldo,label in ((6,0,'Saldo_PF','Prejuízo fiscal IRPJ'),(12,20,'Saldo_BN','Base negativa CSLL')):
        for j,campo in enumerate(('Saldo inicial','Prejuízo do período','Compensação','Saldo final')):
            r=base+j;ws.cell(r,1,f'{label} — {campo}')
            for q in range(4):
                c=2+q;L=letra(c);prev=letra(c-1)
                tri={0:f'Apuracao_IRPJ_CSLL!{L}{10+off}',1:f'Apuracao_IRPJ_CSLL!{L}{22+off}',2:f'Apuracao_IRPJ_CSLL!{L}{11+off}',3:f'MAX(0,{L}{base}+{L}{base+1}-{L}{base+2})'}[j]
                anual={0:saldo if q==0 else f'{prev}{base+3}',1:f'Apuracao_Estimativa_Mensal!N{58 if off==0 else 59}' if q==3 else '0',2:f'Apuracao_Estimativa_Mensal!N{39 if off==0 else 44}' if q==3 else '0',3:f'MAX(0,{L}{base}+{L}{base+1}-{L}{base+2})'}[j]
                ws.cell(r,c,f'=IF(Regime="Trimestral",{tri},{anual})')
            ws.cell(r,6,f'=B{r}' if j==0 else f'=E{r}' if j==3 else f'=SUM(B{r}:E{r})')
    ws['A20']='Outros controles da Parte B (descrição e valor)'
    for r in range(22,42):entrada(ws,f'A{r}',None,texto=True);entrada(ws,f'B{r}',0,negativo=True)
    definir(wb,'Entrada_Parte_B',ws.title,'$A$22:$B$41');ctx['limpar'].append(('Entrada_Parte_B','vazio'))
