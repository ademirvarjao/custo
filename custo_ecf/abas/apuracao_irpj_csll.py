from ..layout import *
from .comum import nova,somas,periodo_soma,lalur,definir
LABELS=['Resultado antes dos tributos','Adições','Exclusões','Lucro ajustado','Saldo de prejuízo disponível','Compensação de prejuízo','Base de cálculo','Imposto normal','Adicional','Imposto bruto','Retenções do período','Crédito de retenções anterior','Incentivo dedutível limitado','Deduções disponíveis','Imposto a pagar','Crédito de retenções para próximo período','Prejuízo do período']
def meses(q):
    a=f'DATE(Ano,1+{q}*Meses_Trimestre,1)'; b=f'EOMONTH({a},Meses_Trimestre-1)'
    return f'MAX(0,(YEAR(MIN(Fim,{b}))-YEAR(MAX(Inicio,{a})))*12+MONTH(MIN(Fim,{b}))-MONTH(MAX(Inicio,{a}))+1)'
def retencoes(ctx,row,q):return '+'.join(periodo_soma(nome_aba('Entradas_DRE',s),row,q) for s in ctx['slugs'])
def gerar(wb,cfg,ctx):
    ws=nova(wb,'Apuracao_IRPJ_CSLL','Lucro real trimestral — apuração centralizada','tri')
    for off,trib in ((0,'IRPJ'),(20,'CSLL')):
        for key,label in zip(APUR,LABELS):
            r=APUR[key]+off;ws.cell(r,1,trib+' — '+label)
            for q in range(4):
                c=q+2;L=letra(c);R=lambda k:f'{L}{APUR[k]+off}';prev=letra(c-1);a=f'DATE(Ano,1+{q}*Meses_Trimestre,1)';b=f'EOMONTH({a},Meses_Trimestre-1)'
                f={'resultado':ref('DRE_Consolidado',DRE['resultado'],14+q),'adicoes':lalur(trib,'Adição',a,b),'exclusoes':lalur(trib,'Exclusão',a,b),'ajustado':f'{R("resultado")}+{R("adicoes")}-{R("exclusoes")}','saldo_prejuizo':('Saldo_PF' if off==0 else 'Saldo_BN') if q==0 else f'{prev}{APUR["saldo_prejuizo"]+off}+{prev}{APUR["prejuizo"]+off}-{prev}{APUR["compensacao"]+off}','compensacao':f'MIN(MAX(0,{R("ajustado")})*Limite_Compensacao,{R("saldo_prejuizo")})','base':f'MAX(0,{R("ajustado")}-{R("compensacao")})','normal':f'ROUND({R("base")}*Aliquota_{trib},Casas_Moeda)','adicional':f'ROUND(MAX(0,{R("base")}-Limite_Adicional*{meses(q)})*Aliquota_Adicional,Casas_Moeda)' if off==0 else '0','bruto':f'{R("normal")}+{R("adicional")}','retido':retencoes(ctx,32 if off==0 else 33,q),'saldo_retido':('Saldo_IRRF' if off==0 else 'Saldo_CSLL') if q==0 else f'{prev}{APUR["credito"]+off}','incentivo':f'MIN({retencoes(ctx,34,q)},{R("normal")}*Limite_Incentivo)' if off==0 else '0','deducao':f'{R("retido")}+{R("saldo_retido")}+{R("incentivo")}','pagar':f'MAX(0,{R("bruto")}-{R("deducao")})','credito':f'MAX(0,{R("retido")}+{R("saldo_retido")}-MAX(0,{R("bruto")}-{R("incentivo")}))','prejuizo':f'MAX(0,-{R("ajustado")})'}[key]
                ws.cell(r,c,f'=IF(Regime="Trimestral",{f},0)')
            ws.cell(r,6,f'=SUM(B{r}:E{r})')
            if key in ('saldo_prejuizo','saldo_retido'):ws.cell(r,6,f'=B{r}')
            if key=='credito':ws.cell(r,6,f'=E{r}')
    for r,label in ((45,'Lucro antes dos tributos'),(46,'IRPJ devido'),(47,'CSLL devida'),(48,'Lucro após tributos'),(49,'Alíquota efetiva sobre lucro ajustado IRPJ')):
        ws.cell(r,1,label)
        for c in range(2,7):
            L=letra(c); f={45:f'{L}6',46:f'{L}15',47:f'{L}35',48:f'{L}45-{L}46-{L}47',49:f'IF({L}9<=0,0,({L}46+{L}47)/{L}9)'}[r];ws.cell(r,c,'='+f)
    definir(wb,'Apuracao_Trimestral',ws.title,'$B$6:$F$49')
