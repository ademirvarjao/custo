from ..layout import *
from .comum import nova,lalur,somas,definir

def gerar(wb,cfg,ctx):
    ws=nova(wb,'Apuracao_Estimativa_Mensal','Estimativa mensal e ajuste anual — apuração centralizada')
    if cfg.regime=='Trimestral':ws.sheet_state='hidden'
    labels=['Base estimada IRPJ','Base estimada CSLL','IRPJ pela receita — bruto','CSLL pela receita — bruta','IRRF no mês','CSLL retida no mês','Incentivo dedutível limitado','IRPJ pela receita — líquido','CSLL pela receita — líquida','', 'Resultado acumulado','Lucro ajustado IRPJ acumulado','Lucro ajustado CSLL acumulado','Compensação IRPJ acumulada','Compensação CSLL acumulada','IRPJ devido acumulado — líquido de IRRF e incentivo','CSLL devida acumulada — líquida de retenção','Estimativas IRPJ pagas antes deste mês','Estimativas CSLL pagas antes deste mês','Diferença IRPJ acumulada a recolher','Diferença CSLL acumulada a recolher','IRPJ adotado no mês','CSLL adotada no mês','Crédito IRRF transportado','Crédito CSLL transportado','Vencimento']
    for r,label in enumerate(labels,6):ws.cell(r,1,label)
    for c in COL_MESES:
        L=letra(c); prev=letra(c-1);a=f'DATE(Ano,{c-1},1)';b=f'EOMONTH({a},0)'
        def soma_ent(row,inicio=c,fim=c):return '+'.join(f"SUM('{nome_aba('Entradas_DRE',s)}'!{letra(inicio)}{row}:{letra(fim)}{row})" for s in ctx['slugs'])
        def base(trib):
            parts=[]
            for s in range(3):
                rb=soma_ent(6+s);can=soma_ent(10+s)
                parts.append(f'(({rb})-IF(Base_Estimativa="Bruta",0,({can})))*Presuncao_{trib}_{s}')
            # Incentivo segue a natureza parametrizada da receita bruta; proporção por atividade.
            for slug in ctx['slugs']:
                for s in range(3):parts.append(f'IF(Incentivo_Bruta="Sim",{ref(nome_aba("Custo_Mensal",slug),custo(s,"incentivo"),c)}*Presuncao_{trib}_{s},0)')
            for k in ('receita_financeira','outras_receitas','ganhos_capital'):parts.append(ref('DRE_Consolidado',DRE[k],c))
            return 'MAX(0,'+'+'.join(parts)+')'
        def acum(trib):return f'SUM(DRE_Consolidado!B{DRE["resultado"]}:{L}{DRE["resultado"]})+{lalur(trib,"Adição","Inicio",b)}-{lalur(trib,"Exclusão","Inicio",b)}'
        credito_irpj='Saldo_IRRF' if c==2 else f'{prev}29';credito_csll='Saldo_CSLL' if c==2 else f'{prev}30'
        ir_normal=f'ROUND({L}6*Aliquota_IRPJ,Casas_Moeda)'
        formulas={6:base('IRPJ'),7:base('CSLL'),8:f'{ir_normal}+ROUND(MAX(0,{L}6-Limite_Adicional)*Aliquota_Adicional,Casas_Moeda)',9:f'ROUND({L}7*Aliquota_CSLL,Casas_Moeda)',10:soma_ent(32),11:soma_ent(33),12:f'MIN(({soma_ent(34)}),{ir_normal}*Limite_Incentivo)',13:f'MAX(0,{L}8-{L}10-({credito_irpj})-{L}12)',14:f'MAX(0,{L}9-{L}11-({credito_csll}))',16:f'SUM(DRE_Consolidado!B22:{L}22)',17:acum('IRPJ'),18:acum('CSLL'),19:f'MIN(MAX(0,{L}17)*Limite_Compensacao,Saldo_PF)',20:f'MIN(MAX(0,{L}18)*Limite_Compensacao,Saldo_BN)',23:'0' if c==2 else soma_ent(35,2,c-1),24:'0' if c==2 else soma_ent(36,2,c-1),25:f'MAX(0,{L}21-{L}23)',26:f'MAX(0,{L}22-{L}24)',27:f'IF(Suspensao="Sim",MIN({L}13,{L}25),{L}13)',28:f'IF(Suspensao="Sim",MIN({L}14,{L}26),{L}14)',29:f'MAX(0,{L}10+({credito_irpj})-MAX(0,{L}8-{L}12))',30:f'MAX(0,{L}11+({credito_csll})-{L}9)',31:f'WORKDAY(EOMONTH({a},1)+1,-1,Feriados)'}
        nmes=f'MAX(0,MONTH({a})-MONTH(Inicio)+1)'
        tax=f'ROUND(MAX(0,{L}17-{L}19)*Aliquota_IRPJ,Casas_Moeda)+ROUND(MAX(0,{L}17-{L}19-Limite_Adicional*{nmes})*Aliquota_Adicional,Casas_Moeda)'
        formulas[21]=f'MAX(0,{tax}-({soma_ent(32,2,c)})-Saldo_IRRF-MIN(({soma_ent(34,2,c)}),ROUND(MAX(0,{L}17-{L}19)*Aliquota_IRPJ,Casas_Moeda)*Limite_Incentivo))'
        formulas[22]=f'MAX(0,ROUND(MAX(0,{L}18-{L}20)*Aliquota_CSLL,Casas_Moeda)-({soma_ent(33,2,c)})-Saldo_CSLL)'
        for r,f in formulas.items():ws.cell(r,c,f'=IF(Regime="Trimestral",0,{f})')
        ws.cell(31,c).number_format='dd/mm/yyyy'
    for r in range(6,32):
        if r!=15:somas(ws,r)
        if r in (16,17,18,19,20,21,22,23,24,25,26,29,30,31):ws.cell(r,14,f'=M{r}')
    annual={34:'Ajuste anual em 31 de dezembro',35:'Resultado antes dos tributos',36:'Adições IRPJ',37:'Exclusões IRPJ',38:'Lucro ajustado IRPJ',39:'Compensação IRPJ',40:'Base IRPJ',41:'Adições CSLL',42:'Exclusões CSLL',43:'Lucro ajustado CSLL',44:'Compensação CSLL',45:'Base CSLL',46:'IRRF e crédito inicial',47:'CSLL retida e crédito inicial',48:'IRPJ devido anual bruto',49:'CSLL devida anual bruta',50:'Estimativas IRPJ efetivamente pagas',51:'Estimativas CSLL efetivamente pagas',52:'Incentivo IRPJ dedutível anual',53:'Saldo IRPJ a pagar com Selic',54:'Saldo CSLL a pagar com Selic',55:'Saldo IRPJ a compensar / restituir',56:'Saldo CSLL a compensar / restituir',57:'Vencimento do ajuste anual',58:'Prejuízo fiscal do ano',59:'Base negativa do ano'}
    def entradas(row):return '+'.join(f"SUM('{nome_aba('Entradas_DRE',s)}'!B{row}:M{row})" for s in ctx['slugs'])
    forms={35:'DRE_Consolidado!R22',36:lalur('IRPJ','Adição','Inicio','Fim'),37:lalur('IRPJ','Exclusão','Inicio','Fim'),38:'N35+N36-N37',39:'MIN(MAX(0,N38)*Limite_Compensacao,Saldo_PF)',40:'MAX(0,N38-N39)',41:lalur('CSLL','Adição','Inicio','Fim'),42:lalur('CSLL','Exclusão','Inicio','Fim'),43:'N35+N41-N42',44:'MIN(MAX(0,N43)*Limite_Compensacao,Saldo_BN)',45:'MAX(0,N43-N44)',46:entradas(32)+'+Saldo_IRRF',47:entradas(33)+'+Saldo_CSLL',48:'ROUND(N40*Aliquota_IRPJ,Casas_Moeda)+ROUND(MAX(0,N40-Limite_Adicional*(MONTH(Fim)-MONTH(Inicio)+1))*Aliquota_Adicional,Casas_Moeda)',49:'ROUND(N45*Aliquota_CSLL,Casas_Moeda)',50:entradas(35),51:entradas(36),52:f'MIN(({entradas(34)}),ROUND(N40*Aliquota_IRPJ,Casas_Moeda)*Limite_Incentivo)',53:'MAX(0,N48-N46-N50-N52)*(1+Selic_Ajuste)',54:'MAX(0,N49-N47-N51)*(1+Selic_Ajuste)',55:'MAX(0,N46+N50+N52-N48)',56:'MAX(0,N47+N51-N49)',57:'WORKDAY(EOMONTH(DATE(Ano+1,Mes_Ajuste,1),0)+1,-1,Feriados)',58:'MAX(0,-N38)',59:'MAX(0,-N43)'}
    for r,label in annual.items():
        ws.cell(r,1,label)
        if r in forms:ws.cell(r,14,f'=IF(Regime="Trimestral",0,{forms[r]})')
    ws['N57'].number_format='dd/mm/yyyy';definir(wb,'Estimativa_Mensal',ws.title,'$B$6:$N$59')
    ws['A61']='Pagamentos anteriores são valores efetivamente pagos nas Entradas_DRE, não estimativas calculadas.'
    ws['A62']='DARF IRPJ estimativa';ws['N62']='=DARF_Estimativa_IRPJ';ws['A63']='DARF CSLL estimativa';ws['N63']='=DARF_Estimativa_CSLL'
