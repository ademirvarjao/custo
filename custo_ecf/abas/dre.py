from ..layout import *
from .comum import nova,somas
from .transferencias import soma
LABELS=['Receita bruta','(-) Cancelamentos','(-) Impostos sobre faturamento','Receita líquida','(-) CPV','(-) CMV','(-) CSP','Lucro bruto','(-) Despesas com vendas','(-) Despesas administrativas','(-) Despesas de pessoal','(-) Depreciação','(-) Outras despesas gerais','(+) Receitas financeiras','(+) Outras receitas e incentivos fora da receita bruta','(-) Despesas financeiras','Resultado antes de IRPJ/CSLL','(-) IRPJ centralizado','(-) CSLL centralizada','Lucro líquido','(+) Ganhos de capital','(-) Rateio gerencial da matriz']
def gerar(wb,cfg,ctx):
    for i,slug in enumerate(ctx['slugs']):
        ws=nova(wb,nome_aba('DRE',slug),'DRE gerencial — '+slug,'dre')
        ent=nome_aba('Entradas_DRE',slug);cm=nome_aba('Custo_Mensal',slug)
        for (key,r),label in zip(DRE.items(),LABELS):
            ws.cell(r,1,label)
            for c in COL_MESES:
                L=letra(c);R=lambda k:f'{L}{DRE[k]}'
                def segmentos(k):return '+'.join(ref(cm,custo(s,k),c) for s in range(3))
                transf='+'.join(soma(slug,s,c,'Origem') for s in range(3)) if len(ctx['slugs'])>1 else '0'
                if key=='bruta':f=f'{segmentos("bruta")}+IF(Incentivo_Bruta="Sim",{segmentos("incentivo")},0)+({transf})'
                elif key in ('cancelamentos','impostos'): f=segmentos(key)
                elif key=='liquida':f=f'{R("bruta")}-{R("cancelamentos")}-{R("impostos")}'
                elif key in ('cpv','cmv','csp'):
                    s=('cpv','cmv','csp').index(key);f=ref(cm,custo(s,'total'),c)
                    if len(ctx['slugs'])>1:f+='+'+soma(slug,s,c,'Origem')
                elif key=='lucro':f=f'{R("liquida")}-{R("cpv")}-{R("cmv")}-{R("csp")}'
                elif key=='resultado':f=f'{R("lucro")}-{R("vendas")}-{R("administrativas")}-{R("pessoal")}-{R("depreciacao")}-{R("outras_despesas")}+{R("receita_financeira")}+{R("outras_receitas")}-{R("despesa_financeira")}+{R("ganhos_capital")}-{R("rateio")}'
                elif key=='liquido':f=f'{R("resultado")}-{R("irpj")}-{R("csll")}'
                elif key=='rateio':f=ref('Rateio_Matriz',8+i,c) if len(ctx['slugs'])>1 else '0'
                elif key in ('irpj','csll'):f='0'
                else:
                    f=ref(ent,ENT_DRE[key],c)
                    if key=='outras_receitas':f+=f'+IF(Incentivo_Bruta="Sim",0,{ref(ent,ENT_DRE["incentivo"],c)})'
                ws.cell(r,c,'='+f)
            somas(ws,r,True)
            if key in ('irpj','csll') and len(ctx['slugs'])==1:
                for q in range(4):ws.cell(r,14+q,f'=IF(Regime="Trimestral",{ref("Apuracao_IRPJ_CSLL",15 if key=="irpj" else 35,2+q)},0)')
                ws.cell(r,18,f'=SUM(N{r}:Q{r})+IF(Regime="Trimestral",0,{ref("Apuracao_Estimativa_Mensal",48 if key=="irpj" else 49,14)})')
            if key=='liquido':
                for c in range(14,19): ws.cell(r,c,f'={letra(c)}{DRE["resultado"]}-{letra(c)}{DRE["irpj"]}-{letra(c)}{DRE["csll"]}')
