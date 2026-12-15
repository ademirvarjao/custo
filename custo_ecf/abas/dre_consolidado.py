from ..layout import *
from .comum import nova,somas,definir
from .dre import LABELS

def gerar(wb,cfg,ctx):
    ws=nova(wb,'DRE_Consolidado','DRE consolidada da pessoa jurídica — eliminações internas','dre')
    for (key,r),label in zip(DRE.items(),LABELS):
        ws.cell(r,1,label)
        for c in COL_MESES:
            f='+'.join(ref(nome_aba('DRE',s),r,c) for s in ctx['slugs'])
            if len(ctx['slugs'])>1 and key in ('bruta','liquida','cpv','cmv','csp'):
                segments=range(3) if key in ('bruta','liquida') else [('cpv','cmv','csp').index(key)]
                for s in segments:
                    f+=f'-SUMIFS(Transf_Valor,Transf_Segmento,"{SEGMENTOS[s]}",Transf_Data,">="&DATE(Ano,{c-1},1),Transf_Data,"<="&EOMONTH(DATE(Ano,{c-1},1),0))'
            if key=='rateio':f='0'
            ws.cell(r,c,'='+f)
        somas(ws,r,True)
        if key in ('irpj','csll'):
            for q in range(4):ws.cell(r,14+q,f'=IF(Regime="Trimestral",{ref("Apuracao_IRPJ_CSLL",15 if key=="irpj" else 35,2+q)},0)')
            ws.cell(r,18,f'=IF(Regime="Trimestral",SUM(N{r}:Q{r}),{ref("Apuracao_Estimativa_Mensal",48 if key=="irpj" else 49,14)})')
        if key=='liquido':
            for c in range(14,19):ws.cell(r,c,f'={letra(c)}{DRE["resultado"]}-{letra(c)}{DRE["irpj"]}-{letra(c)}{DRE["csll"]}')
    definir(wb,'Resultado_Consolidado',ws.title,'$B$22:$R$22')
