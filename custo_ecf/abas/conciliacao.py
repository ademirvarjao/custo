from ..layout import *
from ..formatos import PERCENTUAL
from .comum import nova,somas

def gerar(wb,cfg,ctx):
    ws=nova(wb,'Conciliacao','Conciliação gerencial — inventário físico opcional')
    for i,slug in enumerate(ctx['slugs']):
        for s,seg in enumerate(SEGMENTOS):
            base=6+(i*3+s)*9;cm=nome_aba('Custo_Mensal',slug);es=nome_aba('Estoque',slug)
            labels=['Percentual de custo estimado','Custo realizado ajustado','Percentual realizado / sugestão','Estoque calculado','Inventário físico informado','Diferença de inventário em R$','Diferença de inventário em %']
            for j,label in enumerate(labels):
                r=base+j;ws.cell(r,1,f'{slug} / {seg} — {label}')
                for c in COL_MESES:
                    L=letra(c);liq=ref(cm,custo(s,'liquida'),c);dif=ref(es,estoque(s,'diferenca'),c)
                    f=[ref(cm,custo(s,'percentual'),c),f'{ref(cm,custo(s,"total"),c)}+{dif}',f'IF({liq}=0,0,{L}{base+1}/{liq})',ref(es,estoque(s,'final'),c),ref(es,estoque(s,'fisico'),c),dif,f'IF({L}{base+3}=0,0,{dif}/{L}{base+3})'][j]
                    ws.cell(r,c,'='+f)
                    if j in (0,2,6):ws.cell(r,c).number_format=PERCENTUAL
                somas(ws,r)
                if j in (0,2):
                    liq=ref(cm,custo(s,'liquida'),14);num=ref(cm,custo(s,'estimado'),14) if j==0 else f'N{base+1}'
                    ws.cell(r,14,f'=IF({liq}=0,0,{num}/{liq})');ws.cell(r,14).number_format=PERCENTUAL
                elif j in (3,4):ws.cell(r,14,f'=M{r}')
                elif j==6:ws.cell(r,14,f'=IF(N{base+3}=0,0,N{base+5}/N{base+3})');ws.cell(r,14).number_format=PERCENTUAL
