from ..layout import *
from ..formatos import entrada, bloco
from .comum import nova,definir
LABELS=['Receita bruta — produtos','Receita bruta — mercadorias','Receita bruta — serviços','Incentivo total','Cancelamentos — produtos','Cancelamentos — mercadorias','Cancelamentos — serviços','Impostos sobre faturamento','Percentual custo — produtos','Percentual custo — mercadorias','Percentual custo — serviços','Demais custos — produtos','Demais custos — mercadorias','Demais custos — serviços','Despesas com vendas','Despesas administrativas','Despesas de pessoal','Depreciação','Outras despesas gerais','Receitas financeiras','Despesas financeiras','Outras receitas operacionais','Ganhos de capital']
def gerar(wb,cfg,ctx):
    for slug in ctx['slugs']:
        ws=nova(wb,nome_aba('Entradas_DRE',slug),'Entradas DRE — '+slug+(' — EXEMPLO' if ctx['exemplo'] else ''))
        for (key,r),label in zip(ENT_DRE.items(),LABELS):
            ws.cell(r,1,label)
            for c in COL_MESES:
                val=0
                if key.startswith('pct_'): val=f'=Pct_{slug}_{r-ENT_DRE["pct_produtos"]}'
                if ctx['exemplo']:
                    val=.60 if key.startswith('pct_') else (50000 if key.startswith('receita_') else 500 if key in ('vendas','administrativas','pessoal') else 0)
                entrada(ws,f'{letra(c)}{r}',val,percentual=key.startswith('pct_'))
            if not key.startswith('pct_'): ws.cell(r,14,f'=SUM(B{r}:M{r})')
        definir(wb,f'Entrada_DRE_{slug}',ws.title,'$B$6:$M$28'); ctx['limpar'].append((f'Entrada_DRE_{slug}','zero'))
        # Tributos retidos, incentivos e pagamentos: entradas mensais, centralizados depois.
        for r,label in enumerate(['IRRF','CSLL retida','Incentivo dedutível IRPJ','Estimativa IRPJ efetivamente paga','Estimativa CSLL efetivamente paga','CBS opcional — informativo','IBS opcional — informativo'],32):
            ws.cell(r,1,label)
            for c in COL_MESES: entrada(ws,f'{letra(c)}{r}')
        ws.row_dimensions[37].hidden=True; ws.row_dimensions[38].hidden=True
        definir(wb,f'Entrada_Retencoes_{slug}',ws.title,'$B$32:$M$38'); ctx['limpar'].append((f'Entrada_Retencoes_{slug}','zero'))

