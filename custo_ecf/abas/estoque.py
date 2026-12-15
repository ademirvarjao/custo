from ..layout import *
from .comum import nova,definir,somas
from .transferencias import soma

def gerar(wb,cfg,ctx):
    for slug in ctx['slugs']:
        ws=nova(wb,nome_aba('Estoque',slug),'Movimentação dos estoques — '+slug); ent=nome_aba('Entradas_Estoque',slug)
        for s,seg in enumerate(SEGMENTOS):
            for campo in ESTOQUE:
                r=estoque(s,campo);ws.cell(r,1,f'{seg} — {campo}')
                for c in COL_MESES:
                    L=letra(c);R=lambda k:f'{L}{estoque(s,k)}'
                    if campo=='inicial': f=f'Inicial_{slug}_{s}' if c==2 else f'{letra(c-1)}{estoque(s,"final")}'
                    elif campo=='baixa': f=ref(nome_aba('Custo_Mensal',slug),custo(s,'baixa'),c)
                    elif campo in ('transferencia_saida','transferencia_entrada'):f=soma(slug,s,c,'Origem' if campo.endswith('saida') else 'Destino') if len(ctx['slugs'])>1 else '0'
                    elif campo=='final': f=f'{R("inicial")}+{R("entradas")}-{R("baixa")}-{R("pis")}-{R("cofins")}-{R("icms")}-{R("ipi")}-{R("devolucao")}+{R("icms_devolucao")}+{R("reentrada")}+{R("ajuste")}-{R("transferencia_saida")}+{R("transferencia_entrada")}'
                    elif campo=='diferenca':
                        fis=ref(ent,entrada_estoque(s,'fisico'),c);f=f'IF(ISNUMBER({fis}),{R("final")}-{fis},0)'
                    else:f=ref(ent,entrada_estoque(s,campo),c)
                    if campo=='final':
                        from ..reforma import calculo
                        for t in ('CBS','IBS'):f+='-'+ref(nome_aba('Reforma_Consumo',slug),calculo(t,('estoque_produtos','estoque_mercadorias','estoque_servicos')[s]),c)
                    ws.cell(r,c,'='+f)
                somas(ws,r)
                if campo=='inicial':ws.cell(r,14,f'=B{r}')
                if campo in ('final','fisico'):ws.cell(r,14,f'=M{r}')
        definir(wb,f'Estoque_{slug}',ws.title,'$B$6:$N$55')

        for s in range(3):
            for i,t in enumerate(('CBS','IBS')):
                r=60+s*2+i;ws.cell(r,1,f'{SEGMENTOS[s]} — crédito {t} deduzido do estoque')
                from ..reforma import calculo
                for c in COL_MESES:ws.cell(r,c,'='+ref(nome_aba('Reforma_Consumo',slug),calculo(t,('estoque_produtos','estoque_mercadorias','estoque_servicos')[s]),c))
                somas(ws,r)
