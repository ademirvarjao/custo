from ..layout import *
from ..formatos import PERCENTUAL
from .comum import nova,definir,somas

def gerar(wb,cfg,ctx):
    for slug in ctx['slugs']:
        ws=nova(wb,nome_aba('Custo_Mensal',slug),'Custo por margem — '+slug); ent=nome_aba('Entradas_DRE',slug)
        for s,seg in enumerate(SEGMENTOS):
            for campo,off in CUSTO.items():
                r=custo(s,campo);ws.cell(r,1,f'{seg} — {campo}')
                for c in COL_MESES:
                    L=letra(c); R=lambda k:f'{L}{custo(s,k)}'; E=lambda r:ref(ent,r,c)
                    brutas=[E(6+i) for i in range(3)]; base=brutas[s]; denom='+'.join(brutas)
                    def rateio(nome,total,param_col):
                        propor=f'IF(({denom})=0,0,{base}/({denom}))'
                        informado=f"IF(SUM(Parametros!{param_col}49:{param_col}51)=0,0,Parametros!{param_col}{49+s}/SUM(Parametros!{param_col}49:{param_col}51))"
                        return f'{total}*IF({nome}="Igual",1/COUNTA(Parametros!A49:A51),IF({nome}="Informado",{informado},{propor}))'
                    formulas={'bruta':base,'incentivo':rateio('Rateio_Incentivo',E(9),'D'),'cancelamentos':E(10+s),'impostos':rateio('Rateio_Impostos',f'({E(13)}+{ref(nome_aba("Reforma_Consumo",slug),30,c)})','E'),'liquida':f'{R("bruta")}+IF(Incentivo_Bruta="Sim",{R("incentivo")},0)-{R("cancelamentos")}-{R("impostos")}','percentual':E(14+s),'estimado':f'{R("liquida")}*{R("percentual")}','demais':E(17+s),'baixa':f'MAX(0,{R("estimado")}-{R("demais")})','total':f'{R("baixa")}+{R("demais")}','lucro':f'{R("liquida")}-{R("total")}','margem':f'IF({R("liquida")}=0,0,{R("lucro")}/{R("liquida")})','piso':f'IF({R("estimado")}<{R("demais")},1,0)'}
                    # Incentivo pode ficar fora da receita bruta apresentada, mas integra o resultado.
                    ws.cell(r,c,'='+formulas[campo])
                    if campo in ('percentual','margem'):ws.cell(r,c).number_format=PERCENTUAL
                somas(ws,r)
                if campo in ('percentual','margem'):
                    num=custo(s,'estimado' if campo=='percentual' else 'lucro'); den=custo(s,'liquida');ws.cell(r,14,f'=IF(N{den}=0,0,N{num}/N{den})');ws.cell(r,14).number_format=PERCENTUAL
        definir(wb,f'Custo_{slug}',ws.title,'$B$6:$N$48')
