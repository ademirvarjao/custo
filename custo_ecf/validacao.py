"""Compara caches recalculados com motor independente; não interpreta fórmulas Excel."""
from . import motor
from .layout import *
from .cli import valor_nome

def comparar(wb):
    erros=[]
    def n(ws,r,c):
        v=wb[ws].cell(r,c).value
        if v is None:return 0.
        if not isinstance(v,(float,int)):
            erros.append(f'{ws}!{letra(c)}{r}: esperado número, obtido {v!r}');return 0.
        return float(v)
    def param(nome):return valor_nome(wb,nome)
    def check(ws,r,c,esperado):
        v=wb[ws].cell(r,c).value
        if not isinstance(v,(float,int)) or abs(v-esperado)>.010001:erros.append(f'{ws}!{letra(c)}{r}: planilha={v!r}; motor={esperado:.6f}')
    slugs=[s[len('Entradas_DRE_'):] for s in wb.sheetnames if s.startswith('Entradas_DRE_')]
    totais=[dict(bruta=0,cancelamentos=0,impostos=0,liquida=0,cpv=0,cmv=0,csp=0,lucro=0,resultado=0,receita_financeira=0,outras_receitas=0,ganhos_capital=0) for _ in range(12)]
    receitas=[[0.,0.,0.] for _ in range(12)];inc_receitas=[[0.,0.,0.] for _ in range(12)]
    ret=[[0.]*12 for _ in range(5)]
    transf=[]
    if 'Transferencias' in wb:
        for row in wb['Transferencias'].iter_rows(min_row=6,max_row=205,values_only=True):
            if row[0] and hasattr(row[0],'year') and row[0].year==param('Ano'):transf.append(row)
    from .reforma import entrada as re,calculo as rc,apurar_consumo
    integrado=('Reforma_Ativa' in wb.defined_names and param('Reforma_Ativa')==1)
    for slug in slugs:
        er='Entradas_Reforma_'+slug; cr='Reforma_Consumo_'+slug
        if er in wb:
            for trib in ('CBS','IBS'):
                anterior=param(f'Reforma_Inicial_{trib}_{slug}') or 0
                for col in COL_MESES:
                    e=lambda campo:n(er,re(trib,campo),col)
                    informado=wb[er].cell(re(trib,'debito_informado'),col).value
                    debito=motor.moeda(max(0,(e('base')*e('aliquota') if informado is None else informado)+e('adicao')-e('reducao')))
                    calc=apurar_consumo(debito,e('credito'),e('estorno'),anterior,e('pago'))
                    check(cr,rc(trib,'debito'),col,debito)
                    for campo,v in calc.items():check(cr,rc(trib,campo),col,v)
                    anterior=calc['saldo_credito']
        ent=nome_aba('Entradas_DRE',slug);ee=nome_aba('Entradas_Estoque',slug);cm=nome_aba('Custo_Mensal',slug);es=nome_aba('Estoque',slug);dre=nome_aba('DRE',slug)
        saldo=[param(f'Inicial_{slug}_{s}') or 0 for s in range(3)];nome=param(f'Est_{slug}')
        for m,c in enumerate(COL_MESES):
            t=totais[m];brutas=[n(ent,6+s,c) for s in range(3)]
            def distribuir(total,criterio,col):
                p=param(criterio)
                pesos=[1,1,1] if p=='Igual' else [n('Parametros',49+s,col) for s in range(3)] if p=='Informado' else brutas
                return motor.ratear(total,pesos)
            reforma_deducao=(n(er,re('CBS','deducao_receita'),c)+n(er,re('IBS','deducao_receita'),c)+n(er,40,c)) if integrado and er in wb else 0
            incentivo=distribuir(n(ent,9,c),'Rateio_Incentivo',4);impostos=distribuir(n(ent,13,c)+reforma_deducao,'Rateio_Impostos',5)
            lucro=liquida=custototal=0
            for s in range(3):
                cancel=n(ent,10+s,c);inc=incentivo[s] if param('Incentivo_Bruta')=='Sim' else 0
                rl=brutas[s]+inc-cancel-impostos[s];pct=n(ent,14+s,c);demais=n(ent,17+s,c);calc=motor.custo(rl,pct,demais)
                for k in ('estimado','baixa','total','lucro','margem','piso'):check(cm,custo(s,k),c,calc[k])
                check(cm,custo(s,'liquida'),c,rl)
                valores={k:n(ee,entrada_estoque(s,k),c) for k in ENT_EST if k!='fisico'}
                saida=sum((row[4] or 0) for row in transf if row[0].month==m+1 and row[1]==nome and row[3]==SEGMENTOS[s])
                entrada=sum((row[4] or 0) for row in transf if row[0].month==m+1 and row[2]==nome and row[3]==SEGMENTOS[s])
                campo=('estoque_produtos','estoque_mercadorias','estoque_servicos')[s]
                valores['cbs']=n(er,re('CBS',campo),c) if integrado and er in wb else 0
                valores['ibs']=n(er,re('IBS',campo),c) if integrado and er in wb else 0
                saldo[s]=motor.estoque(saldo[s],baixa=calc['baixa'],transferencia_saida=saida,transferencia_entrada=entrada,**valores)
                check(es,estoque(s,'final'),c,saldo[s]);check(es,estoque(s,'transferencia_saida'),c,saida);check(es,estoque(s,'transferencia_entrada'),c,entrada)
                lucro+=calc['lucro'];liquida+=rl;custototal+=calc['total'];t[('cpv','cmv','csp')[s]]+=calc['total']
                receitas[m][s]+=brutas[s]-(cancel if param('Base_Estimativa')!='Bruta' else 0)
                inc_receitas[m][s]+=inc
            op=sum(n(ent,ENT_DRE[k],c) for k in ('vendas','administrativas','pessoal','depreciacao','outras_despesas','despesa_financeira'))
            outras=n(ent,27,c)+(n(ent,9,c) if param('Incentivo_Bruta')!='Sim' else 0)
            financeiro=n(ent,25,c);ganhos=n(ent,28,c);resultado=lucro-op+financeiro+outras+ganhos
            t['bruta']+=sum(brutas)+(sum(incentivo) if param('Incentivo_Bruta')=='Sim' else 0);t['cancelamentos']+=sum(n(ent,10+s,c) for s in range(3));t['impostos']+=sum(impostos);t['liquida']+=liquida;t['lucro']+=lucro;t['resultado']+=resultado;t['receita_financeira']+=financeiro;t['outras_receitas']+=outras;t['ganhos_capital']+=ganhos
            for i in range(5):ret[i][m]+=n(ent,32+i,c)
        for s in range(3):check(es,estoque(s,'final'),14,saldo[s])
    for m,c in enumerate(COL_MESES):
        for k,v in totais[m].items():check('DRE_Consolidado',DRE[k],c,v)
    for q in range(4):check('DRE_Consolidado',DRE['resultado'],14+q,sum(t['resultado'] for t in totais[q*3:q*3+3]))
    check('DRE_Consolidado',DRE['resultado'],18,sum(t['resultado'] for t in totais))
    def ajustes(trib,inicio,fim):
        ad=ex=0.
        for row in wb['Lancamentos_LALUR'].iter_rows(min_row=6,max_row=205,values_only=True):
            d,_,tr,tipo,*_=row
            if hasattr(d,'date'):d=d.date()
            if d and inicio<=d<=fim and tr in (trib,'Ambos'):
                if tipo=='Adição':ad+=row[7] or 0
                elif tipo=='Exclusão':ex+=row[7] or 0
        return ad,ex
    from datetime import date
    import calendar
    inicio=param('Inicio');fim=param('Fim')
    if hasattr(inicio,'date'):inicio=inicio.date()
    if hasattr(fim,'date'):fim=fim.date()
    anual=param('Regime')!='Trimestral'
    if not anual:
        for off,trib in ((0,'IRPJ'),(20,'CSLL')):
            saldo=param('Saldo_PF' if off==0 else 'Saldo_BN');credito=param('Saldo_IRRF' if off==0 else 'Saldo_CSLL')
            for q in range(4):
                a=date(param('Ano'),1+q*3,1);b=date(param('Ano'),3+q*3,calendar.monthrange(param('Ano'),3+q*3)[1]);ad,ex=ajustes(trib,a,b)
                i=max(inicio,a);f=min(fim,b);meses=max(0,(f.year-i.year)*12+f.month-i.month+1)
                calc=motor.tributo(sum(t['resultado'] for t in totais[q*3:q*3+3]),ad,ex,saldo,sum(ret[0 if off==0 else 1][q*3:q*3+3]),credito,sum(ret[2][q*3:q*3+3]) if off==0 else 0,aliquota=param('Aliquota_'+trib),adicional=param('Aliquota_Adicional') if off==0 else 0,limite_mensal=param('Limite_Adicional'),meses=meses,limite_comp=param('Limite_Compensacao'),limite_incentivo=param('Limite_Incentivo'))
                for k in ('ajustado','compensacao','base','normal','adicional','bruto','pagar','credito','prejuizo'):check('Apuracao_IRPJ_CSLL',APUR[k]+off,q+2,calc[k])
                saldo=calc['saldo_final'];credito=calc['credito'];check('LALUR_Parte_B',9 if off==0 else 15,q+2,saldo)
    else:
        acum_ret=[param('Saldo_IRRF'),param('Saldo_CSLL')];cred=acum_ret.copy();resultado_ac=0
        for m,c in enumerate(COL_MESES):
            resultado_ac+=totais[m]['resultado'];b=date(param('Ano'),m+1,calendar.monthrange(param('Ano'),m+1)[1])
            for j,trib in enumerate(('IRPJ','CSLL')):
                ad,ex=ajustes(trib,inicio,b);saldo=param('Saldo_PF' if j==0 else 'Saldo_BN');acum_ret[j]+=ret[j][m]
                acumulado=motor.tributo(resultado_ac,ad,ex,saldo,retido=acum_ret[j],incentivo=sum(ret[2][:m+1]) if j==0 else 0,aliquota=param('Aliquota_'+trib),adicional=param('Aliquota_Adicional') if j==0 else 0,limite_mensal=param('Limite_Adicional'),meses=max(0,m+1-inicio.month+1),limite_comp=param('Limite_Compensacao'),limite_incentivo=param('Limite_Incentivo'))
                ints=sum(totais[m][k] for k in ('receita_financeira','outras_receitas','ganhos_capital'))
                calc=motor.estimativa([receitas[m][s]+inc_receitas[m][s] for s in range(3)],[param(f'Presuncao_{trib}_{s}') for s in range(3)],ints,aliquota=param('Aliquota_'+trib),adicional=param('Aliquota_Adicional') if j==0 else 0,limite=param('Limite_Adicional'))
                incentivo=min(ret[2][m],motor.moeda(calc['base']*param('Aliquota_IRPJ'))*param('Limite_Incentivo')) if j==0 else 0
                liquido=max(0,calc['imposto']-ret[j][m]-cred[j]-incentivo)
                cred[j]=max(0,ret[j][m]+cred[j]-max(0,calc['imposto']-incentivo))
                adotado=motor.suspensao(liquido,acumulado['pagar'],sum(ret[3+j][:m])) if param('Suspensao')=='Sim' else liquido
                for r,v in ((6+j,calc['base']),(8+j,calc['imposto']),(13+j,liquido),(21+j,acumulado['pagar']),(27+j,adotado),(29+j,cred[j])):check('Apuracao_Estimativa_Mensal',r,c,v)
        for j,trib in enumerate(('IRPJ','CSLL')):
            ad,ex=ajustes(trib,inicio,fim)
            annual=motor.tributo(sum(t['resultado'] for t in totais),ad,ex,param('Saldo_PF' if j==0 else 'Saldo_BN'),retido=acum_ret[j],incentivo=sum(ret[2]) if j==0 else 0,aliquota=param('Aliquota_'+trib),adicional=param('Aliquota_Adicional') if j==0 else 0,limite_mensal=param('Limite_Adicional'),meses=fim.month-inicio.month+1,limite_comp=param('Limite_Compensacao'),limite_incentivo=param('Limite_Incentivo'))
            check('Apuracao_Estimativa_Mensal',48+j,14,annual['bruto'])
            # Crédito de incentivo não utilizado não gera restituição de incentivo: saldo usa dedução legal efetiva.
            inc=min(sum(ret[2]),annual['normal']*param('Limite_Incentivo')) if j==0 else 0
            ajuste=motor.ajuste_anual(annual['bruto'],sum(ret[3+j]),acum_ret[j]+inc,param('Selic_Ajuste'))
            check('Apuracao_Estimativa_Mensal',53+j,14,ajuste['pagar']);check('Apuracao_Estimativa_Mensal',55+j,14,ajuste['compensar']);check('LALUR_Parte_B',9 if j==0 else 15,5,annual['saldo_final'])
    if 'Relatorio_Moeda' in wb:
        cambio=param('Cambio_BRL')
        if isinstance(cambio,(int,float)) and cambio>0:
            for row in DRE.values():
                for col in range(2,19):check('Relatorio_Moeda',row,col,n('DRE_Consolidado',row,col)/cambio)
    return erros
