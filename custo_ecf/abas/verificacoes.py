from ..layout import *
from .comum import nova

def gerar(wb,cfg,ctx):
    ws=nova(wb,'Verificacoes','Verificações — OK não substitui revisão contábil','livre');ws['A4']='Teste';ws['B4']='Ocorrências';ws['C4']='Situação'
    testes=[]
    def add(label,f):testes.append((label,f))
    for slug in ctx['slugs']:
        cm=nome_aba('Custo_Mensal',slug);es=nome_aba('Estoque',slug);en=nome_aba('Entradas_DRE',slug);dre=nome_aba('DRE',slug);ee=nome_aba('Entradas_Estoque',slug)
        for s,seg in enumerate(SEGMENTOS):
            add(f'{slug} / {seg} — estoque negativo',f'COUNTIF(\'{es}\'!B{estoque(s,"final")}:M{estoque(s,"final")},"<0")')
            r=14+s;add(f'{slug} / {seg} — percentual fora de 0–100%',f'COUNTIF(\'{en}\'!B{r}:M{r},"<0")+COUNTIF(\'{en}\'!B{r}:M{r},">1")')
            add(f'{slug} / {seg} — piso de custo acionado',f'SUM(\'{cm}\'!B{custo(s,"piso")}:M{custo(s,"piso")})')
            rg=f"'{es}'!B{estoque(s,'diferenca')}:M{estoque(s,'diferenca')}"
            add(f'{slug} / {seg} — divergência de inventário',f'SUMPRODUCT(--(ABS({rg})>Tolerancia))')
            for campo in ENT_EST:
                if campo=='ajuste':continue
                r=entrada_estoque(s,campo);add(f'{slug} / {seg} — {campo}: entrada negativa',f'COUNTIF(\'{ee}\'!B{r}:M{r},"<0")')
        for campo,drek in (('liquida','liquida'),('lucro','lucro')):
            terms=[]
            for c in COL_MESES:
                total='+'.join(ref(cm,custo(s,campo),c) for s in range(3))
                # DRE individual inclui receita e custo internos sem margem, receita líquida elimina transferências.
                t='0'
                if campo=='liquida' and len(ctx['slugs'])>1:
                    from .transferencias import soma
                    t='+'.join(soma(slug,s,c,'Origem') for s in range(3))
                terms.append(f'IF(ABS(({total})+({t})-{ref(dre,DRE[drek],c)})>Tolerancia,1,0)')
            add(f'{slug} — segmentos fecham {campo}','+'.join(terms))
        add(f'{slug} — entradas DRE negativas',f'COUNTIF(\'{en}\'!B6:M28,"<0")+COUNTIF(\'{en}\'!B32:M38,"<0")')
        for q in range(4):
            a=2+q*3;L=letra(14+q);r=DRE['resultado']
            add(f'{slug} — resultado T{q+1} = meses',f'IF(ABS({ref(dre,r,14+q)}-SUM(\'{dre}\'!{letra(a)}{r}:{letra(a+2)}{r}))>Tolerancia,1,0)')
        # Meses com movimentação efetiva, excluindo percentuais padrão.
        flagrow=6+len(ctx['slugs'])*2+ctx['slugs'].index(slug)*2
        # Auxiliar fica em Painel, para não se confundir com resultados de teste.
        painel=wb['Painel'];painel.cell(80+ctx['slugs'].index(slug),1,f'Movimentação {slug}')
        fr=80+ctx['slugs'].index(slug)
        for c in COL_MESES:
            L=letra(c);f=f"SUMSQ('{en}'!{L}6:{L}13,'{en}'!{L}17:{L}28,'{ee}'!{L}6:{L}39)"
            painel.cell(fr,c,f'=IF({f}>0,1,0)')
        termos=[f'IF(AND(Painel!{letra(c)}{fr}=0,SUM(Painel!{letra(c+1)}{fr}:M{fr})>0),1,0)' for c in range(2,13)]
        add(f'{slug} — meses sem lançamento antes do último','+'.join(termos))
    for parametro in ('Saldo_PF','Saldo_BN','Saldo_IRRF','Saldo_CSLL','Limite_Adicional','Minimo_Cota','Minimo_Parcelar','Tolerancia'):
        add('Parâmetro não negativo — '+parametro,f'IF({parametro}<0,1,0)')
    for parametro in ('Aliquota_IRPJ','Aliquota_Adicional','Aliquota_CSLL','Limite_Compensacao','Limite_Incentivo'):
        add('Alíquota entre 0 e 100% — '+parametro,f'IF(OR({parametro}<0,{parametro}>1),1,0)')
    add('Período de atividade válido no ano-base','IF(OR(Inicio>Fim,YEAR(Inicio)<>Ano,YEAR(Fim)<>Ano),1,0)')
    add('Cotas inteiras entre 1 e meses do trimestre','IF(OR(Cotas<1,Cotas>Meses_Trimestre,Cotas<>INT(Cotas)),1,0)')
    for slug in ctx['slugs']:
        en=nome_aba('Entradas_DRE',slug);cm=nome_aba('Custo_Mensal',slug)
        for campo,row in (('incentivo',9),('impostos',13)):
            termos=[]
            for c in COL_MESES:
                rateado='+'.join(ref(cm,custo(s,campo),c) for s in range(3))
                complemento='+'+ref(nome_aba('Reforma_Consumo',slug),30,c) if campo=='impostos' else ''
                termos.append(f'IF(ABS(({rateado})-({ref(en,row,c)}{complemento}))>Tolerancia,1,0)')
            add(f'{slug} — total de {campo} integralmente rateado','+'.join(termos))
        for s in range(3):add(f'{slug} — estoque inicial não negativo {SEGMENTOS[s]}',f'IF(Inicial_{slug}_{s}<0,1,0)')
    add('Parte B — saldos negativos','COUNTIF(LALUR_Parte_B!B9:E9,"<0")+COUNTIF(LALUR_Parte_B!B15:E15,"<0")')
    add('IRRF superior ao imposto disponível (crédito a revisar)','SUMPRODUCT(--(Apuracao_IRPJ_CSLL!B21:E21>Tolerancia))')
    add('CSLL retida superior ao imposto disponível (crédito a revisar)','SUMPRODUCT(--(Apuracao_IRPJ_CSLL!B41:E41>Tolerancia))')
    add('LALUR — valores negativos','COUNTIF(Lalur_Valor,"<0")')
    add('LALUR — datas no período de atividade','COUNTIFS(Lalur_Valor,">0",Lalur_Data,"<"&Inicio)+COUNTIFS(Lalur_Valor,">0",Lalur_Data,">"&Fim)')
    add('LALUR — tributo válido','COUNTIFS(Lalur_Valor,">0",Lalur_Tributo,"<>IRPJ",Lalur_Tributo,"<>CSLL",Lalur_Tributo,"<>Ambos")')
    add('LALUR — tipo válido','COUNTIFS(Lalur_Valor,">0",Lalur_Tipo,"<>Adição",Lalur_Tipo,"<>Exclusão")')
    add('Presunções entre 0 e 100%','COUNTIF(Parametros!B49:E51,"<0")+COUNTIF(Parametros!B49:E51,">1")')
    if len(ctx['slugs'])>1:
        add('Transferências — origem/destino válidos e distintos','COUNTIF(Transferencias!G6:I205,0)')
        add('Transferências — valor não negativo','COUNTIF(Transf_Valor,"<0")')
        add('Transferências — ICMS não negativo','COUNTIF(Transf_ICMS,"<0")')
        add('Transferências — datas dentro da atividade','COUNTIFS(Transf_Valor,">0",Transf_Data,"<"&Inicio)+COUNTIFS(Transf_Valor,">0",Transf_Data,">"&Fim)')
        add('Transferências — segmento válido','COUNTIFS(Transf_Valor,">0",Transf_Segmento,"<>Produtos",Transf_Segmento,"<>Mercadorias",Transf_Segmento,"<>Serviços")')
        termos=[]
        matriz=nome_aba('Entradas_DRE',ctx['slugs'][0])
        for c in COL_MESES:termos.append(f'IF({ref("Rateio_Matriz",6,c)}>{ref(matriz,ENT_DRE["administrativas"],c)}+Tolerancia,1,0)')
        add('Rateio central não excede despesa administrativa da matriz','+'.join(termos))
        # A mesma linha gera ambos os lados, por construção; checa também totais efetivos.
        saidas=[];entradas=[]
        for slug in ctx['slugs']:
            for s in range(3):
                es=nome_aba('Estoque',slug);saidas.append(ref(es,estoque(s,'transferencia_saida'),14));entradas.append(ref(es,estoque(s,'transferencia_entrada'),14))
        add('Transferências — saída total = entrada total',f'IF(ABS(({"+".join(saidas)})-({"+".join(entradas)}))>Tolerancia,1,0)')
        add('Rateio central — efeito consolidado zero',f'IF(ABS(SUM(Rateio_Matriz!N8:N{7+len(ctx["slugs"])}))>Tolerancia,1,0)')
    for c in COL_MESES:
        # Resultado não é afetado pelas transferências a custo nem pelo rateio.
        total='+'.join(ref(nome_aba('DRE',s),DRE['resultado'],c) for s in ctx['slugs'])
        add(f'Consolidação — resultado {MESES[c-2]}',f'IF(ABS(({total})-{ref("DRE_Consolidado",DRE["resultado"],c)})>Tolerancia,1,0)')
    add('Moeda e câmbio válidos','IF(OR(Cambio_BRL<=0,AND(Moeda_Apresentacao="BRL",Cambio_BRL<>1)),1,0)')
    add('Reforma — integração exige confirmação','IF(AND(Reforma_Modo="Integrar valores informados",OR(Reforma_Confirmada<>"Sim",Reforma_Integravel<>1)),1,0)')
    from ..reforma import entrada as re,calculo as rc
    for slug in ctx['slugs']:
        er=nome_aba('Entradas_Reforma',slug)
        for trib in ('CBS','IBS'):
            for col in COL_MESES:
                E=lambda k:ref(er,re(trib,k),col)
                alocacao='+'.join(E(k) for k in ('estoque_produtos','estoque_mercadorias','estoque_servicos'))
                add(f'{slug} / {trib} — crédito de estoque não excede crédito informado {MESES[col-2]}',f'IF(({alocacao})>{E("credito")}+Tolerancia,1,0)')
                saldo=f'Reforma_Inicial_{trib}_{slug}' if col==2 else ref(nome_aba('Reforma_Consumo',slug),rc(trib,'saldo_credito'),col-1)
                add(f'{slug} / {trib} — estorno não excede crédito disponível {MESES[col-2]}',f'IF({E("estorno")}>({saldo}+{E("credito")})+Tolerancia,1,0)')
        add(f'{slug} — reforma: entradas não negativas',f'COUNTIF(\'{er}\'!B6:M40,"<0")')
    for sheet in list(wb):
        if sheet.title=='Verificacoes':continue
        if any(c.data_type=='f' for row in sheet for c in row):
            inicio='A4' if sheet.title in ('Instrucoes','Painel') else 'A1'
            add('Erros de fórmula — '+sheet.title,f'SUMPRODUCT(--ISERROR(\'{sheet.title}\'!{inicio}:{sheet.cell(sheet.max_row,sheet.max_column).coordinate}))')
    for r,(label,f) in enumerate(testes,6):ws.cell(r,1,label);ws.cell(r,2,'='+f);ws.cell(r,3,f'=IF(B{r}=0,"OK","ERRO")')
    end=5+len(testes);ws['E4']='Resumo geral';ws['E5']=f'=IF(COUNTIF(C6:C{end},"ERRO")=0,"OK","ERRO")'
    from .comum import definir
    definir(wb,'Resumo_Verificacoes',ws.title,'$E$5')
