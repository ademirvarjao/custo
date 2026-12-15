from openpyxl.styles import PatternFill,Protection
from ..reforma import CAMPOS,CALCULOS,entrada as re,calculo as rc,nome,fase,fator_icms_iss,FONTE
from ..layout import COL_MESES,letra,ref
from ..formatos import entrada,lista,PERCENTUAL,bloco
from .comum import nova,definir,somas


def gerar(wb,cfg,ctx,integracao=True):
    ps=wb['Parametros'];r=max(ps.max_row+4,140)
    bloco(ps,r,'Reforma do consumo — preparação gerencial e confirmação obrigatória',8)
    itens=[('Reforma_Modo','Efeito dos valores informados','Informativo'),('Reforma_Confirmada','Tratamento conferido pelo contador','Não'),('Reforma_Integravel','Integração disponível neste modelo',1 if integracao else 0)]
    for i,(chave,label,valor) in enumerate(itens,r+1):
        ps.cell(i,1,label);ps.cell(i,2,valor);definir(wb,chave,ps.title,f'$B${i}')
        if chave!='Reforma_Integravel':ps.cell(i,2).fill=PatternFill('solid',fgColor='C6E0B4');ps.cell(i,2).protection=Protection(locked=False)
    lista(ps,f'B{r+1}',['Informativo','Integrar valores informados']);lista(ps,f'B{r+2}',['Sim','Não'])
    definir(wb,'Reforma_Ativa',ps.title,f'$B${r+4}')
    ps.cell(r+4,1,'Integração efetiva (exige confirmação e modelo compatível)')
    ps.cell(r+4,2,'=IF(AND(Reforma_Modo="Integrar valores informados",Reforma_Confirmada="Sim",Reforma_Integravel=1),1,0)')
    for i,slug in enumerate(ctx['slugs']):
        for j,t in enumerate(('CBS','IBS')):
            row=r+6+i*2+j;ps.cell(row,1,f'{slug} — saldo credor inicial {t}')
            entrada(ps,f'B{row}',0);definir(wb,f'Reforma_Inicial_{t}_{slug}',ps.title,f'$B${row}')
    row=r+8+len(ctx['slugs'])*2
    bloco(ps,row,'Cronograma de referência — não aplica reduções automaticamente',8)
    for i,ano in enumerate(range(2026,2034),row+1):
        ps.cell(i,1,ano);ps.cell(i,2,fase(ano));ps.cell(i,3,fator_icms_iss(ano));ps.cell(i,3).number_format=PERCENTUAL
    ps.cell(row+10,1,'Fonte e consulta: Receita Federal — 15/12/2026');ps.cell(row+10,2,FONTE)
    for slug in ctx['slugs']:
        ws=nova(wb,nome('Entradas_Reforma',slug),'Reforma do consumo — entradas gerenciais — '+slug)
        calc=nova(wb,nome('Reforma_Consumo',slug),'Controle gerencial CBS/IBS/IS — '+slug)
        for t in ('CBS','IBS'):
            labels=['Base informada','Alíquota efetiva (confirmar por operação)','Débito informado (vazio = base × alíquota)','Adições ao débito','Reduções ao débito','Crédito apropriado (confirmar direito)','Estorno de crédito','Pagamento efetuado','Valor a deduzir da receita (não duplicar)','Crédito no estoque — produtos','Crédito no estoque — mercadorias','Crédito no estoque — consumo']
            for k,label in zip(CAMPOS,labels):
                row=re(t,k);ws.cell(row,1,f'{t} — {label}')
                for c in COL_MESES:entrada(ws,f'{letra(c)}{row}',None if k=='debito_informado' else 0,percentual=k=='aliquota')
                if k!='aliquota':somas(ws,row)
            definir(wb,f'Entrada_Reforma_{t}_{slug}',ws.title,f'$B${re(t,"base")}:$M${re(t,"estoque_servicos")}')
            definir(wb,f'Entrada_Reforma_Debito_{t}_{slug}',ws.title,f'$B${re(t,"debito_informado")}:$M${re(t,"debito_informado")}')
            for k in CALCULOS:
                row=rc(t,k);calc.cell(row,1,f'{t} — '+k.replace('_',' '))
                for c in COL_MESES:
                    L=letra(c);R=lambda p:f'{L}{rc(t,p)}';E=lambda p:ref(ws.title,re(t,p),c)
                    saldo=f'Reforma_Inicial_{t}_{slug}' if c==2 else f'{letra(c-1)}{rc(t,"saldo_credito")}'
                    formulas={'debito':f'ROUND(MAX(0,IF(ISNUMBER({E("debito_informado")}),{E("debito_informado")},{E("base")}*{E("aliquota")})+{E("adicao")}-{E("reducao")}),Casas_Moeda)','credito_disponivel':f'MAX(0,{saldo}+{E("credito")}-{E("estorno")})','devido':f'MAX(0,{R("debito")}-{R("credito_disponivel")})','saldo_credito':f'MAX(0,{R("credito_disponivel")}-{R("debito")})','diferenca_pagamento':f'{R("devido")}-{E("pago")}','deducao_efetiva':f'Reforma_Ativa*{E("deducao_receita")}'}
                    for p in ('estoque_produtos','estoque_mercadorias','estoque_servicos'):formulas[p]=f'Reforma_Ativa*{E(p)}'
                    calc.cell(row,c,'='+formulas[k])
                somas(calc,row)
                if k=='saldo_credito':calc.cell(row,14,f'=M{row}')
        ws['A38']='IS — débito informado (sem crédito presumido automático)';ws['A39']='IS — pagamento';ws['A40']='IS — valor a deduzir da receita (não duplicar)'
        for row in (38,39,40):
            for c in COL_MESES:entrada(ws,f'{letra(c)}{row}')
            somas(ws,row)
        definir(wb,f'Entrada_Reforma_IS_{slug}',ws.title,'$B$38:$M$40')
        calc['A30']='Deduções efetivas da receita CBS + IBS + IS'
        calc['A31']='IS — diferença débito menos pagamento'
        for c in COL_MESES:
            calc.cell(30,c,f'={ref(calc.title,rc("CBS","deducao_efetiva"),c)}+{ref(calc.title,rc("IBS","deducao_efetiva"),c)}+Reforma_Ativa*{ref(ws.title,40,c)}')
            calc.cell(31,c,f'={ref(ws.title,38,c)}-{ref(ws.title,39,c)}')
        somas(calc,30);somas(calc,31)
        calc['A34']='Não substitui apuração assistida, documentos fiscais, split payment ou obrigações acessórias.'
        calc['A35']='Informativo é o padrão. Integrar exige confirmação; deduções/estoque precisam estar brutos desses valores, sem dupla contagem.'
        calc['A36']=fase(cfg.ano)
