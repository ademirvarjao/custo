from datetime import date
from openpyxl.styles import PatternFill, Protection
from ..formatos import entrada, lista, bloco, PERCENTUAL
from .comum import nova, definir

PARAMS = [
('Empresa','Empresa',None),('CNPJ','CNPJ',None),('Ano','Ano-base',2026),('Regime','Regime de apuração','Trimestral'),('Suspensao','Balanço de suspensão/redução','Não'),
('Aliquota_IRPJ','Alíquota IRPJ',.15),('Aliquota_Adicional','Alíquota adicional',.10),('Limite_Adicional','Base mensal do adicional',20000),('Aliquota_CSLL','Alíquota CSLL',.09),('Limite_Compensacao','Limite de compensação',.30),
('Saldo_PF','Prejuízo fiscal inicial',0),('Saldo_BN','Base negativa inicial',0),('Saldo_IRRF','IRRF inicial',0),('Saldo_CSLL','CSLL retida inicial',0),('Limite_Incentivo','Limite de incentivo / IRPJ normal',.04),
('Rateio_Incentivo','Critério de incentivo','Receita'),('Rateio_Impostos','Critério de impostos','Receita'),('Incentivo_Bruta','Incentivo compõe receita bruta','Sim'),('Base_Estimativa','Base da estimativa','Líquida de cancelamentos'),
('DARF_IRPJ','DARF IRPJ trimestral','2089'),('DARF_CSLL','DARF CSLL trimestral','2372'),('DARF_Estimativa_IRPJ','DARF estimativa IRPJ (confirmar)','2362'),('DARF_Estimativa_CSLL','DARF estimativa CSLL (confirmar)','2484'),
('Cotas','Número de cotas',1),('Minimo_Cota','Valor mínimo por cota',1000),('Minimo_Parcelar','Imposto mínimo para parcelar',2000),('Tolerancia','Tolerância de conciliação',.01),('Rateio_Central','Critério de rateio central','Receita'),('Selic_Ajuste','Selic do ajuste anual',0),('Mes_Ajuste','Mês de vencimento do ajuste anual',3),('CBS_IBS','Habilitar campos CBS/IBS','Não'),
('Inicio','Início da atividade',None),('Fim','Encerramento do período',None),('Meses_Trimestre','Meses padrão do trimestre',3),('Total_Trimestres','Trimestres no ano',4),('Casas_Moeda','Casas monetárias',2),('Dias_Semana','Código estrutural de fim de semana',1),('Dia_Base','Dia-base vencimento',1)]

def gerar(wb,cfg,ctx):
    ws=nova(wb,'Parametros','Parâmetros e cadastros','livre'); ctx['param_rows']={}
    overrides=dict(Empresa=cfg.empresa,CNPJ=cfg.cnpj,Ano=cfg.ano,Regime=cfg.regime,Inicio=cfg.inicio,Fim=cfg.fim,Aliquota_IRPJ=cfg.irpj,Aliquota_Adicional=cfg.adicional,Limite_Adicional=cfg.limite_mensal,Aliquota_CSLL=cfg.csll,Limite_Compensacao=cfg.limite_compensacao,Tolerancia=cfg.tolerancia)
    for row,(name,label,default) in enumerate(PARAMS,6):
        ws.cell(row,1,label); val=overrides.get(name,default); c=f'B{row}'
        if isinstance(val,(int,float)): entrada(ws,c,val,percentual=name.startswith('Aliquota') or name in ('Limite_Compensacao','Limite_Incentivo','Selic_Ajuste'))
        else:
            ws[c]=val; ws[c].fill=PatternFill('solid',fgColor='C6E0B4'); ws[c].protection=Protection(locked=False)
        if name in ('Meses_Trimestre','Total_Trimestres','Casas_Moeda','Dias_Semana','Dia_Base'):
            ws[c].protection=Protection(locked=True); ws[c].fill=PatternFill(fill_type=None)
        if name in ('Inicio','Fim'): ws[c].number_format='dd/mm/yyyy'
        definir(wb,name,ws.title,f'$B${row}'); ctx['param_rows'][name]=row
    for name,opts in {'Regime':['Trimestral','Anual com estimativa mensal'],'Suspensao':['Sim','Não'],'Rateio_Incentivo':['Receita','Informado','Igual'],'Rateio_Impostos':['Receita','Informado','Igual'],'Incentivo_Bruta':['Sim','Não'],'Base_Estimativa':['Líquida de cancelamentos','Bruta'],'Rateio_Central':['Receita','Custo','Fixo'],'CBS_IBS':['Sim','Não']}.items(): lista(ws,f"B{ctx['param_rows'][name]}",opts)
    bloco(ws,47,'Presunções e rateio por segmento',8)
    for col,label in enumerate(['Segmento','Presunção IRPJ','Presunção CSLL','Incentivo informado','Impostos informados'],1): ws.cell(48,col,label)
    for s,label in enumerate(('Produtos','Mercadorias','Serviços')):
        r=49+s; ws.cell(r,1,label)
        for col,value in ((2,.08 if s<2 else .32),(3,.12 if s<2 else .32),(4,1/3),(5,1/3)):
            entrada(ws,f'{chr(64+col)}{r}',value,True)
        definir(wb,f'Presuncao_IRPJ_{s}',ws.title,f'$B${r}'); definir(wb,f'Presuncao_CSLL_{s}',ws.title,f'$C${r}')
    bloco(ws,54,'Estabelecimentos — estoques e custos por CNPJ',12)
    for c,v in enumerate(['Nome','CNPJ','UF','Tipo','Estoque produtos','Estoque mercadorias','Estoque consumo','% produtos','% mercadorias','% serviços','Rateio fixo'],1): ws.cell(55,c,v)
    for i,(est,slug) in enumerate(zip(cfg.estabelecimentos,ctx['slugs'])):
        r=56+i
        for c,v in enumerate([est.nome,est.cnpj,est.uf,est.tipo,0,0,0,0,0,0,1/len(ctx['slugs'])],1):
            if ctx['exemplo'] and c in (5,6,7):v=50000
            if c>=5: entrada(ws,f'{chr(64+c)}{r}',v,percentual=c>=8)
            else:
                ws.cell(r,c,v); ws.cell(r,c).fill=PatternFill('solid',fgColor='C6E0B4'); ws.cell(r,c).protection=Protection(locked=False)
        definir(wb,f'Est_{slug}',ws.title,f'$A${r}')
        for s in range(3):
            definir(wb,f'Inicial_{slug}_{s}',ws.title,f'${chr(69+s)}${r}')
            definir(wb,f'Pct_{slug}_{s}',ws.title,f'${chr(72+s)}${r}')
        ctx['est_rows'][slug]=r
    fer=60+len(ctx['slugs']); bloco(ws,fer,'Feriados nacionais/locais — preencher datas',3)
    for r in range(fer+1,fer+41):
        ws.cell(r,2).fill=PatternFill('solid',fgColor='C6E0B4'); ws.cell(r,2).protection=Protection(locked=False); ws.cell(r,2).number_format='dd/mm/yyyy'
    definir(wb,'Feriados',ws.title,f'$B${fer+1}:$B${fer+40}')
    definir(wb,'Cadastro_Estabelecimentos',ws.title,f'$A$56:$A${55+len(ctx["slugs"])}')
