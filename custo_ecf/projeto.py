import importlib
import re
import unicodedata
from openpyxl import Workbook
from openpyxl.workbook.properties import CalcProperties
from openpyxl.styles import Font
from .formatos import finalizar
from .layout import nome_aba
MODULOS=('instrucoes','parametros','reforma_consumo','entradas_dre','entradas_estoque','custo_mensal','estoque','rateio_matriz','transferencias','dre','dre_consolidado','lancamentos_lalur','apuracao_irpj_csll','apuracao_estimativa_mensal','lalur_parte_b','recolhimento','conciliacao','painel','verificacoes')
def slugify(nome):return re.sub('[^A-Z0-9_]','_',unicodedata.normalize('NFKD',nome).encode('ascii','ignore').decode().upper()).strip('_')[:12]
def criar(cfg,saida,exemplo=False):
    slugs=[slugify(e.nome) for e in cfg.estabelecimentos]
    if not slugs or len(slugs)>10 or any(not s for s in slugs) or len(set(slugs))!=len(slugs):raise ValueError('Informe de 1 a 10 estabelecimentos com identificadores distintos (até 12 caracteres após normalização).')
    if not 1900<cfg.ano<9998:raise ValueError('Ano-base fora do intervalo suportado.')
    wb=Workbook();wb.remove(wb.active);wb.calculation=CalcProperties(calcId=0,calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True,calcOnSave=True)
    ctx=dict(slugs=slugs,est_rows={},limpar=[],exemplo=exemplo)
    # Painel precede Verificacoes, que cria auxiliares de verificação no Painel.
    for mod in MODULOS:
        if mod=='verificacoes':
            from .moedas import relatorio
            relatorio(wb)
        importlib.import_module('.abas.'+mod,'custo_ecf').gerar(wb,cfg,ctx)
        if mod=='parametros':
            from .moedas import parametros
            parametros(wb,cfg.moeda,cfg.cambio_brl)
    ordem=['Instrucoes','Parametros']
    for base in ('Entradas_DRE','Entradas_Estoque','Entradas_Reforma','Custo_Mensal','Estoque','Reforma_Consumo','DRE'):ordem += [nome_aba(base,s) for s in slugs]
    if len(slugs)>1:ordem+=['Transferencias','Rateio_Matriz']
    ordem+=['DRE_Consolidado','Lancamentos_LALUR','Apuracao_IRPJ_CSLL','Apuracao_Estimativa_Mensal','LALUR_Parte_B','Recolhimento','Conciliacao','Relatorio_Moeda','Verificacoes','Painel']
    for i,nome in enumerate(ordem):wb.move_sheet(nome,offset=i-wb.sheetnames.index(nome))
    for ws in wb:
        finalizar(ws,cfg.empresa,cfg.ano)
        # Rótulos legíveis em pt-BR, preservando identificadores internos em código.
        labels={'bruta':'receita bruta','incentivo':'incentivo rateado','cancelamentos':'cancelamentos','impostos':'impostos rateados','liquida':'receita líquida','percentual':'percentual de custo','estimado':'custo total estimado','baixa':'baixa pelo custo de estoque','demais':'demais custos','total':'custo total','lucro':'lucro bruto','margem':'margem bruta','piso':'alerta de piso zero','inicial':'saldo inicial','entradas':'entradas','pis':'crédito PIS','cofins':'crédito Cofins','icms':'crédito ICMS','ipi':'crédito IPI','devolucao':'devolução de compras','icms_devolucao':'ICMS sobre devolução','reentrada':'reentrada por devolução de vendas','ajuste':'ajuste de inventário','transferencia_saida':'transferência — saída','transferencia_entrada':'transferência — entrada','final':'saldo final','fisico':'inventário físico','diferenca':'diferença de inventário'}
        for row in ws:
            c=row[0]
            if isinstance(c.value,str) and ' — ' in c.value:
                a,b=c.value.rsplit(' — ',1)
                if b in labels:c.value=a+' — '+labels[b]
            if isinstance(c.value,str) and any(x in c.value.lower() for x in ('total','lucro bruto','saldo final','resultado antes')):
                for cell in row:cell.font=Font(bold=True,color=cell.font.color if cell.font.color and cell.font.color.type=='rgb' else '000000')
        # Fórmulas de planilha são sempre recalculadas ao abrir.
    # Constantes de calendário e estrutura também ficam centralizadas nos parâmetros.
    from openpyxl.formula.tokenizer import Tokenizer
    from .abas.comum import definir
    constantes={}
    base_constantes=max(120,wb['Parametros'].max_row+3)
    for ws in list(wb):
        for row in ws:
            for cell in row:
                if cell.data_type!='f':continue
                tokens=Tokenizer(cell.value).items
                for token in tokens:
                    if token.type=='OPERAND' and token.subtype=='NUMBER' and float(token.value) not in (0,1,12,100):
                        value=token.value
                        if value not in constantes:
                            name='Numero_'+value.replace('.','_')
                            r=base_constantes+len(constantes);wb['Parametros'].cell(r,1,'Constante de calendário / estrutura '+value);wb['Parametros'].cell(r,2,float(value))
                            definir(wb,name,'Parametros',f'$B${r}');constantes[value]=name
                        token.value=constantes[value]
                cell.value='='+''.join(t.value for t in tokens)
    from .formatos import polir
    for ws in wb:
        polir(ws,cfg.empresa,cfg.ano)
    wb.save(saida)
    return wb
