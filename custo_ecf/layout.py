"""Única fonte de coordenadas; todos os módulos e o validador importam este mapa."""
from openpyxl.utils import get_column_letter as letra
MESES = ('Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez')
SEGMENTOS = ('Produtos','Mercadorias','Serviços')
COL_MESES = tuple(range(2,14))
COL_TRIMESTRES = tuple(range(14,18))
COL_ANO = 18
ENT_DRE = dict(zip(('receita_produtos','receita_mercadorias','receita_servicos','incentivo','cancel_produtos','cancel_mercadorias','cancel_servicos','impostos','pct_produtos','pct_mercadorias','pct_servicos','demais_produtos','demais_mercadorias','demais_servicos','vendas','administrativas','pessoal','depreciacao','outras_despesas','receita_financeira','despesa_financeira','outras_receitas','ganhos_capital'),range(6,29)))
CUSTO = {'bruta':0,'incentivo':1,'cancelamentos':2,'impostos':3,'liquida':4,'percentual':5,'estimado':6,'baixa':7,'demais':8,'total':9,'lucro':10,'margem':11,'piso':12}
ESTOQUE = {'inicial':0,'entradas':1,'baixa':2,'pis':3,'cofins':4,'icms':5,'ipi':6,'devolucao':7,'icms_devolucao':8,'reentrada':9,'ajuste':10,'transferencia_saida':11,'transferencia_entrada':12,'final':13,'fisico':14,'diferenca':15}
ENT_EST = ('entradas','pis','cofins','icms','ipi','devolucao','icms_devolucao','reentrada','ajuste','fisico')
DRE = dict(zip(('bruta','cancelamentos','impostos','liquida','cpv','cmv','csp','lucro','vendas','administrativas','pessoal','depreciacao','outras_despesas','receita_financeira','outras_receitas','despesa_financeira','resultado','irpj','csll','liquido','ganhos_capital','rateio'),range(6,28)))
APUR = {'resultado':6,'adicoes':7,'exclusoes':8,'ajustado':9,'saldo_prejuizo':10,'compensacao':11,'base':12,'normal':13,'adicional':14,'bruto':15,'retido':16,'saldo_retido':17,'incentivo':18,'deducao':19,'pagar':20,'credito':21,'prejuizo':22}
APUR_CSLL = 20
ESTIM = {'base_irpj':6,'base_csll':7,'irpj_receita':8,'csll_receita':9,'retido_irpj':10,'retido_csll':11,'incentivo':12,'irpj_liquido':13,'csll_liquido':14,'resultado_acum':16,'ajustado_irpj':17,'ajustado_csll':18,'comp_irpj':19,'comp_csll':20,'devido_irpj':21,'devido_csll':22,'pago_irpj':23,'pago_csll':24,'saldo_irpj':25,'saldo_csll':26,'adotado_irpj':27,'adotado_csll':28,'credito_irpj':29,'credito_csll':30,'vencimento':31}
def custo(s, campo): return 6+s*15+CUSTO[campo]
def estoque(s,campo): return 6+s*17+ESTOQUE[campo]
def entrada_estoque(s,campo): return 6+s*12+ENT_EST.index(campo)
def nome_aba(base, slug): return f'{base}_{slug}'
def ref(aba, linha, coluna): return f"'{aba}'!{letra(coluna)}{linha}"
