"""Preparação gerencial para a reforma do consumo, não apuração fiscal oficial.

Cronograma: Receita Federal, Entenda a Reforma Tributária do Consumo,
consulta 15/12/2026. Alíquotas efetivas/benefícios/créditos dependem da operação.
"""
FONTE='https://www.gov.br/receitafederal/pt-br/acesso-a-informacao/acoes-e-programas/programas-e-atividades/reforma-tributaria-do-consumo/entenda'


def fase(ano):
    if ano<2026:return 'Anterior ao teste CBS/IBS'
    if ano==2026:return 'Teste CBS/IBS; conferir dispensa e obrigações acessórias'
    if ano<=2028:return 'CBS e IBS; PIS/Cofins extintos; conferir créditos legados e exceções do IPI'
    if ano<=2032:return 'Transição ICMS/ISS para IBS; conferir regime e alíquotas aplicáveis'
    return 'Modelo integral CBS/IBS; conferir regimes específicos e saldos legados'


def fator_icms_iss(ano):
    return 1 if ano<=2028 else {2029:.9,2030:.8,2031:.7,2032:.6}.get(ano,0)


def apurar_consumo(debito,credito=0,estorno=0,saldo_anterior=0,pago=0):
    disponivel=max(0,saldo_anterior+credito-estorno)
    devido=max(0,debito-disponivel)
    return dict(credito_disponivel=disponivel,devido=devido,saldo_credito=max(0,disponivel-debito),diferenca_pagamento=devido-pago)

# Mapa exclusivo para os novos blocos; não desloca linhas dos arquivos antigos.
CAMPOS=('base','aliquota','debito_informado','adicao','reducao','credito','estorno','pago','deducao_receita','estoque_produtos','estoque_mercadorias','estoque_servicos')
CALCULOS=('debito','credito_disponivel','devido','saldo_credito','diferenca_pagamento','deducao_efetiva','estoque_produtos','estoque_mercadorias','estoque_servicos')

def entrada(tributo,campo):return 6+('CBS','IBS').index(tributo)*16+CAMPOS.index(campo)
def calculo(tributo,campo):return 6+('CBS','IBS').index(tributo)*12+CALCULOS.index(campo)
def nome(base,slug):return f'{base}_{slug}'
