"""Motor independente de Excel, sem I/O. Valores monetários arredondados por tributo."""
from decimal import Decimal, ROUND_HALF_UP

def moeda(x): return float(Decimal(str(x)).quantize(Decimal('.01'),rounding=ROUND_HALF_UP))
def dividir(a,b): return a/b if b else 0.
def ratear(total,pesos):
    soma=sum(pesos)
    return [total*p/soma if soma else 0 for p in pesos]
def custo(receita,percentual,demais=0):
    estimado=receita*percentual; baixa=max(0,estimado-demais); total=baixa+demais
    return dict(estimado=estimado,baixa=baixa,total=total,lucro=receita-total,margem=dividir(receita-total,receita),piso=int(estimado<demais))
def estoque(inicial,entradas,baixa,pis=0,cofins=0,icms=0,ipi=0,devolucao=0,icms_devolucao=0,reentrada=0,ajuste=0,transferencia_saida=0,transferencia_entrada=0,cbs=0,ibs=0):
    return inicial+entradas-baixa-pis-cofins-icms-ipi-devolucao+icms_devolucao+reentrada+ajuste-transferencia_saida+transferencia_entrada-cbs-ibs

def tributo(resultado,adicoes=0,exclusoes=0,saldo=0,retido=0,credito_anterior=0,incentivo=0,aliquota=.15,adicional=.10,limite_mensal=20000,meses=3,limite_comp=.30,limite_incentivo=.04):
    ajustado=resultado+adicoes-exclusoes; compensacao=min(max(0,ajustado)*limite_comp,saldo); base=max(0,ajustado-compensacao)
    normal=moeda(base*aliquota); extra=moeda(max(0,base-limite_mensal*meses)*adicional)
    bruto=normal+extra; inc=min(incentivo,normal*limite_incentivo)
    return dict(ajustado=ajustado,compensacao=compensacao,base=base,normal=normal,adicional=extra,bruto=bruto,pagar=max(0,moeda(bruto-retido-credito_anterior-inc)),credito=max(0,moeda(retido+credito_anterior-max(0,bruto-inc))),prejuizo=max(0,-ajustado),saldo_final=saldo+max(0,-ajustado)-compensacao)
def estimativa(receitas,presuncoes,integrais=0,aliquota=.15,adicional=.10,limite=20000):
    base=max(0,sum(r*p for r,p in zip(receitas,presuncoes))+integrais)
    return dict(base=base,imposto=moeda(base*aliquota)+moeda(max(0,base-limite)*adicional))
def suspensao(receita,devido,pago): return min(receita,max(0,devido-pago))
def ajuste_anual(devido,pago,retido=0,selic=0):
    saldo=devido-pago-retido
    return dict(pagar=moeda(max(0,saldo)*(1+selic)),compensar=moeda(max(0,-saldo)))
def consolidar(valores,eliminacoes=0): return sum(valores)-eliminacoes
