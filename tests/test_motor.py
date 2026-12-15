import pytest
from custo_ecf.motor import *

@pytest.mark.parametrize('saldo,base,normal,extra,pagar,csll',[(0,68914.81,10337.22,891.48,11228.70,6202.33),(10000,58914.81,8837.22,0,8837.22,5302.33)])
def test_segundo_trimestre(saldo,base,normal,extra,pagar,csll):
    r=tributo(0,112261.60,43346.79,saldo)
    assert r['ajustado']==pytest.approx(68914.81)
    for k,v in dict(base=base,normal=normal,adicional=extra,pagar=pagar).items():assert r[k]==pytest.approx(v)
    assert tributo(0,112261.60,43346.79,saldo,aliquota=.09,adicional=0)['pagar']==pytest.approx(csll)
    assert r['saldo_final']==0

def test_prejuizo_e_transporte():
    a=tributo(-10000);assert a['pagar']==0 and a['compensacao']==0 and a['saldo_final']==10000
    b=tributo(100000,saldo=a['saldo_final']);assert b['compensacao']==10000 and b['saldo_final']==0

def test_estoque():
    assert estoque(100,200,30,1,2,3,4,5,6,7,8,9,10)==277

def test_zero_e_piso():
    assert dividir(10,0)==0
    assert custo(0,.6)['margem']==0
    r=custo(100,.5,60);assert r['piso']==1 and r['baixa']==0 and r['lucro']==40

def test_retencao():
    r=tributo(10000,retido=2000);assert r['pagar']==0 and r['credito']==500
    assert tributo(10000,credito_anterior=500)['pagar']==1000

@pytest.mark.parametrize('receitas,pcts,aliquota,adicional,base,valor',[
    ([100000,0,0],[.08,.08,.32],.15,.1,8000,1200),
    ([100000,0,0],[.12,.12,.32],.09,0,12000,1080),
    ([0,0,100000],[.08,.08,.32],.15,.1,32000,6000),
    ([0,0,100000],[.12,.12,.32],.09,0,32000,2880)])
def test_estimativa(receitas,pcts,aliquota,adicional,base,valor):
    r=estimativa(receitas,pcts,aliquota=aliquota,adicional=adicional)
    assert r==dict(base=base,imposto=valor)

@pytest.mark.parametrize('devido,pago,esperado',[(0,0,0),(100,200,0),(800,200,600),(2000,0,1000)])
def test_suspensao(devido,pago,esperado):assert suspensao(1000,devido,pago)==esperado

def test_ajuste_e_rateio():
    assert ajuste_anual(100,200)==dict(pagar=0,compensar=100)
    assert ajuste_anual(200,100,selic=.1)==dict(pagar=110,compensar=0)
    assert sum(ratear(100,[1,2,3]))==pytest.approx(100)
    assert ratear(100,[0,0,0])==[0,0,0]
    assert consolidar([100,200,300],100)==500
