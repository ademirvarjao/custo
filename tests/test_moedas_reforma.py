from datetime import date
from pathlib import Path
import shutil
import pytest
from openpyxl import load_workbook
from custo_ecf.config import Config
from custo_ecf.projeto import criar
from custo_ecf.preenchimento import Preenchimento,numero_brasileiro
from custo_ecf.moedas import formatar_numero,configuracao,para_brl
from custo_ecf.reforma import fase,fator_icms_iss,apurar_consumo,entrada as re,calculo as rc
from custo_ecf.cli import limpar,recalcular
from custo_ecf.validacao import comparar

@pytest.fixture(scope='module')
def base(tmp_path_factory):
    p=tmp_path_factory.mktemp('v05')/'base.xlsx';criar(Config(ano=2027),p,True);return p

@pytest.fixture
def modelo(base,tmp_path):
    p=tmp_path/'moeda.xlsx';shutil.copy2(base,p);m=Preenchimento(p)
    yield m
    m.fechar()

def nome(m,n,v):
    a,c=next(m.wb.defined_names[n].destinations);m.definir(a,c.replace('$',''),v)

@pytest.mark.parametrize('valor,esperado',[(1234567.89,'1.234.567,89'),(-9876.5,'-9.876,50'),(0,'0,00')])
def test_milhares(valor,esperado):assert formatar_numero(valor)==esperado

@pytest.mark.parametrize('texto,valor',[('US$ 1.234,50',1234.5),('USD 1.234,50',1234.5),('€ 9.876,00',9876),('£ 1.000,00',1000)])
def test_parser_moedas(texto,valor):assert numero_brasileiro(texto)==valor


def test_moeda_sem_trocar_base_fiscal(modelo):
    m=modelo;a='Entradas_DRE_MATRIZ'
    antes=m.wb[a]['B6'].value
    m.escolher_moeda('USD',5)
    assert m.wb[a]['B6'].value==antes
    assert m.valor_exibido(a,'B6')=='10.000,00'
    m.definir(a,'B6',m.valor_exibido(a,'B6'))
    assert m.wb[a]['B6'].value==50000
    m.definir(a,'B6','US$ 12.345,67')
    assert m.wb[a]['B6'].value==61728.35
    nome(m,'Saldo_PF','2.000,00')
    x,c=next(m.wb.defined_names['Saldo_PF'].destinations);assert m.wb[x][c].value==10000
    # Percentuais, ano, datas e câmbio não são convertidos.
    m.definir(a,'B14','60%');assert m.wb[a]['B14'].value==.6
    nome(m,'Ano','2027')
    m.salvar()
    w=load_workbook(m.arquivo);assert configuracao(w)==('USD',5)
    assert 'Relatorio_Moeda' in w and w['Relatorio_Moeda']['B6'].value.endswith('/Cambio_BRL)')
    assert w['Entradas_DRE_MATRIZ']['B6'].number_format.startswith('"R$"')
    w.close()


def test_trocar_moeda_preserva_valor_nao_arredondado(modelo):
    m=modelo;m.escolher_moeda('EUR',5.1);a='Entradas_DRE_MATRIZ'
    m.wb[a]['B6']=100
    assert m.valor_exibido(a,'B6')=='19,61'
    m.definir(a,'B6','19,61');assert m.wb[a]['B6'].value==100
    for moeda,taxa in [('XXX',1),('BRL',5),('USD',0),('USD',float('nan'))]:
        with pytest.raises(ValueError):m.escolher_moeda(moeda,taxa)
    assert para_brl(10,5.123)==51.23

@pytest.mark.parametrize('ano,fator',[(2026,1),(2027,1),(2028,1),(2029,.9),(2030,.8),(2031,.7),(2032,.6),(2033,0)])
def test_cronograma(ano,fator):
    assert fator_icms_iss(ano)==fator
    assert fase(ano)


def test_controle_creditos():
    a=apurar_consumo(100,150,0,0,0)
    assert a['saldo_credito']==50 and a['devido']==0
    b=apurar_consumo(100,20,0,a['saldo_credito'],25)
    assert b['devido']==30 and b['saldo_credito']==0 and b['diferenca_pagamento']==5


def test_novas_entradas_e_limpeza(modelo):
    m=modelo;aba='Entradas_Reforma_MATRIZ'
    assert aba in m.entradas
    m.definir(aba,'B6','1.000,00');m.definir(aba,'B7','10%')
    m.definir(aba,'B8','0');m.definir(aba,'B8','')
    assert m.wb[aba]['B8'].value is None
    m.salvar();limpar(m.arquivo)
    w=load_workbook(m.arquivo)
    assert w[aba]['B8'].value is None and w[aba]['B6'].value==0
    w.close()


def test_migracao_nao_altera_formulas_antigas(modelo):
    m=modelo
    # Simula versão antiga, sem controles da reforma e sem opção de integração.
    m.wb.remove(m.wb['Entradas_Reforma_MATRIZ']);m.wb.remove(m.wb['Reforma_Consumo_MATRIZ'])
    for chave in list(m.wb.defined_names):
        if chave.startswith('Reforma_') or chave.startswith('Entrada_Reforma_'):del m.wb.defined_names[chave]
    antes=m.wb['Estoque_MATRIZ']['B19'].value
    m.preparar_reforma()
    assert m.wb['Estoque_MATRIZ']['B19'].value==antes
    a,c=next(m.wb.defined_names['Reforma_Integravel'].destinations)
    assert m.wb[a][c].value==0

LO=bool(shutil.which('libreoffice') or shutil.which('soffice'))
@pytest.mark.skipif(not LO,reason='Requer LibreOffice para conferir caches reais')
@pytest.mark.parametrize('integrar',[False,True])
def test_reforma_e_multimoeda_recalculadas(base,tmp_path,integrar):
    p=tmp_path/'reforma.xlsx';shutil.copy2(base,p)
    m=Preenchimento(p);m.escolher_moeda('USD',5)
    # Valores digitados em USD, persistidos e calculados em BRL.
    e='Entradas_Reforma_MATRIZ'
    m.definir(e,'B6','2.000,00');m.definir(e,'B7','10%') # débito BRL 1000
    m.definir(e,'B11','60,00') # crédito BRL 300
    m.definir(e,'B14','200,00') # dedução receita BRL 1000
    m.definir(e,'B15','20,00') # crédito estoque BRL 100
    if integrar:
        nome(m,'Reforma_Modo','Integrar valores informados');nome(m,'Reforma_Confirmada','Sim')
    m.salvar();m.fechar()
    out=tmp_path/'out';out.mkdir()
    w=load_workbook(recalcular(p,out,'libreoffice'),data_only=True)
    assert w['Reforma_Consumo_MATRIZ']['B6'].value==1000
    assert w['Reforma_Consumo_MATRIZ']['B8'].value==700
    assert w['Reforma_Consumo_MATRIZ']['B30'].value==(1000 if integrar else 0)
    assert comparar(w)==[]
    assert w['Verificacoes']['E5'].value=='OK'
    w.close()
