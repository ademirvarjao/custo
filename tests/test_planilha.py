import shutil
from datetime import date
import pytest
from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Tokenizer
from custo_ecf.config import Config,Estabelecimento
from custo_ecf.projeto import criar
from custo_ecf.cli import limpar,sincronizar,recalcular
from custo_ecf.layout import *
from custo_ecf.validacao import comparar

@pytest.fixture(scope='module')
def arquivo(tmp_path_factory):
    p=tmp_path_factory.mktemp('xlsx')/'teste.xlsx';criar(Config(),p);return p

def test_abas_e_entradas(arquivo):
    w=load_workbook(arquivo)
    assert w.sheetnames[:2]==['Instrucoes','Parametros']
    assert 'Transferencias' not in w
    assert w['Apuracao_Estimativa_Mensal'].sheet_state=='hidden'
    for ws in w:
        assert ws.protection.sheet
        assert ws.freeze_panes=='B6'
    c=w['Entradas_DRE_MATRIZ']['B6'];assert c.fill.fgColor.rgb=='00C6E0B4' and not c.protection.locked
    assert w['Custo_Mensal_MATRIZ']['B6'].protection.locked
    assert w['Entradas_Estoque_MATRIZ']['B15'].value is None

def test_formulas_e_nomes(arquivo):
    w=load_workbook(arquivo)
    assert 'Aliquota_IRPJ' in w.defined_names
    assert 'Entrada_DRE_MATRIZ' in w.defined_names
    for ws in w:
        for row in ws:
            for c in row:
                assert c.data_type!='e'
                if c.data_type=='f':
                    assert '#REF!' not in c.value
                    assert 'IFERROR' not in c.value
                    assert len(c.value)<8192
                    for token in Tokenizer(c.value).items:
                        if token.type=='OPERAND' and token.subtype=='NUMBER':assert float(token.value) in (0,1,12,100),(ws.title,c.coordinate,c.value)
    for s in range(3):
        for c in COL_MESES:
            f=w['Custo_Mensal_MATRIZ'].cell(custo(s,'estimado'),c).value
            assert f'={letra(c)}{custo(s,"liquida")}*{letra(c)}{custo(s,"percentual")}'==f

def test_limpar_preserva_calculos_e_cadastros(tmp_path):
    p=tmp_path/'limpar.xlsx';w=criar(Config(),p,True)
    w['Entradas_DRE_MATRIZ']['B32']=200;w.save(p)
    formulas={(s.title,c.coordinate):c.value for s in w for row in s for c in row if c.data_type=='f' and not s.title.startswith('Entradas_')}
    limpar(p);l=load_workbook(p)
    assert l['Entradas_DRE_MATRIZ']['B6'].value==0
    assert l['Entradas_DRE_MATRIZ']['B14'].value==0
    assert l['Entradas_DRE_MATRIZ']['B32'].value==0
    assert l['Entradas_Estoque_MATRIZ']['B15'].value is None
    for (s,c),f in formulas.items():assert l[s][c].value==f
    assert l['Parametros']['B6'].value=='Empresa'

def test_filiais_e_regime(tmp_path):
    p=tmp_path/'filiais.xlsx';cfg=Config(estabelecimentos=[Estabelecimento(x) for x in ('matriz','filial1','filial2')]);w=criar(cfg,p,True)
    assert 'Transferencias' in w and 'Rateio_Matriz' in w
    assert 'DRE_FILIAL2' in w and len(w['Painel']._charts)==5
    aba,coord=next(w.defined_names['Regime'].destinations);w[aba][coord]='Anual com estimativa mensal';w.save(p);sincronizar(p)
    w=load_workbook(p);assert w['Apuracao_IRPJ_CSLL'].sheet_state=='hidden'
    assert w['Apuracao_Estimativa_Mensal'].sheet_state=='visible'
    assert w['Entradas_DRE_FILIAL1']['B6'].value==50000
    w[aba][coord]='Trimestral';w.save(p);sincronizar(p)
    w=load_workbook(p);assert w['Apuracao_Estimativa_Mensal'].sheet_state=='hidden';assert w['Entradas_DRE_FILIAL1']['B6'].value==50000

@pytest.mark.parametrize('nomes',[['ação','acao'],[''],['x'*12+'a','x'*12+'b']])
def test_nomes_invalidos(tmp_path,nomes):
    with pytest.raises(ValueError):criar(Config(estabelecimentos=[Estabelecimento(n) for n in nomes]),tmp_path/'x.xlsx')

LO=bool(shutil.which('libreoffice') or shutil.which('soffice'))
@pytest.mark.skipif(not LO,reason='LibreOffice headless não está instalado no ambiente')
@pytest.mark.parametrize('exemplo,anual,multi',[(False,False,False),(True,False,False),(True,True,False),(True,False,True),(True,True,True)])
def test_integracao_libreoffice(tmp_path,exemplo,anual,multi):
    p=tmp_path/'entrada.xlsx';out=tmp_path/'out';out.mkdir()
    cfg=Config(regime='Anual com estimativa mensal' if anual else 'Trimestral',estabelecimentos=[Estabelecimento(x) for x in (('matriz','filial1','filial2') if multi else ('matriz',))])
    w=criar(cfg,p,exemplo)
    if multi:
        ws=w['Transferencias']
        for c,v in enumerate([date(2026,1,5),'matriz','filial1','Produtos',10000,0],1):ws.cell(6,c,v)
        w.save(p)
    calculado=recalcular(p,out);data=load_workbook(calculado,data_only=True)
    assert not [(ws.title,c.coordinate,c.value) for ws in data for row in ws for c in row if c.data_type=='e']
    assert comparar(data)==[]
    assert data['Verificacoes']['E5'].value=='OK'

@pytest.mark.skipif(not LO,reason='LibreOffice headless não está instalado no ambiente')
@pytest.mark.parametrize('saldo,prejuizo,irrf,irpj,csll',[(0,0,0,11228.70,6202.33),(10000,0,0,8837.22,5302.33),(0,10000,0,8837.22,5302.33),(0,0,20000,0,6202.33)])
def test_aceite_fiscal_recalculado(tmp_path,saldo,prejuizo,irrf,irpj,csll):
    p=tmp_path/'fiscal.xlsx';out=tmp_path/'out';out.mkdir();w=criar(Config(),p)
    for nome in ('Saldo_PF','Saldo_BN'):
        s,c=next(w.defined_names[nome].destinations);w[s][c]=saldo
    if prejuizo:w['Entradas_DRE_MATRIZ']['B20']=prejuizo
    for r,tipo,valor in ((6,'Adição',112261.60),(7,'Exclusão',43346.79)):
        for c,v in ((1,date(2026,4,1)),(3,'Ambos'),(4,tipo),(8,valor)):w['Lancamentos_LALUR'].cell(r,c,v)
    w['Entradas_DRE_MATRIZ']['E32']=irrf;w.save(p)
    data=load_workbook(recalcular(p,out),data_only=True)
    assert data['Apuracao_IRPJ_CSLL']['C20'].value==pytest.approx(irpj)
    assert data['Apuracao_IRPJ_CSLL']['C40'].value==pytest.approx(csll)
    assert comparar(data)==[]

@pytest.mark.skipif(not LO,reason='LibreOffice headless não está instalado no ambiente')
@pytest.mark.parametrize('suspensao,pagamento,esperado',[(False,0,1200),(True,0,0),(True,5000,0)])
def test_estimativa_e_suspensao_recalculadas(tmp_path,suspensao,pagamento,esperado):
    p=tmp_path/'anual.xlsx';out=tmp_path/'out';out.mkdir();w=criar(Config(regime='Anual com estimativa mensal'),p)
    w['Entradas_DRE_MATRIZ']['B6']=100000
    if suspensao:
        s,c=next(w.defined_names['Suspensao'].destinations);w[s][c]='Sim';w['Entradas_DRE_MATRIZ']['B20']=200000
    w['Entradas_DRE_MATRIZ']['B35']=pagamento;w.save(p)
    data=load_workbook(recalcular(p,out),data_only=True)
    assert data['Apuracao_Estimativa_Mensal']['B6'].value==8000
    assert data['Apuracao_Estimativa_Mensal']['B8'].value==1200
    assert data['Apuracao_Estimativa_Mensal']['B9'].value==1080
    assert data['Apuracao_Estimativa_Mensal']['B27'].value==esperado
    assert comparar(data)==[]

def test_verificacao_sem_autorreferencia(arquivo):
    w=load_workbook(arquivo)
    for row in w['Verificacoes'].iter_rows(min_row=6,max_col=2):
        titulo,formula=row
        if titulo.value in ('Erros de fórmula — Instrucoes','Erros de fórmula — Painel'):
            assert '!A4:' in formula.value
            assert '!A1:' not in formula.value

def test_parametros_configuraveis(tmp_path):
    p=tmp_path/'parametros.xlsx';w=criar(Config(irpj=.2,csll=.12,tolerancia=.05),p)
    for nome,valor in [('Aliquota_IRPJ',.2),('Aliquota_CSLL',.12),('Tolerancia',.05)]:
        aba,coord=next(w.defined_names[nome].destinations);assert w[aba][coord].value==valor
    feriados=next(w.defined_names['Feriados'].destinations)[1]
    for nome,dn in w.defined_names.items():
        if nome.startswith('Numero_'):
            aba,coord=next(dn.destinations)
            assert w[aba][coord].row>110
