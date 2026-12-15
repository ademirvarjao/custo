from datetime import date
from pathlib import Path
import shutil
import pytest
from openpyxl import load_workbook
from custo_ecf.config import Config,Estabelecimento
from custo_ecf.projeto import criar
from custo_ecf.preenchimento import Preenchimento,numero_brasileiro

@pytest.fixture(scope='module')
def modelo_base(tmp_path_factory):
    p=tmp_path_factory.mktemp('editor')/'base.xlsx'
    criar(Config(estabelecimentos=[Estabelecimento(n) for n in ('matriz','filial1')]),p)
    return p

@pytest.fixture
def modelo(modelo_base,tmp_path):
    p=tmp_path/'editar.xlsx';shutil.copy2(modelo_base,p)
    m=Preenchimento(p)
    yield m
    m.fechar()

def celula_nome(m,nome):
    sheet,addr=next(m.wb.defined_names[nome].destinations)
    return sheet,addr.replace('$','')

@pytest.mark.parametrize('texto,esperado',[('1.234,56',1234.56),('R$ 2.500,00',2500),('1234.56',1234.56),('(150,25)',-150.25),('1.000',1000),('0,60',.6)])
def test_numeros_ptbr(texto,esperado):assert numero_brasileiro(texto)==esperado

@pytest.mark.parametrize('texto',['nan','inf','1,2,3','texto','1e999'])
def test_numeros_invalidos(texto):
    with pytest.raises(ValueError):numero_brasileiro(texto)


def test_editor_cobre_todas_as_entradas(modelo):
    m=modelo
    for ws in m.wb:
        entradas={c.coordinate for row in ws for c in row if not c.protection.locked}
        assert entradas==m.entradas.get(ws.title,set())
    assert {'Parametros','Entradas_DRE_MATRIZ','Entradas_Estoque_FILIAL1','Lancamentos_LALUR','Transferencias','Rateio_Matriz','Recolhimento','LALUR_Parte_B'} <= set(m.entradas)
    with pytest.raises(ValueError):m.definir('Custo_Mensal_MATRIZ','B6','123')
    with pytest.raises(ValueError):m.definir('Parametros','A6','Apagar rótulo')


def test_percentuais_default_e_rejeicao(modelo):
    m=modelo;a='Entradas_DRE_MATRIZ'
    original=m.wb[a]['B14'].value
    m.definir(a,'B14',m.valor_exibido(a,'B14'))
    assert m.wb[a]['B14'].value==original and not m.pendente
    for texto in ('60%','60','0,60'):
        m.definir(a,'B14',texto);assert m.wb[a]['B14'].value==.6
    for texto in ('-1%','101%','=1/0'):
        with pytest.raises(ValueError):m.definir(a,'B14',texto)
    m.usar_padrao(a,'B14');assert m.wb[a]['B14'].value==original
    with pytest.raises(ValueError):m.definir(a,'B6','-10')
    with pytest.raises(ValueError):m.definir(a,'B6','10%')
    m.definir('Entradas_Estoque_MATRIZ','B14','-100')
    assert m.wb['Entradas_Estoque_MATRIZ']['B14'].value==-100


def test_datas_listas_texto_feriados_e_inventario(modelo):
    m=modelo
    m.definir('Lancamentos_LALUR','A6','15/04/2026')
    m.definir('Lancamentos_LALUR','C6','ambos')
    m.definir('Lancamentos_LALUR','D6','Adição')
    m.definir('Lancamentos_LALUR','F6','000123')
    m.definir('Lancamentos_LALUR','G6','Descrição de teste')
    m.definir('Lancamentos_LALUR','H6','112.261,60')
    assert m.wb['Lancamentos_LALUR']['A6'].value==date(2026,4,15)
    assert m.wb['Lancamentos_LALUR']['C6'].value=='Ambos'
    assert m.wb['Lancamentos_LALUR']['F6'].value=='000123'
    with pytest.raises(ValueError):m.definir('Lancamentos_LALUR','A6','31/02/2026')
    with pytest.raises(ValueError):m.definir('Lancamentos_LALUR','C6','Outro')
    sheet,faixa=next(m.wb.defined_names['Feriados'].destinations)
    addr=faixa.split(':')[0].replace('$','');m.definir(sheet,addr,'01/01/2026')
    assert m.wb[sheet][addr].value==date(2026,1,1)
    m.definir('Entradas_Estoque_MATRIZ','B15','0')
    assert m.wb['Entradas_Estoque_MATRIZ']['B15'].value==0
    m.definir('Entradas_Estoque_MATRIZ','B15','')
    assert m.wb['Entradas_Estoque_MATRIZ']['B15'].value is None
    assert m.opcoes('Transferencias','B6')==['matriz','filial1']
    m.definir('Transferencias','B6','matriz');m.definir('Transferencias','C6','filial1')


def test_colar_atomico_e_perdas_de_precisao(modelo):
    m=modelo;a='Entradas_DRE_MATRIZ'
    assert m.colar(a,'B6','1.000,25\t2.000,50\n3.000\t4.000')==4
    assert m.wb[a]['C7'].value==4000
    antes=m.wb[a]['B6'].value
    with pytest.raises(ValueError):m.colar(a,'B6','900\t-1')
    assert m.wb[a]['B6'].value==antes
    with pytest.raises(ValueError):m.colar(a,'M6','10\t20') # N é total protegido
    assert m.wb[a]['M6'].value==0


def test_parametros_semanticos(modelo):
    for nome,invalidos in [('Ano',['','2026,5','0']),('Cotas',['','4']),('Mes_Ajuste',['0','13']),('Inicio',[''])]:
        aba,addr=celula_nome(modelo,nome)
        for valor in invalidos:
            with pytest.raises(ValueError):modelo.definir(aba,addr,valor)


def test_salvar_backup_formulas_estilos_e_regime(modelo):
    m=modelo
    formulas={(ws.title,c.coordinate):c.value for ws in m.wb for row in ws for c in row if c.data_type=='f' and c.protection.locked}
    a,addr=celula_nome(m,'Regime');m.definir(a,addr,'Anual com estimativa mensal')
    a,addr=celula_nome(m,'Empresa');m.definir(a,addr,'Nova empresa')
    m.definir('Entradas_DRE_MATRIZ','B6','100.000')
    b=m.salvar();assert b.is_file() and not m.pendente
    wb=load_workbook(m.arquivo)
    assert wb['Entradas_DRE_MATRIZ']['B6'].value==100000
    assert wb['Apuracao_Estimativa_Mensal'].sheet_state=='visible'
    assert 'Nova empresa' in wb['Painel']['A2'].value
    assert not wb['Painel'].sheet_view.showGridLines
    assert len(wb['Painel']._charts)==5
    for (sheet,cell),valor in formulas.items():assert wb[sheet][cell].value==valor
    assert load_workbook(b)['Entradas_DRE_MATRIZ']['B6'].value==0
    wb.close()
    assert m.salvar() is None


def test_concorrencia_nao_sobrescreve(modelo):
    m=modelo;m.definir('Entradas_DRE_MATRIZ','B6','100')
    wb=load_workbook(m.arquivo);wb['Entradas_DRE_MATRIZ']['C6']=200;wb.save(m.arquivo);wb.close()
    with pytest.raises(RuntimeError,match='alterado fora'):m.salvar()
    assert load_workbook(m.arquivo)['Entradas_DRE_MATRIZ']['C6'].value==200


def test_visual_sem_modificar_mapa(modelo):
    w=modelo.wb
    for ws in w:
        assert not ws.sheet_view.showGridLines
        assert str(ws.merged_cells).find('A1:')>=0
        assert ws.print_area and ws.sheet_properties.tabColor
    assert w['Parametros']['B8'].number_format=='0'
    assert w['Apuracao_IRPJ_CSLL']['B49'].number_format.startswith('0.00%')
    assert w['Verificacoes']['B6'].number_format=='0'
    assert w['Entradas_DRE_MATRIZ']['B6'].fill.fgColor.rgb=='00C6E0B4'


def test_atualizar_visual_preserva_dados_e_formulas(modelo):
    m=modelo;m.definir('Entradas_DRE_MATRIZ','B6','55000')
    formulas={(ws.title,c.coordinate):c.value for ws in m.wb for row in ws for c in row if c.data_type=='f'}
    m.atualizar_visual();assert m.pendente
    b=m.salvar();assert b and not m.pendente
    w=load_workbook(m.arquivo)
    assert w['Entradas_DRE_MATRIZ']['B6'].value==55000
    for (s,c),f in formulas.items():assert w[s][c].value==f
    assert not w['Painel'].sheet_view.showGridLines
    w.close()


def test_concorrencia_durante_gravacao(modelo,monkeypatch):
    import custo_ecf.cli as cli
    m=modelo;m.definir('Entradas_DRE_MATRIZ','B6','100')
    original_sync=cli.sincronizar
    def modificar_durante_salvamento(p):
        original_sync(p)
        w=load_workbook(m.arquivo);w['Entradas_DRE_MATRIZ']['C6']=333;w.save(m.arquivo);w.close()
    monkeypatch.setattr(cli,'sincronizar',modificar_durante_salvamento)
    with pytest.raises(RuntimeError,match='durante a gravação'):m.salvar()
    assert load_workbook(m.arquivo)['Entradas_DRE_MATRIZ']['C6'].value==333
