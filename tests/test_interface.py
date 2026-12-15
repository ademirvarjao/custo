from pathlib import Path
import pytest
from openpyxl import load_workbook
from custo_ecf.interface import caminho_xlsx, gerar_planilha, operar, backup


def test_geracao_sem_depender_da_pasta_atual(tmp_path, monkeypatch):
    projeto = tmp_path/'programa';projeto.mkdir()
    monkeypatch.chdir(projeto)
    saida = tmp_path/'Documentos ç'/'custo.xlsx'
    resultado = gerar_planilha('EXEMPLO teste', '00.000.000/0000-00', '2026', 'matriz,filial1', 'Trimestral', saida, True)
    assert saida.is_file() and not list(projeto.glob('*.xlsx'))
    assert 'sucesso' in resultado.mensagem
    assert load_workbook(saida)['Entradas_DRE_MATRIZ']['B6'].value==50000
    operar('limpar', saida)
    assert load_workbook(saida)['Entradas_DRE_MATRIZ']['B6'].value==0
    backups = list(saida.parent.glob('*.backup-*.xlsx'))
    assert len(backups)==1
    assert load_workbook(backups[0])['Entradas_DRE_MATRIZ']['B6'].value==50000


def test_geracao_invalida_nao_destroi_arquivo_anterior(tmp_path):
    p=tmp_path/'custo.xlsx';p.write_bytes(b'original')
    with pytest.raises(ValueError):gerar_planilha('Empresa', '', '2026', 'matriz,matriz', 'Trimestral', p)
    assert p.read_bytes()==b'original'
    assert not list(tmp_path.glob('*.backup-*.xlsx'))


@pytest.mark.parametrize('empresa,ano,est,regime', [('',2026,'matriz','Trimestral'),('Empresa','abc','matriz','Trimestral'),('Empresa',2026,'matriz,','Trimestral'),('Empresa',2026,'matriz','Inválido')])
def test_campos_invalidos(tmp_path,empresa,ano,est,regime):
    with pytest.raises(ValueError):gerar_planilha(empresa,'',ano,est,regime,tmp_path/'x.xlsx')


def test_caminhos_e_backups_unicos(tmp_path):
    with pytest.raises(ValueError):caminho_xlsx('')
    with pytest.raises(ValueError):caminho_xlsx(tmp_path/'a.xls')
    with pytest.raises(ValueError):caminho_xlsx(tmp_path/'ausente.xlsx',existente=True)
    p=tmp_path/'x.xlsx';p.write_bytes(b'original')
    a,b=backup(p),backup(p)
    assert a!=b and a.read_bytes()==b.read_bytes()==b'original'
