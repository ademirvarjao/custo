"""Contrato e roteamento de motores; integração real Excel é opt-in no Windows."""
import os
from pathlib import Path
import subprocess
from types import SimpleNamespace
from unittest.mock import Mock

import pytest
from openpyxl import load_workbook
from custo_ecf import recalculo as r
from custo_ecf.cli import recalcular_arquivo
from custo_ecf.config import Config
from custo_ecf.projeto import criar
from custo_ecf.validacao import comparar


def test_auto_prioriza_excel(monkeypatch):
    monkeypatch.setattr(r,'excel_disponivel',lambda:True)
    lo=Mock(return_value='soffice');monkeypatch.setattr(r,'localizar_libreoffice',lo)
    assert r.selecionar_motor()=='excel';lo.assert_not_called()
    assert r.selecionar_motor('libreoffice')=='libreoffice'


def test_auto_alternativa_e_ausencia(monkeypatch):
    monkeypatch.setattr(r,'excel_disponivel',lambda:False)
    monkeypatch.setattr(r,'localizar_libreoffice',lambda:'soffice')
    assert r.selecionar_motor()=='libreoffice'
    with pytest.raises(RuntimeError,match='Microsoft Excel'):r.selecionar_motor('excel')
    monkeypatch.setattr(r,'localizar_libreoffice',lambda:None)
    with pytest.raises(RuntimeError,match='Nenhum aplicativo'):r.selecionar_motor()
    with pytest.raises(ValueError):r.selecionar_motor('outro')


def test_excel_copia_e_caminho_sem_interpolacao(tmp_path,monkeypatch):
    source=tmp_path/"empresa 'ç.xlsx";source.write_bytes(b'original')
    out=tmp_path/'saida';out.mkdir()
    monkeypatch.setattr(r,'excel_disponivel',lambda:True)
    monkeypatch.setattr(r,'_powershell',lambda:'powershell.exe')
    run=Mock(return_value=SimpleNamespace(returncode=0,stderr=b''))
    monkeypatch.setattr(r.subprocess,'run',run)
    dest=r.recalcular(source,out,'excel')
    assert source.read_bytes()==dest.read_bytes()==b'original'
    args,kwargs=run.call_args
    assert args[0][-2]=='-EncodedCommand'
    assert kwargs['env']['CUSTO_ECF_EXCEL_ARQUIVO']==str(dest)
    assert kwargs['timeout']==180
    assert 'New-Object -ComObject Excel.Application' in r.EXCEL_SCRIPT
    assert 'GetActiveObject' not in r.EXCEL_SCRIPT
    assert 'AutomationSecurity = 3' in r.EXCEL_SCRIPT
    assert '.CalculateFullRebuild()' in r.EXCEL_SCRIPT
    assert '.Quit()' in r.EXCEL_SCRIPT


def test_falha_excel_nao_troca_silenciosamente_de_motor(tmp_path,monkeypatch):
    source=tmp_path/'x.xlsx';source.write_bytes(b'original')
    monkeypatch.setattr(r,'excel_disponivel',lambda:True)
    monkeypatch.setattr(r,'_powershell',lambda:'powershell.exe')
    monkeypatch.setattr(r.subprocess,'run',Mock(return_value=SimpleNamespace(returncode=1,stderr=b'Excel sem ativacao')))
    lo=Mock();monkeypatch.setattr(r,'_libreoffice',lo)
    with pytest.raises(RuntimeError,match='ativacao'):r.recalcular(source,tmp_path/'out')
    assert source.read_bytes()==b'original';lo.assert_not_called()


def test_destino_deve_ser_separado(tmp_path):
    source=tmp_path/'x.xlsx';source.touch()
    with pytest.raises(ValueError,match='diferente'):r.recalcular(source,tmp_path)
    with pytest.raises(ValueError,match='existente'):r.recalcular(tmp_path/'inexistente.xlsx',tmp_path/'out')


def test_atualizar_preserva_original_na_falha(tmp_path,monkeypatch):
    import custo_ecf.cli as cli
    source=tmp_path/'x.xlsx';source.write_bytes(b'original')
    monkeypatch.setattr(cli,'recalcular',Mock(side_effect=RuntimeError('Excel indisponível')))
    with pytest.raises(RuntimeError):recalcular_arquivo(source,'excel')
    assert source.read_bytes()==b'original'


def test_atualizar_nao_descarta_caches(tmp_path,monkeypatch):
    import custo_ecf.cli as cli
    source=tmp_path/'x.xlsx';source.write_bytes(b'original')
    def fake(arquivo,destino,motor):
        p=Path(destino)/'x.xlsx';p.write_bytes(b'cache do aplicativo');return p
    monkeypatch.setattr(cli,'recalcular',fake)
    recalcular_arquivo(source,'excel')
    assert source.read_bytes()==b'cache do aplicativo'


@pytest.mark.skipif(os.environ.get('CUSTO_ECF_TESTAR_EXCEL')!='1' or not r.excel_disponivel(),
                    reason='Excel desktop licenciado indisponível ou teste opt-in não habilitado')
@pytest.mark.parametrize('exemplo,regime',[(False,'Trimestral'),(True,'Trimestral'),(True,'Anual com estimativa mensal')])
def test_excel_real(tmp_path,exemplo,regime):
    source=tmp_path/'excel.xlsx';criar(Config(regime=regime),source,exemplo)
    out=r.recalcular(source,tmp_path/'saida',motor='excel')
    wb=load_workbook(out,data_only=True)
    assert not [(s.title,c.coordinate) for s in wb for row in s for c in row if c.data_type=='e']
    assert wb['Verificacoes']['E5'].value=='OK'
    assert comparar(wb)==[]
