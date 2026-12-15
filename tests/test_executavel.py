from custo_ecf.cli import localizar_libreoffice
import pytest

def test_libreoffice_override(tmp_path,monkeypatch):
    exe=tmp_path/'soffice personalizado.exe';exe.touch()
    monkeypatch.setenv('CUSTO_ECF_LIBREOFFICE',str(exe))
    assert localizar_libreoffice()==str(exe)

def test_override_invalido(monkeypatch):
    monkeypatch.setenv('CUSTO_ECF_LIBREOFFICE','/arquivo-inexistente-custo-ecf')
    with pytest.raises(RuntimeError,match='inexistente'):localizar_libreoffice()
