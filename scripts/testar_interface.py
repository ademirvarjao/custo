"""Testa EXE gráfico sem argumentos, na pasta do projeto e fora dela."""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time


def testar_abertura(exe, cwd, pasta):
    pronto = pasta/'pronto.json'
    env = os.environ.copy()
    env['CUSTO_ECF_TESTE_PRONTO'] = str(pronto)
    processo = subprocess.Popen([str(exe)], cwd=cwd, env=env)
    try:
        prazo = time.monotonic()+45
        while time.monotonic() < prazo and not pronto.exists() and processo.poll() is None:
            time.sleep(.2)
        assert processo.poll() is None, 'Aplicativo fechou sozinho ao abrir sem argumentos.'
        assert pronto.exists(), 'A janela não sinalizou inicialização.'
        dados = json.loads(pronto.read_text(encoding='utf-8'))
        assert dados['visivel'] and 'Custo ECF' in dados['titulo']
        time.sleep(2)
        assert processo.poll() is None, 'Aplicativo não permaneceu aberto.'
    finally:
        # Encerra somente a árvore deste processo de teste.
        if sys.platform == 'win32':
            subprocess.run(['taskkill', '/PID', str(processo.pid), '/T', '/F'], capture_output=True, timeout=20)
        else:
            processo.terminate()
        processo.wait(timeout=20)


def main():
    p = argparse.ArgumentParser()
    p.add_argument('executavel')
    p.add_argument('--com-libreoffice', action='store_true')
    args = p.parse_args()
    exe = Path(args.executavel).resolve()
    raiz = Path(__file__).resolve().parents[1]
    with tempfile.TemporaryDirectory(prefix='interface teste ç ') as temp:
        base = Path(temp)
        locais = [(raiz, raiz/exe.name), (base/'pasta isolada', base/'pasta isolada'/exe.name)]
        for i, (cwd, copia) in enumerate(locais):
            cwd.mkdir(parents=True, exist_ok=True)
            teste = base/str(i)
            teste.mkdir()
            if copia.exists():
                raise RuntimeError(f'O teste não sobrescreve executável existente: {copia}')
            shutil.copy2(exe, copia)
            try:
                testar_abertura(copia, cwd, teste)
                cmd = [str(copia), '--teste-interface', str(teste)]
                if args.com_libreoffice:
                    cmd.append('--com-libreoffice')
                try:
                    subprocess.run(cmd, cwd=cwd, check=True, timeout=300)
                except subprocess.CalledProcessError:
                    relatorio=teste/'resultado-interface.json'
                    if relatorio.exists():
                        mensagem=relatorio.read_text(encoding='utf-8')
                        print('::error title=Falha na interface::'+mensagem.replace('%','%25').replace('\r','%0D').replace('\n','%0A'),flush=True)
                    raise
                dados = json.loads((teste/'resultado-interface.json').read_text(encoding='utf-8'))
                assert not dados['falhas'], dados
                print(f'Interface aprovada em {cwd}: '+str(dados['etapas']))
            finally:
                copia.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
