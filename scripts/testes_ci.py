"""Executa pytest e publica falhas detalhadas como anotações do GitHub."""
from pathlib import Path
import subprocess
import sys
import xml.etree.ElementTree as ET


def escapar(texto):
    return texto.replace('%','%25').replace('\r','%0D').replace('\n','%0A')


def main():
    arquivo=Path('testes-ci.xml')
    codigo=subprocess.run([sys.executable,'-m','pytest','-v',f'--junitxml={arquivo}']).returncode
    if codigo and arquivo.is_file():
        for caso in ET.parse(arquivo).iter('testcase'):
            for tipo in ('failure','error'):
                falha=caso.find(tipo)
                if falha is not None:
                    titulo=caso.attrib.get('name','Teste com falha')
                    print(f'::error title={escapar(titulo)}::{escapar((falha.text or falha.attrib.get("message","Falha"))[-30000:])}',flush=True)
    raise SystemExit(codigo)


if __name__=='__main__':main()
