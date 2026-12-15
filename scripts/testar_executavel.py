"""Teste real do binário, incluindo imports dinâmicos e recálculo opcional."""
import argparse
from pathlib import Path
import subprocess
import tempfile
from openpyxl import load_workbook


def main():
    p=argparse.ArgumentParser();p.add_argument('executavel');p.add_argument('--com-libreoffice',action='store_true');args=p.parse_args()
    exe=str(Path(args.executavel).resolve())
    def run(*argumentos):subprocess.run([exe,*argumentos],check=True,timeout=240)
    run('--help')
    with tempfile.TemporaryDirectory(prefix='teste executável ç ') as temp:
        for exemplo in (False,True):
            arquivo=Path(temp)/('exemplo.xlsx' if exemplo else 'branco.xlsx')
            run('criar','--empresa','EXEMPLO — teste do executável','--cnpj','00.000.000/0000-00','--estabelecimentos','matriz,filial1,filial2','--saida',str(arquivo),*(['--exemplo'] if exemplo else []))
            assert arquivo.is_file()
            if args.com_libreoffice:run('validar',str(arquivo),'--motor','libreoffice')
            wb=load_workbook(arquivo)
            aba,coord=next(wb.defined_names['Regime'].destinations)
            wb[aba][coord]='Anual com estimativa mensal';wb.save(arquivo)
            run('sincronizar',str(arquivo))
            if args.com_libreoffice:run('validar',str(arquivo),'--motor','libreoffice')
            if args.com_libreoffice:
                run('recalcular',str(arquivo),'--motor','libreoffice')
                assert load_workbook(arquivo,data_only=True)['Verificacoes']['E5'].value=='OK'
            run('limpar',str(arquivo))
            wb=load_workbook(arquivo)
            assert wb['Entradas_DRE_MATRIZ']['B6'].value==0
            assert wb['Entradas_Estoque_MATRIZ']['B15'].value is None
    print('Executável aprovado: criar, sincronizar, limpar'+(' e validar com LibreOffice.' if args.com_libreoffice else '. Recálculo não testado.'))

if __name__=='__main__':main()
