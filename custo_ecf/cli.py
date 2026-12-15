import argparse
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from openpyxl import load_workbook
from .config import Config, Estabelecimento
from .projeto import criar

def limpar(arquivo):
    wb=load_workbook(arquivo)
    for name,dn in wb.defined_names.items():
        if not name.startswith('Entrada_'):continue
        for sheet,coord in dn.destinations:
            for row in wb[sheet][coord]:
                for c in row:
                    # Datas, listas e inventário opcional precisam permanecer em branco.
                    vazio=name.startswith(('Entrada_Fisico','Entrada_Transferencias','Entrada_Lalur','Entrada_Parte_B'))
                    c.value=None if vazio else 0
    wb.calculation.fullCalcOnLoad=True;wb.save(arquivo)

def valor_nome(wb,nome):
    sheet,coord=next(wb.defined_names[nome].destinations);return wb[sheet][coord].value

def sincronizar(arquivo):
    wb=load_workbook(arquivo);anual=valor_nome(wb,'Regime')!='Trimestral'
    wb['Apuracao_Estimativa_Mensal'].sheet_state='visible' if anual else 'hidden'
    wb['Apuracao_IRPJ_CSLL'].sheet_state='hidden' if anual else 'visible'
    wb['Recolhimento'].sheet_state='hidden' if anual else 'visible'
    from openpyxl.utils.cell import coordinate_from_string
    for nome in ('Cotas','Minimo_Cota','Minimo_Parcelar'):
        row=next(wb.defined_names[nome].destinations)[1]
        wb['Parametros'].row_dimensions[coordinate_from_string(row.replace('$',''))[1]].hidden=anual
    for ws in wb:
        if ws.title.startswith('Entradas_DRE_'):
            ws.row_dimensions[37].hidden=valor_nome(wb,'CBS_IBS')!='Sim'
            ws.row_dimensions[38].hidden=valor_nome(wb,'CBS_IBS')!='Sim'
    wb.save(arquivo)

def localizar_libreoffice():
    """Procura no PATH, em override explícito e nas instalações padrão."""
    override=os.environ.get('CUSTO_ECF_LIBREOFFICE')
    if override:
        candidato=shutil.which(override) or (override if Path(override).is_file() else None)
        if not candidato:raise RuntimeError('CUSTO_ECF_LIBREOFFICE aponta para um executável inexistente.')
        return candidato
    exe=shutil.which('libreoffice') or shutil.which('soffice')
    if exe:return exe
    candidatos=[]
    if os.name=='nt':
        for variavel in ('ProgramFiles','ProgramW6432','ProgramFiles(x86)'):
            base=os.environ.get(variavel)
            if base:
                candidatos.extend(Path(base)/'LibreOffice'/'program'/n for n in ('soffice.com','soffice.exe'))
    candidatos.append(Path('/Applications/LibreOffice.app/Contents/MacOS/soffice'))
    return next((str(p) for p in candidatos if p.is_file()),None)

def recalcular(arquivo,destino):
    exe=localizar_libreoffice()
    if not exe:raise RuntimeError('LibreOffice não encontrado. Instale o LibreOffice Calc e adicione libreoffice/soffice ao PATH. Validação de resultados NÃO executada.')
    with tempfile.TemporaryDirectory(prefix='custo-ecf-perfil-') as perfil:
        cmd=[exe,f'-env:UserInstallation={Path(perfil).as_uri()}','--headless','--convert-to','xlsx','--outdir',str(destino),str(Path(arquivo).resolve())]
        result=subprocess.run(cmd,capture_output=True,text=True,timeout=180)
        target=Path(destino)/Path(arquivo).name
        if result.returncode or not target.exists():raise RuntimeError('Falha ao recalcular no LibreOffice: '+result.stdout+result.stderr)
        return target

def validar(arquivo):
    from .validacao import comparar
    with tempfile.TemporaryDirectory(prefix='custo-ecf-validar-') as tmp:
        calculado=recalcular(arquivo,tmp);wb=load_workbook(calculado,data_only=True)
        erros=[]
        for ws in wb:
            for row in ws:
                for c in row:
                    if c.data_type=='e':erros.append(f'{ws.title}!{c.coordinate}: {c.value}')
        diferencas=comparar(wb)
        checks=wb['Verificacoes'];pendencias=0
        for row in checks.iter_rows(min_row=6,max_col=3,values_only=True):
            if not row[0]:continue
            print(f'{row[2]} | {row[0]} | {row[1]}')
            if row[2]!='OK':pendencias+=1
        for e in erros+diferencas:print('ERRO | '+e)
        print(f'Recálculo: {len(erros)} erros de fórmula; motor: {len(diferencas)} divergências; verificações: {pendencias} pendências.')
        return 1 if erros or diferencas or pendencias else 0

def main(argv=None):
    p=argparse.ArgumentParser(description='Gera e confere custo mensal e apoio à ECF.');sub=p.add_subparsers(dest='comando',required=True)
    c=sub.add_parser('criar');c.add_argument('--ano',type=int,default=2026);c.add_argument('--empresa',required=True);c.add_argument('--cnpj',required=True);c.add_argument('--estabelecimentos',default='matriz');c.add_argument('--saida',required=True);c.add_argument('--exemplo',action='store_true');c.add_argument('--regime',choices=['Trimestral','Anual com estimativa mensal'],default='Trimestral')
    for cmd in ('limpar','validar','sincronizar'):s=sub.add_parser(cmd);s.add_argument('arquivo')
    args=p.parse_args(argv)
    try:
        if args.comando=='criar':
            nomes=[n.strip() for n in args.estabelecimentos.split(',')]
            est=[Estabelecimento(n,args.cnpj if i==0 else '',tipo='Matriz' if i==0 else 'Filial') for i,n in enumerate(nomes)]
            criar(Config(ano=args.ano,empresa=args.empresa,cnpj=args.cnpj,estabelecimentos=est,regime=args.regime),args.saida,args.exemplo);sincronizar(args.saida);print('Criado:',args.saida)
        elif args.comando=='limpar':limpar(args.arquivo);print('Faixas de entrada limpas; parâmetros preservados.')
        elif args.comando=='sincronizar':sincronizar(args.arquivo);print('Visibilidade sincronizada com o regime; entradas preservadas.')
        else:raise SystemExit(validar(args.arquivo))
    except (ValueError,RuntimeError,OSError,subprocess.TimeoutExpired) as exc:p.exit(2,str(exc)+'\n')
