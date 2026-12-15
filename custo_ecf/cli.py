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
    opcionais=set()
    for nome,dn in wb.defined_names.items():
        if nome.startswith(('Entrada_Fisico','Entrada_Reforma_Debito')):
            for aba,faixa in dn.destinations:
                opcionais.update((aba,c.coordinate) for row in wb[aba][faixa] for c in row)
    for name,dn in wb.defined_names.items():
        if not name.startswith('Entrada_'):continue
        for sheet,coord in dn.destinations:
            for row in wb[sheet][coord]:
                for c in row:
                    # Datas, listas e inventário opcional precisam permanecer em branco.
                    vazio=name.startswith(('Entrada_Fisico','Entrada_Transferencias','Entrada_Lalur','Entrada_Parte_B'))
                    c.value=None if vazio or (sheet,c.coordinate) in opcionais else 0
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

# Reexportados para compatibilidade com integrações existentes.
from .recalculo import localizar_libreoffice, recalcular, selecionar_motor

def recalcular_arquivo(arquivo, motor='auto'):
    """Atualiza caches do original apenas após recálculo bem-sucedido da cópia."""
    with tempfile.TemporaryDirectory(prefix='custo-ecf-recalcular-') as tmp:
        calculado=recalcular(arquivo,tmp,motor=motor)
        # Cópia no mesmo volume permite substituição atômica; nunca salva via
        # openpyxl depois do recálculo, pois isso descartaria os caches.
        destino=Path(arquivo).resolve()
        with tempfile.NamedTemporaryFile(dir=destino.parent,suffix='.xlsx',delete=False) as f:
            intermediario=Path(f.name)
        try:
            shutil.copy2(calculado,intermediario)
            os.replace(intermediario,destino)
        finally:
            intermediario.unlink(missing_ok=True)

def validar(arquivo, motor='auto'):
    from .validacao import comparar
    with tempfile.TemporaryDirectory(prefix='custo-ecf-validar-') as tmp:
        print('Aplicativo de recálculo: '+selecionar_motor(motor))
        calculado=recalcular(arquivo,tmp,motor=motor);wb=load_workbook(calculado,data_only=True)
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
    c.add_argument('--moeda',choices=['BRL','USD','EUR','GBP'],default='BRL');c.add_argument('--cambio',type=float,default=1,help='Reais por unidade da moeda de apresentação; apuração fiscal continua em BRL.')
    c.add_argument('--recalcular',action='store_true',help='Recalcula e salva os resultados após criar.')
    c.add_argument('--motor',choices=['auto','excel','libreoffice'],default='auto',help='Auto prioriza Excel desktop no Windows.')
    for cmd in ('limpar','validar','sincronizar','recalcular'):
        s=sub.add_parser(cmd);s.add_argument('arquivo')
        if cmd in ('validar','recalcular'):s.add_argument('--motor',choices=['auto','excel','libreoffice'],default='auto',help='Auto prioriza Excel desktop no Windows.')
    args=p.parse_args(argv)
    try:
        if args.comando=='criar':
            nomes=[n.strip() for n in args.estabelecimentos.split(',')]
            est=[Estabelecimento(n,args.cnpj if i==0 else '',tipo='Matriz' if i==0 else 'Filial') for i,n in enumerate(nomes)]
            criar(Config(ano=args.ano,empresa=args.empresa,cnpj=args.cnpj,estabelecimentos=est,regime=args.regime,moeda=args.moeda,cambio_brl=args.cambio),args.saida,args.exemplo);sincronizar(args.saida)
            if args.recalcular:recalcular_arquivo(args.saida,args.motor)
            print('Criado:',args.saida)
        elif args.comando=='limpar':limpar(args.arquivo);print('Faixas de entrada limpas; parâmetros preservados.')
        elif args.comando=='sincronizar':sincronizar(args.arquivo);print('Visibilidade sincronizada com o regime; entradas preservadas.')
        elif args.comando=='recalcular':recalcular_arquivo(args.arquivo,args.motor);print('Resultados recalculados e salvos:',args.arquivo)
        else:raise SystemExit(validar(args.arquivo,args.motor))
    except (ValueError,RuntimeError,OSError,subprocess.TimeoutExpired) as exc:p.exit(2,str(exc)+'\n')
