"""Apresentação multimoeda; escrituração e limites fiscais permanecem em BRL."""
from decimal import Decimal, ROUND_HALF_UP
import math
from openpyxl.styles import PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

MOEDAS = {'BRL': 'Real brasileiro (R$)', 'USD': 'Dólar americano (US$)', 'EUR': 'Euro (€)', 'GBP': 'Libra esterlina (£)'}


def formatar_numero(valor, casas=2, agrupar=True):
    formato = f',.{casas}f' if agrupar else f'.{casas}f'
    return format(float(valor), formato).translate(str.maketrans({',': '.', '.': ','}))


def monetaria(c):
    return 'R$' in c.number_format


def valor_nome(wb,nome,padrao=None):
    if nome not in wb.defined_names:return padrao
    aba,addr=next(wb.defined_names[nome].destinations)
    return wb[aba][addr].value


def configuracao(wb):
    codigo=valor_nome(wb,'Moeda_Apresentacao','BRL') or 'BRL'
    taxa=valor_nome(wb,'Cambio_BRL',1)
    if codigo not in MOEDAS:raise ValueError('Escolha BRL, USD, EUR ou GBP.')
    if not isinstance(taxa,(int,float)) or not math.isfinite(taxa) or taxa<=0:
        raise ValueError('Informe câmbio positivo: quantos reais equivalem a uma unidade da moeda escolhida.')
    if codigo=='BRL' and taxa!=1:raise ValueError('Para BRL o câmbio precisa ser 1.')
    return codigo,float(taxa)


def para_brl(valor,taxa):
    return float((Decimal(str(valor))*Decimal(str(taxa))).quantize(Decimal('.01'),rounding=ROUND_HALF_UP))


def parametros(wb,codigo='BRL',taxa=1):
    if codigo not in MOEDAS or not math.isfinite(float(taxa)) or float(taxa)<=0 or (codigo=='BRL' and float(taxa)!=1):
        raise ValueError('Moeda/câmbio inválidos. BRL exige câmbio 1; demais moedas exigem câmbio positivo informado.')
    ws=wb['Parametros']
    if 'Moeda_Apresentacao' not in wb.defined_names:
        r=max(ws.max_row+3,125)
        ws.cell(r,1,'Moeda de preenchimento e relatório (base fiscal sempre BRL)')
        ws.cell(r+1,1,'Câmbio: reais por unidade da moeda de apresentação')
        for nome,row in [('Moeda_Apresentacao',r),('Cambio_BRL',r+1)]:
            wb.defined_names.add(DefinedName(nome,attr_text=f"'Parametros'!$B${row}"))
            c=ws.cell(row,2);c.fill=PatternFill('solid',fgColor='C6E0B4');c.protection=Protection(locked=False)
        ws.cell(r+1,2).number_format='0.000000'
        dv=DataValidation(type='list',formula1='"'+','.join(MOEDAS)+'"');dv.showErrorMessage=True;dv.error='Escolha uma moeda da lista.';ws.add_data_validation(dv);dv.add(ws.cell(r,2))
    for nome,v in [('Moeda_Apresentacao',codigo),('Cambio_BRL',float(taxa))]:
        a,c=next(wb.defined_names[nome].destinations);wb[a][c]=v


def relatorio(wb):
    """Uma visão convertida separada evita rotular bases BRL como moeda estrangeira."""
    if 'Relatorio_Moeda' in wb:return
    from .abas.comum import nova,somas
    from .layout import DRE,letra
    from .abas.dre import LABELS
    ws=nova(wb,'Relatorio_Moeda','Relatório equivalente em moeda de apresentação','dre')
    ws['A3']='="Moeda: "&Moeda_Apresentacao&" | Câmbio BRL/unidade: "&TEXT(Cambio_BRL,"0.000000")&" | Sem conversão dos limites fiscais"'
    ws['A3'].number_format='General'
    for (key,row),label in zip(DRE.items(),LABELS):
        ws.cell(row,1,label)
        for col in range(2,19):
            ws.cell(row,col,f'=IF(Cambio_BRL<=0,0,DRE_Consolidado!{letra(col)}{row}/Cambio_BRL)')
            ws.cell(row,col).number_format='#,##0.00;[Red]-#,##0.00'
    ws['A30']='Valores equivalentes, não escrituração em moeda estrangeira. Não há busca automática de câmbio.'
