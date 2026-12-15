from openpyxl.styles import Font, PatternFill, Alignment, Protection
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00;"R$" 0.00'
PERCENTUAL = '0.00%;[Red]-0.00%'
VERDE = 'C6E0B4'
def entrada(ws, celula, valor=0, percentual=False, negativo=False, texto=False, data=False):
    c=ws[celula]; c.value=valor; c.fill=PatternFill('solid',fgColor=VERDE); c.protection=Protection(locked=False)
    c.number_format=PERCENTUAL if percentual else MOEDA
    if texto:
        c.number_format='General'
        return
    dv=DataValidation(type='decimal',operator='between',formula1='0' if not negativo else '-1E+15',formula2='1' if percentual else '1E+15')
    if data:
        dv.type='date'; dv.formula1='1'; dv.formula2='2958465'; c.number_format='dd/mm/yyyy'
    dv.errorTitle='Entrada inválida'; dv.error='Informe um número no intervalo permitido.'; dv.showErrorMessage=True; dv.errorStyle='stop'; dv.allow_blank=True
    ws.add_data_validation(dv); dv.add(c)
def lista(ws, celula, opcoes):
    dv=DataValidation(type='list',formula1='"'+','.join(opcoes)+'"'); dv.showErrorMessage=True; dv.error='Escolha uma opção da lista.'; ws.add_data_validation(dv); dv.add(ws[celula])
def bloco(ws,linha,texto,fim=14):
    ws.cell(linha,1,texto)
    for cells in ws.iter_rows(min_row=linha,max_row=linha,max_col=fim):
        for c in cells: c.fill=PatternFill('solid',fgColor='17365D'); c.font=Font(color='FFFFFF',bold=True)
def finalizar(ws,empresa,ano,proteger=True):
    ws.freeze_panes='B6'; ws.column_dimensions['A'].width=49
    for i in range(2,ws.max_column+1):
        from openpyxl.utils import get_column_letter
        ws.column_dimensions[get_column_letter(i)].width=19
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation='landscape'; ws.page_setup.paperSize=ws.PAPERSIZE_A3; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.print_title_rows='1:5'; ws.oddHeader.center.text=f'{empresa} — {ano}'; ws.oddFooter.right.text='Página &P de &N'
    ws.auto_filter.ref=None
    for row in ws:
        for c in row:
            if c.data_type=='f' or isinstance(c.value,(int,float)):
                if c.number_format=='General': c.number_format=MOEDA
            c.alignment=Alignment(vertical='center',wrap_text=True)
    ws.conditional_formatting.add(f'B6:{ws.cell(max(ws.max_row,6),max(ws.max_column,2)).coordinate}',CellIsRule(operator='lessThan',formula=['0'],font=Font(color='C00000')))
    ws.protection.sheet=proteger
