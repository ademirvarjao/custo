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

# Identidade visual comum. As coordenadas/fórmulas e o verde das entradas
# permanecem iguais: a apresentação não muda os cálculos nem a área editável.
AZUL = '203957'
ACENTO = '087F8C'
TEXTO = '23364D'
CLARO = 'EAF1F7'
BORDA = 'DFE7EF'


def identidade(ws, empresa, ano):
    if ws.title == 'Painel' and str(ws['A1'].value or '').startswith('Painel gerencial'):
        exemplo = ' — EXEMPLO' if str(ws['A1'].value).endswith(' — EXEMPLO') else ''
        ws['A1'] = f'Painel gerencial — {empresa}{exemplo}'
    ws.oddHeader.center.text = f'{empresa} — {ano}'
    ws.oddHeader.center.size = 9
    ws.oddHeader.center.font = 'Calibri,Bold'
    ws.oddFooter.left.text = 'Custo ECF • Apoio gerencial e fiscal'
    ws.oddFooter.right.text = 'Página &P de &N'
    unidade='Equivalente na moeda indicada abaixo; base fiscal BRL' if ws.title=='Relatorio_Moeda' else 'Valores-base em reais (R$)'
    ws['A2'] = f'{empresa}  |  Ano-base {ano}  |  {unidade}'


def polir(ws, empresa, ano):
    from copy import copy
    from openpyxl.styles import Border, Side
    from openpyxl.cell.cell import MergedCell
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.page import PageMargins
    largura = max(ws.max_column, 6)
    ultima = get_column_letter(largura)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_view.zoomScaleNormal = 100
    ws.sheet_properties.outlinePr.summaryRight = True
    cor_aba = VERDE if ws.title.startswith('Entradas_') or ws.title in ('Parametros', 'Transferencias', 'Lancamentos_LALUR', 'Rateio_Matriz') else ACENTO if 'Apuracao' in ws.title or 'LALUR' in ws.title or ws.title == 'Recolhimento' else AZUL
    if ws.title == 'Painel':cor_aba = '6554A4'
    if ws.title == 'Verificacoes':cor_aba = 'D99022'
    ws.sheet_properties.tabColor = cor_aba
    for row in ws:
        for c in row:
            if isinstance(c, MergedCell):
                continue
            fonte = copy(c.font)
            fonte.name = 'Calibri'
            fonte.sz = 11
            if c.row > 4 and (not fonte.color or fonte.color.type != 'rgb' or fonte.color.rgb != '00FFFFFF'):
                fonte.color = TEXTO
            c.font = fonte
            if c.row >= 6:
                c.alignment = Alignment(vertical='center', horizontal='right' if c.data_type == 'f' or isinstance(c.value, (int, float)) else 'left', wrap_text=True)
                if c.value is not None or not c.protection.locked:
                    c.border = Border(bottom=Side(style='hair', color=BORDA))
            if not c.protection.locked:
                c.fill = PatternFill('solid', fgColor=VERDE)
                c.font = Font(name='Calibri', size=11, color='23452B')
        if row[0].row >= 6 and ws.title != 'Instrucoes':
            ws.row_dimensions[row[0].row].height = 30
    # Título e identificação funcionam também em páginas impressas.
    for r in (1, 2):
        faixa = f'A{r}:{ultima}{r}'
        if faixa not in ws.merged_cells:
            ws.merge_cells(faixa)
    identidade(ws, empresa, ano)
    ws['A1'].font = Font(name='Calibri', size=20, bold=True, color='FFFFFF')
    ws['A1'].fill = PatternFill('solid', fgColor=AZUL)
    ws['A1'].alignment = Alignment(vertical='center', horizontal='left', indent=1)
    ws.row_dimensions[1].height = 44
    ws['A2'].font = Font(name='Calibri', size=10, color=AZUL)
    ws['A2'].fill = PatternFill('solid', fgColor=CLARO)
    ws['A2'].alignment = Alignment(vertical='center', indent=2)
    ws.row_dimensions[2].height = 27
    if ws['A3'].value is None:
        ws.merge_cells(f'A3:{ultima}3')
        ws['A3'] = 'Preenchimento pelo aplicativo • Verde: entradas • Demais células: cálculos protegidos'
        ws['A3'].font = Font(name='Calibri', size=10, italic=True, color='557086')
        ws.row_dimensions[3].height = 23
    else:
        ws['A3'].font = Font(name='Calibri', size=11, bold=True, color=AZUL)
        ws['B3'].font = Font(name='Calibri', size=12, bold=True, color=ACENTO)
    meses = ws['B4'].value in ('Jan', 'T1')
    if meses:
        ws['A4'] = 'Descrição / período'
    elif ws.title == 'Parametros':
        ws['A4'] = 'Parâmetros e identificação';ws['B4'] = 'Valor / cadastro'
    headers = [4] if meses or ws.title in ('Parametros', 'Verificacoes') else []
    if ws.title in ('Lancamentos_LALUR', 'Transferencias', 'Recolhimento'):
        headers.append(5)
    if ws.title == 'Parametros':headers += [48, 55]
    for r in headers:
        ws.row_dimensions[r].height = 32
        for row in ws.iter_rows(min_row=r, max_row=r, max_col=largura):
            for c in row:
                c.fill = PatternFill('solid', fgColor=AZUL)
                c.font = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
                c.alignment = Alignment(horizontal='center' if c.column > 1 else 'left', vertical='center', wrap_text=True)
    if meses:
        for r in range(6, ws.max_row+1):
            label = str(ws.cell(r, 1).value or '').casefold()
            if any(p in label for p in ('receita líquida', 'lucro bruto', 'custo total', 'saldo final', 'resultado antes', 'imposto a pagar', 'lucro após', 'lucro líquido')):
                for row in ws.iter_rows(min_row=r, max_row=r, max_col=largura):
                    for c in row:
                        if c.protection.locked:
                            c.fill = PatternFill('solid', fgColor=CLARO)
                            c.font = Font(name='Calibri', size=11, bold=True, color=AZUL)
                            c.border = Border(bottom=Side(style='thin', color='B4C6D8'))
            for col in (14, 18):
                if col <= largura and ws.cell(4, col).value in ('Ano', 'T1', 'T2', 'T3', 'T4'):
                    c = ws.cell(r, col)
                    if c.protection.locked:
                        c.fill = PatternFill('solid', fgColor=CLARO)
                        f = copy(c.font);f.bold = True;c.font = f
                        c.border = Border(left=Side(style='thin', color='B4C6D8'), bottom=Side(style='hair', color=BORDA))
    ws.column_dimensions['A'].width = 54
    if ws.title == 'Parametros':
        ws.column_dimensions['A'].width = 45;ws.column_dimensions['B'].width = 29
        ws.column_dimensions['C'].width = 16;ws.column_dimensions['D'].width = 23
    if ws.title in ('Lancamentos_LALUR', 'Transferencias'):
        for col in ('A', 'B', 'C', 'D'):ws.column_dimensions[col].width = 22
        if ws.title == 'Lancamentos_LALUR':ws.column_dimensions['G'].width = 48;ws.column_dimensions['E'].width = 32
    ws.page_margins = PageMargins(left=.25, right=.25, top=.45, bottom=.45, header=.18, footer=.18)
    ws.print_area = f'A1:{ultima}{ws.max_row}'
    # Semáforo de conferência e resumo, com textos e não apenas cores.
    from openpyxl.formatting.rule import CellIsRule
    if ws.title == 'Verificacoes':
        for alvo in (f'C6:C{ws.max_row}', 'E5'):
            ws.conditional_formatting.add(alvo, CellIsRule(operator='equal', formula=['"OK"'], fill=PatternFill('solid', fgColor='DDF0E3'), font=Font(color='176A40', bold=True)))
            ws.conditional_formatting.add(alvo, CellIsRule(operator='equal', formula=['"ERRO"'], fill=PatternFill('solid', fgColor='FCE4E4'), font=Font(color='AE2430', bold=True)))
    if ws.title == 'Painel':
        for r in range(6, 15):
            c = ws.cell(r, 14);c.fill = PatternFill('solid', fgColor=ACENTO);c.font = Font(name='Calibri', size=13, bold=True, color='FFFFFF')
        ws.row_dimensions[3].height = 30
    palette = (ACENTO, '4472C4', 'E4A547', '6554A4')
    for chart in ws._charts:
        chart.style = 13
        chart.legend.position = 'b'
        for i, serie in enumerate(chart.series):
            serie.graphicalProperties.solidFill = palette[i % len(palette)]
            serie.graphicalProperties.line.solidFill = palette[i % len(palette)]

    # Formatos semânticos: contagens/ano não são valores monetários.
    if ws.title == 'Parametros':
        for row in ws:
            if isinstance(row[0].value,int):row[0].number_format='0'
        for nome in ('Ano', 'Cotas', 'Mes_Ajuste', 'Meses_Trimestre', 'Total_Trimestres', 'Casas_Moeda', 'Dias_Semana', 'Dia_Base'):
            sheet, faixa = next(ws.parent.defined_names[nome].destinations)
            ws[faixa].number_format = '0'
        for row in ws:
            if str(row[0].value or '').startswith('Constante de calendário'):
                ws.cell(row[0].row, 2).number_format = '0'
    if ws.title == 'Verificacoes':
        for r in range(6, ws.max_row+1):
            ws.cell(r, 2).number_format = '0';ws.cell(r, 3).number_format = 'General'
        ws['E5'].number_format = 'General'
    if ws.title == 'Lancamentos_LALUR':
        for r in range(6, 206):ws.cell(r, 2).number_format = '0'
    if ws.title == 'Transferencias':
        for r in range(6, 206):
            for col in (7,8,9):ws.cell(r,col).number_format = '0'
    if ws.title == 'Recolhimento':
        for r in range(6,14):
            for col in (2,5):ws.cell(r,col).number_format = '0'
    if ws.title == 'Apuracao_IRPJ_CSLL':
        for col in range(2,7):ws.cell(49,col).number_format = PERCENTUAL
    if ws.title.startswith('Custo_Mensal_'):
        from .layout import custo
        for s in range(3):
            for col in range(2,15):ws.cell(custo(s,'piso'),col).number_format = '0'
    if ws.title.startswith(('Custo_Mensal_', 'Estoque_')):
        from .layout import custo,estoque
        for s in range(3):
            r = custo(s,'bruta') if ws.title.startswith('Custo_Mensal_') else estoque(s,'inicial')
            ws.cell(r,1).fill = PatternFill('solid',fgColor=AZUL)
            ws.cell(r,1).font = Font(name='Calibri',size=11,bold=True,color='FFFFFF')
    for i,chart in enumerate(ws._charts):
        chart.y_axis.numFmt = '0%' if ws.title == 'Painel' and i == 1 else '#,##0'
