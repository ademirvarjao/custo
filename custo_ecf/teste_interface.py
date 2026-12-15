"""Autoteste visual: usa widgets reais e aguarda trabalhos em thread."""
import argparse
import json
from pathlib import Path
import time
import traceback


def main(argv=None):
    import tkinter as tk
    from tkinter import messagebox
    from openpyxl import load_workbook
    from .interface import Aplicativo
    p = argparse.ArgumentParser()
    p.add_argument('pasta')
    p.add_argument('--com-libreoffice', action='store_true')
    args = p.parse_args(argv)
    pasta = Path(args.pasta).resolve();pasta.mkdir(parents=True, exist_ok=True)
    root = tk.Tk()
    app = Aplicativo(root, notificar=False)
    messagebox.askyesno = lambda *a, **k: True
    saida = pasta/'planilhas com acentuação'/'exemplo.xlsx'
    etapas, falhas = [], []
    prazo = time.monotonic()+280
    fase = 0

    def digitar(aba, endereco, texto):
        editor = app.editor
        editor.aba.set(aba);editor.mostrar()
        assert editor.selecionar(aba, endereco), (aba,endereco)
        editor.valor.set(texto)
        editor.botao_aplicar.invoke()
        assert app.ultimo_erro is None, app.ultimo_erro

    def nome(parametro, texto):
        aba,addr = next(app.editor.modelo.wb.defined_names[parametro].destinations)
        digitar(aba,addr.replace('$',''),texto)

    def tick():
        nonlocal fase
        try:
            if time.monotonic() > prazo:raise AssertionError('Tempo excedido na interface.')
            if app.ocupado:
                root.after(100, tick);return
            if fase == 0:
                assert root.winfo_viewable()
                app.saida.set(str(saida));app.empresa.set('')
                app.botao_gerar.invoke()
            elif fase == 1:
                assert app.ultimo_erro and 'empresa' in app.ultimo_erro
                assert not saida.exists()
                etapas.append('Erro de preenchimento visível; janela permaneceu aberta')
                app.empresa.set('EXEMPLO — interface gráfica');app.ano.set('2026')
                app.estabelecimentos.set('matriz,filial1,filial2');app.exemplo.set(True)
                app.botao_gerar.invoke()
            elif fase == 2:
                assert app.ultimo_erro is None, app.ultimo_erro
                assert saida.is_file() and app.editor.modelo
                assert app.editor.modelo.wb['Entradas_DRE_MATRIZ']['B6'].value==50000
                if not getattr(app,'compacto_testado',False):
                    etapas.append('Planilha criada; editor aberto automaticamente')
                    if app.relatorio_visivel:app.alternar_relatorio()
                    root.geometry('800x600');app.compacto_testado=True
                    root.after(400,tick);return
                root.update_idletasks()
                assert app.editor.tree.winfo_height()>60, f'Grade pequena: {app.editor.tree.winfo_width()}x{app.editor.tree.winfo_height()}, editor {app.editor.winfo_width()}x{app.editor.winfo_height()}'
                app.editor.botao_moeda.invoke()
                janela,codigo,taxa,botao=app.editor.dialogo_moeda
                codigo.set('USD');taxa.set('5,000000');botao.invoke()
                assert app.editor.modelo.valor_exibido('Entradas_DRE_MATRIZ','B6')=='10.000,00', repr(app.editor.modelo.valor_exibido('Entradas_DRE_MATRIZ','B6'))
                digitar('Entradas_DRE_MATRIZ','B6','12.000,00')
                assert app.editor.modelo.wb['Entradas_DRE_MATRIZ']['B6'].value==60000
                app.editor.botao_moeda.invoke()
                janela,codigo,taxa,botao=app.editor.dialogo_moeda
                codigo.set('BRL');taxa.set('1,000000');botao.invoke()
                root.geometry('1220x850');root.update_idletasks()
                etapas.append('Layout 800x600 e moeda USD/BRL testados com controles reais')
                # Todos os dados abaixo são aplicados pelos controles reais da GUI.
                nome('Empresa','EXEMPLO — preenchido pelo aplicativo')
                digitar('Parametros','B57','00.000.000/0002-00')
                digitar('Parametros','H56','50%')
                digitar('Entradas_DRE_MATRIZ','B6','60.000,00')
                digitar('Entradas_DRE_MATRIZ','B14','50%')
                app.editor.botao_padrao.invoke()
                digitar('Entradas_DRE_MATRIZ','B32','100,00')
                digitar('Entradas_Estoque_MATRIZ','B7','100,00')
                digitar('Entradas_Estoque_MATRIZ','B15','39.900,00')
                for addr,valor in [('A6','15/01/2026'),('C6','Ambos'),('D6','Adição'),('E6','Multas'),('F6','000123'),('G6','Preenchido na interface'),('H6','100,00')]:
                    digitar('Lancamentos_LALUR',addr,valor)
                for addr,valor in [('A7','20/01/2026'),('B7','filial1'),('C7','filial2'),('D7','Mercadorias'),('E7','1.000,00')]:
                    digitar('Transferencias',addr,valor)
                digitar('Rateio_Matriz','B6','300,00')
                digitar('Recolhimento','H6','1%')
                digitar('LALUR_Parte_B','A22','Controle complementar')
                digitar('LALUR_Parte_B','B22','2.500,00')
                a,faixa=next(app.editor.modelo.wb.defined_names['Feriados'].destinations)
                digitar(a,faixa.split(':')[0].replace('$',''),'01/01/2026')
                nome('Regime','Anual com estimativa mensal')
                assert app.editor.pendente
                app.editor.botao_salvar.invoke()
            elif fase == 3:
                assert app.ultimo_erro is None, app.ultimo_erro
                assert not app.editor.pendente
                wb=load_workbook(saida)
                assert wb['Entradas_DRE_MATRIZ']['B6'].value==60000
                assert wb['Entradas_DRE_MATRIZ']['B14'].value=='=Pct_MATRIZ_0'
                assert wb['Lancamentos_LALUR']['F6'].value=='000123'
                assert wb['Transferencias']['E7'].value==1000
                assert wb['Apuracao_Estimativa_Mensal'].sheet_state=='visible'
                assert not wb['Painel'].sheet_view.showGridLines
                assert len(wb['Painel']._charts)==5
                wb.close()
                etapas.append('Parâmetros, DRE, estoque, créditos, inventário, LALUR, transferências, rateio, Selic e feriados preenchidos e salvos pela interface')
                app.botoes_operacao['sincronizar'].invoke()
            elif fase == 4:
                assert app.ultimo_erro is None, app.ultimo_erro
                etapas.append('Sincronização por botão com backup')
                if args.com_libreoffice:
                    app.motor.set('LibreOffice');app.botoes_operacao['recalcular'].invoke()
            elif fase == 5:
                if args.com_libreoffice:
                    assert app.ultimo_erro is None, app.ultimo_erro
                    wb=load_workbook(saida,data_only=True)
                    assert wb['Verificacoes']['E5'].value=='OK'
                    wb.close()
                    etapas.append('Recálculo real da planilha preenchida no editor')
                    app.botoes_operacao['validar'].invoke()
            elif fase == 6:
                if args.com_libreoffice:
                    assert app.ultimo_erro is None, app.ultimo_erro
                    assert app.ultimo_resultado and not app.ultimo_resultado.pendencias
                    assert 'divergências' in app.ultimo_resultado.detalhes
                    etapas.append('Motor Python conferiu dados preenchidos pelo executável; relatório na janela')
                app.botoes_operacao['limpar'].invoke()
            elif fase == 7:
                assert app.ultimo_erro is None, app.ultimo_erro
                wb=load_workbook(saida)
                assert wb['Entradas_DRE_MATRIZ']['B6'].value==0
                assert wb['Entradas_Estoque_MATRIZ']['B15'].value is None
                wb.close()
                assert list(saida.parent.glob('*.backup-*.xlsx'))
                etapas.append('Limpeza com confirmação e backup automático')
                app.arquivo.set(str(pasta/'inexistente.xlsx'))
                app.botoes_operacao['validar'].invoke()
                assert 'não foi encontrada' in app.ultimo_erro and root.winfo_exists()
                etapas.append('Arquivo inexistente exibe erro sem fechar o programa')
                if app.editor.modelo:app.editor.modelo.fechar()
                root.destroy();return
            fase+=1
            root.after(100,tick)
        except Exception as exc:
            falhas.append(traceback.format_exc())
            root.destroy()
    root.after(300,tick);root.mainloop()
    (pasta/'resultado-interface.json').write_text(json.dumps({'etapas':etapas,'falhas':falhas},ensure_ascii=False,indent=2),encoding='utf-8')
    if falhas:raise SystemExit(1)


if __name__=='__main__':main()
