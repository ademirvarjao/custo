"""Autoteste visual do binário: usa widgets reais e aguarda trabalhos em thread."""
import argparse
import json
from pathlib import Path
import time


def main(argv=None):
    import tkinter as tk
    from tkinter import messagebox
    from openpyxl import load_workbook
    from .interface import Aplicativo
    p = argparse.ArgumentParser()
    p.add_argument('pasta')
    p.add_argument('--com-libreoffice', action='store_true')
    args = p.parse_args(argv)
    pasta = Path(args.pasta).resolve()
    pasta.mkdir(parents=True, exist_ok=True)
    root = tk.Tk()
    app = Aplicativo(root, notificar=False)
    # Os testes aprovam os diálogos de confirmação; no uso normal são obrigatórios.
    messagebox.askyesno = lambda *a, **k: True
    saida = pasta/'planilhas com acentuação'/'exemplo.xlsx'
    etapas = []
    falhas = []
    prazo = time.monotonic()+240
    fase = 0

    def falhar(exc):
        falhas.append(str(exc))
        root.destroy()

    def tick():
        nonlocal fase
        try:
            if time.monotonic() > prazo:
                raise AssertionError('Tempo excedido na interface.')
            if app.ocupado:
                root.after(100, tick)
                return
            if fase == 0:
                assert root.winfo_viewable()
                app.saida.set(str(saida))
                app.empresa.set('')
                app.botao_gerar.invoke()
            elif fase == 1:
                assert app.ultimo_erro and 'empresa' in app.ultimo_erro
                assert not saida.exists()
                etapas.append('Erro de preenchimento visível; janela permaneceu aberta')
                app.empresa.set('EXEMPLO — interface gráfica')
                app.ano.set('2026')
                app.estabelecimentos.set('matriz,filial1,filial2')
                app.exemplo.set(True)
                app.botao_gerar.invoke()
            elif fase == 2:
                assert app.ultimo_erro is None, app.ultimo_erro
                assert saida.is_file()
                wb = load_workbook(saida)
                assert wb['Entradas_DRE_MATRIZ']['B6'].value == 50000
                aba, coord = next(wb.defined_names['Regime'].destinations)
                wb[aba][coord] = 'Anual com estimativa mensal'
                wb.save(saida)
                wb.close()
                etapas.append('Planilha exemplo gerada por botão em caminho acentuado')
                app.botoes_operacao['sincronizar'].invoke()
            elif fase == 3:
                assert app.ultimo_erro is None, app.ultimo_erro
                wb = load_workbook(saida)
                assert wb['Apuracao_Estimativa_Mensal'].sheet_state == 'visible'
                wb.close()
                etapas.append('Sincronização por botão com backup')
                if args.com_libreoffice:
                    app.motor.set('LibreOffice')
                    app.botoes_operacao['recalcular'].invoke()
            elif fase == 4:
                if args.com_libreoffice:
                    assert app.ultimo_erro is None, app.ultimo_erro
                    wb = load_workbook(saida, data_only=True)
                    assert wb['Verificacoes']['E5'].value == 'OK'
                    wb.close()
                    etapas.append('Recálculo real acionado pela interface')
                    app.botoes_operacao['validar'].invoke()
            elif fase == 5:
                if args.com_libreoffice:
                    assert app.ultimo_erro is None, app.ultimo_erro
                    assert app.ultimo_resultado and not app.ultimo_resultado.pendencias
                    assert 'divergências' in app.ultimo_resultado.detalhes
                    etapas.append('Validação e relatório na janela')
                app.botoes_operacao['limpar'].invoke()
            elif fase == 6:
                assert app.ultimo_erro is None, app.ultimo_erro
                wb = load_workbook(saida)
                assert wb['Entradas_DRE_MATRIZ']['B6'].value == 0
                assert wb['Entradas_Estoque_MATRIZ']['B15'].value is None
                wb.close()
                assert list(saida.parent.glob('*.backup-*.xlsx'))
                etapas.append('Limpeza com confirmação e backup automático')
                app.arquivo.set(str(pasta/'inexistente.xlsx'))
                app.botoes_operacao['validar'].invoke()
                assert 'não foi encontrada' in app.ultimo_erro
                assert root.winfo_exists()
                etapas.append('Arquivo inexistente exibe erro sem fechar o programa')
                root.destroy()
                return
            fase += 1
            root.after(100, tick)
        except Exception as exc:
            falhar(exc)

    root.after(300, tick)
    root.mainloop()
    (pasta/'resultado-interface.json').write_text(json.dumps({'etapas': etapas, 'falhas': falhas}, ensure_ascii=False, indent=2), encoding='utf-8')
    if falhas:
        raise SystemExit(1)


if __name__ == '__main__':
    main()
