"""Interface desktop Tk: abertura por duplo clique, sem terminal obrigatório."""
from __future__ import annotations

from contextlib import redirect_stdout
from dataclasses import dataclass
from datetime import date, datetime
import io
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import queue
import shutil
import subprocess
import sys
import threading
import traceback

from .cli import limpar, recalcular_arquivo, sincronizar, validar
from .config import Config, Estabelecimento
from .projeto import criar

TITULO = 'Custo ECF — Planilhas e apuração'
REGIMES = ('Trimestral', 'Anual com estimativa mensal')
MOTORES = {'Automático (Excel prioritário)': 'auto', 'Microsoft Excel': 'excel', 'LibreOffice': 'libreoffice'}


def pasta_documentos():
    """Não grava no diretório do EXE, que pode ser somente leitura."""
    home = Path.home()
    documentos = next((home/n for n in ('Documents', 'Documentos') if (home/n).is_dir()), home)
    return documentos/'Custo ECF'


def caminho_xlsx(valor, existente=False):
    if not str(valor).strip():
        raise ValueError('Escolha o arquivo da planilha.')
    p = Path(valor).expanduser().resolve()
    if p.suffix.lower() != '.xlsx':
        raise ValueError('Escolha um arquivo com extensão .xlsx.')
    if existente and not p.is_file():
        raise ValueError('A planilha selecionada não foi encontrada.')
    return p


def backup(arquivo):
    p = caminho_xlsx(arquivo, existente=True)
    # Timestamp sozinho pode se repetir na resolução do relógio do Windows.
    # mkstemp reserva um nome exclusivo, sem sobrescrever backup anterior.
    import tempfile
    descritor, nome = tempfile.mkstemp(dir=p.parent, prefix=f'{p.stem}.backup-{datetime.now():%Y%m%d-%H%M%S-%f}-', suffix=p.suffix)
    os.close(descritor)
    destino = Path(nome)
    try:
        shutil.copy2(p, destino)
    except Exception:
        destino.unlink(missing_ok=True)
        raise
    return destino


def configurar_log():
    base = Path(os.environ.get('LOCALAPPDATA', str(Path.home()/'.local'/'state')))/'CustoECF'/'logs'
    base.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger('custo_ecf.interface')
    if not logger.handlers:
        handler = RotatingFileHandler(base/'aplicativo.log', maxBytes=1_000_000, backupCount=3, encoding='utf-8')
        handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
        logger.addHandler(handler)
        logger.setLevel(logging.INFO)
    return logger, base/'aplicativo.log'


@dataclass
class Resultado:
    mensagem: str
    detalhes: str = ''
    pendencias: bool = False


def gerar_planilha(empresa, cnpj, ano, estabelecimentos, regime, saida, exemplo=False):
    if not empresa.strip():
        raise ValueError('Informe o nome da empresa.')
    try:
        ano = int(ano)
    except (ValueError, TypeError) as exc:
        raise ValueError('Informe um ano-base inteiro, por exemplo 2026.') from exc
    nomes = [n.strip() for n in estabelecimentos.split(',')]
    if any(not n for n in nomes):
        raise ValueError('Informe os estabelecimentos separados por vírgula, sem nomes vazios.')
    if regime not in REGIMES:
        raise ValueError('Escolha um regime de apuração válido.')
    est = [Estabelecimento(n, cnpj if i == 0 else '', tipo='Matriz' if i == 0 else 'Filial') for i, n in enumerate(nomes)]
    cfg = Config(ano=ano, empresa=empresa.strip(), cnpj=cnpj.strip(), estabelecimentos=est, regime=regime)
    saida = caminho_xlsx(saida)
    saida.parent.mkdir(parents=True, exist_ok=True)
    # Gera em arquivo intermediário: erro de cadastro não destrói arquivo anterior.
    import tempfile
    with tempfile.TemporaryDirectory(dir=saida.parent, prefix='.custo-ecf-') as temp:
        provisoria = Path(temp)/saida.name
        criar(cfg, provisoria, exemplo)
        sincronizar(provisoria)
        if saida.exists():
            copia = backup(saida)
        else:
            copia = None
        os.replace(provisoria, saida)
    detalhes = f'Arquivo: {saida}\n'
    if copia:
        detalhes += f'Backup anterior: {copia}\n'
    detalhes += 'Abra no Excel para preencher. Fórmulas serão recalculadas ao abrir.'
    return Resultado('Planilha criada com sucesso.', detalhes)


def operar(acao, arquivo, motor='auto'):
    p = caminho_xlsx(arquivo, existente=True)
    output = io.StringIO()
    if acao == 'validar':
        with redirect_stdout(output):
            codigo = validar(p, motor)
        return Resultado('Conferência concluída com pendências.' if codigo else 'Validação aprovada.', output.getvalue(), bool(codigo))
    if acao not in ('limpar', 'sincronizar', 'recalcular'):
        raise ValueError('Operação desconhecida.')
    copia = backup(p)
    if acao == 'limpar':
        limpar(p)
    elif acao == 'sincronizar':
        sincronizar(p)
    else:
        recalcular_arquivo(p, motor)
    mensagens = {'limpar': 'Entradas limpas. Cadastros e parâmetros preservados.',
                 'sincronizar': 'Abas sincronizadas com o regime selecionado na planilha.',
                 'recalcular': 'Resultados recalculados e salvos.'}
    return Resultado(mensagens[acao], f'Arquivo: {p}\nBackup: {copia}')


class Aplicativo:
    def __init__(self, root, notificar=True):
        import tkinter as tk
        from tkinter import ttk
        from tkinter.scrolledtext import ScrolledText
        self.root = root
        self.notificar = notificar
        self.logger, self.log_path = configurar_log()
        self.fila = queue.Queue()
        self.ocupado = False
        self.ultimo_resultado = None
        self.ultimo_erro = None
        self.acoes = []
        root.title(TITULO)
        root.geometry('1160x900')
        root.minsize(940, 760)
        root.protocol('WM_DELETE_WINDOW', self.fechar)
        root.report_callback_exception = self.erro_callback
        estilo = ttk.Style(root)
        estilo.configure('Titulo.TLabel', font=('Segoe UI', 19, 'bold'))
        estilo.configure('TButton', padding=6)
        container = ttk.Frame(root, padding=16)
        container.pack(fill='both', expand=True)
        ttk.Label(container, text='Custo ECF', style='Titulo.TLabel').pack(anchor='w')
        ttk.Label(container, text='Crie, preencha e confira suas planilhas sem digitar comandos.').pack(anchor='w', pady=(0, 12))
        abas = ttk.Notebook(container)
        abas.pack(fill='both', expand=True)
        self.abas = abas
        nova = ttk.Frame(abas, padding=12)
        existente = ttk.Frame(abas, padding=12)
        abas.add(nova, text='Criar planilha')
        from .editor import Editor
        self.editor = Editor(abas, self)
        abas.add(self.editor, text='Preencher dados')
        abas.add(existente, text='Conferir e operar')
        self.empresa = tk.StringVar()
        self.cnpj = tk.StringVar(value='00.000.000/0000-00')
        self.ano = tk.StringVar(value=str(date.today().year))
        self.estabelecimentos = tk.StringVar(value='matriz')
        self.regime = tk.StringVar(value=REGIMES[0])
        self.exemplo = tk.BooleanVar(value=False)
        self.saida = tk.StringVar(value=str(pasta_documentos()/f'custo-ecf-{self.ano.get()}.xlsx'))
        self.arquivo = tk.StringVar()
        self.motor = tk.StringVar(value=next(iter(MOTORES)))
        self.status = tk.StringVar(value='Pronto. Preencha os dados ou selecione uma planilha existente.')
        def campo(frame, row, label, variavel):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky='w', pady=4, padx=(0, 12))
            entry = ttk.Entry(frame, textvariable=variavel)
            entry.grid(row=row, column=1, sticky='ew', pady=4)
            return entry
        nova.columnconfigure(1, weight=1)
        self.campo_empresa = campo(nova, 0, 'Empresa', self.empresa)
        campo(nova, 1, 'CNPJ da matriz', self.cnpj)
        campo(nova, 2, 'Ano-base', self.ano)
        campo(nova, 3, 'Estabelecimentos (separados por vírgula)', self.estabelecimentos)
        ttk.Label(nova, text='Regime de apuração').grid(row=4, column=0, sticky='w')
        ttk.Combobox(nova, textvariable=self.regime, values=REGIMES, state='readonly').grid(row=4, column=1, sticky='ew', pady=4)
        campo(nova, 5, 'Salvar planilha em', self.saida)
        ttk.Button(nova, text='Escolher…', command=self.escolher_saida).grid(row=5, column=2, padx=(8, 0))
        ttk.Checkbutton(nova, text='Preencher dados fictícios de EXEMPLO', variable=self.exemplo).grid(row=6, column=1, sticky='w', pady=6)
        self.botao_gerar = ttk.Button(nova, text='Gerar planilha Excel', command=self.gerar)
        self.botao_gerar.grid(row=7, column=1, sticky='w', pady=8)
        self.acoes.append(self.botao_gerar)
        existente.columnconfigure(1, weight=1)
        campo(existente, 0, 'Arquivo .xlsx', self.arquivo)
        ttk.Button(existente, text='Selecionar…', command=self.escolher_arquivo).grid(row=0, column=2, padx=(8, 0))
        ttk.Label(existente, text='Aplicativo de recálculo').grid(row=1, column=0, sticky='w')
        ttk.Combobox(existente, textvariable=self.motor, values=list(MOTORES), state='readonly').grid(row=1, column=1, sticky='ew', pady=6)
        botoes = ttk.Frame(existente)
        botoes.grid(row=2, column=0, columnspan=3, sticky='w', pady=12)
        self.botoes_operacao = {}
        for label, acao in [('Abrir planilha', 'abrir'), ('Validar', 'validar'), ('Recalcular e salvar', 'recalcular'), ('Sincronizar regime', 'sincronizar'), ('Limpar entradas…', 'limpar')]:
            b = ttk.Button(botoes, text=label, command=lambda a=acao: self.executar(a))
            b.pack(side='left', padx=(0, 6))
            self.botoes_operacao[acao] = b
            self.acoes.append(b)
        ttk.Label(existente, text='Antes de limpar, sincronizar ou recalcular, será criado um backup automático.\nFeche o arquivo no Excel antes de modificar. Validar não altera o original.', wraplength=780).grid(row=3, column=0, columnspan=3, sticky='w')
        ttk.Label(container, textvariable=self.status, wraplength=860).pack(anchor='w', pady=(14, 4))
        self.progresso = ttk.Progressbar(container, mode='indeterminate')
        self.progresso.pack(fill='x')
        self.relatorio = ScrolledText(container, height=5, wrap='word', state='disabled')
        self.relatorio.pack(fill='x', pady=8)
        ttk.Label(container, text='Excel desktop é prioritário no Windows. Gerar não exige Excel; validar/recalcular exige Excel ou LibreOffice.\nFerramenta de apoio: revisão do contador obrigatória.', wraplength=860).pack(anchor='w')
        self.campo_empresa.focus_set()
        root.after(100, self.processar_fila)
        self.logger.info('Interface iniciada; executável=%s; diretório atual=%s', sys.executable, Path.cwd())
        # Sinal para o teste de abertura real por duplo clique (sem argumentos).
        if os.environ.get('CUSTO_ECF_TESTE_PRONTO'):
            root.after(300, self.sinalizar_pronto)

    def sinalizar_pronto(self):
        self.root.update_idletasks()
        Path(os.environ['CUSTO_ECF_TESTE_PRONTO']).write_text(json.dumps({'titulo': self.root.title(), 'visivel': bool(self.root.winfo_viewable())}), encoding='utf-8')

    def escrever(self, texto):
        self.relatorio.configure(state='normal')
        self.relatorio.insert('end', texto+'\n')
        self.relatorio.see('end')
        self.relatorio.configure(state='disabled')

    def escolher_saida(self):
        from tkinter import filedialog
        nome = filedialog.asksaveasfilename(parent=self.root, title='Salvar planilha Excel', defaultextension='.xlsx', filetypes=[('Planilha Excel', '*.xlsx')], initialfile=f'custo-ecf-{self.ano.get()}.xlsx')
        if nome:
            self.saida.set(nome)

    def escolher_arquivo(self):
        from tkinter import filedialog
        nome = filedialog.askopenfilename(parent=self.root, title='Selecionar planilha', filetypes=[('Planilha Excel', '*.xlsx')])
        if nome:
            self.arquivo.set(nome)

    def gerar(self):
        from tkinter import messagebox
        try:
            p = caminho_xlsx(self.saida.get())
            if p.exists() and not messagebox.askyesno('Substituir planilha?', 'Este arquivo já existe. Criar backup e substituir?', parent=self.root):
                return
            args = (self.empresa.get(), self.cnpj.get(), self.ano.get(), self.estabelecimentos.get(), self.regime.get(), p, self.exemplo.get())
            self.arquivo.set(str(p))
            if self.editor.modelo and self.editor.modelo.arquivo == p and self.editor.pendente:
                raise ValueError('Salve ou descarte o preenchimento pendente antes de substituir a planilha.')
            self.iniciar(lambda: gerar_planilha(*args), 'Gerando planilha…', depois=lambda: self.abrir_editor(p))
        except Exception as exc:
            self.exibir_erro(exc)

    def executar(self, acao):
        from tkinter import messagebox
        try:
            p = caminho_xlsx(self.arquivo.get(), existente=True)
            if self.editor.modelo and self.editor.modelo.arquivo == p and self.editor.pendente:
                raise ValueError('Há preenchimento não salvo. Clique em Salvar preenchimento antes de conferir ou operar.')
            if acao == 'abrir':
                if sys.platform == 'win32':
                    os.startfile(str(p))
                else:
                    subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', str(p)])
                self.status.set('Planilha enviada ao aplicativo padrão do sistema.')
                return
            if acao == 'limpar' and not messagebox.askyesno('Limpar entradas?', 'Apagar somente as entradas desta planilha?\nSerá criado um backup antes da alteração.', parent=self.root):
                return
            motor = MOTORES[self.motor.get()]
            self.iniciar(lambda: operar(acao, p, motor), 'Executando operação… Aguarde.', depois=(lambda: self.editor.carregar(p, confirmar=False)) if acao != 'validar' and self.editor.modelo and self.editor.modelo.arquivo == p else None)
        except Exception as exc:
            self.exibir_erro(exc)

    def abrir_editor(self, arquivo):
        self.editor.carregar(arquivo)
        self.abas.select(self.editor)

    def iniciar(self, trabalho, mensagem, depois=None):
        if self.ocupado:
            return
        self.ocupado = True
        self.depois_trabalho = depois
        self.editor.bloquear(True)
        self.ultimo_resultado = self.ultimo_erro = None
        for b in self.acoes:
            b.configure(state='disabled')
        self.status.set(mensagem)
        self.progresso.start(12)
        def worker():
            try:
                self.fila.put(('ok', trabalho()))
            except Exception as exc:
                self.logger.exception('Erro na operação')
                self.fila.put(('erro', exc))
        threading.Thread(target=worker, name='custo-ecf-operacao', daemon=True).start()

    def processar_fila(self):
        from tkinter import messagebox
        try:
            tipo, resultado = self.fila.get_nowait()
        except queue.Empty:
            pass
        else:
            self.ocupado = False
            self.editor.bloquear(False)
            self.progresso.stop()
            for b in self.acoes:
                b.configure(state='normal')
            if tipo == 'erro':
                self.exibir_erro(resultado)
            else:
                self.ultimo_resultado = resultado
                self.status.set(resultado.mensagem)
                self.escrever(resultado.mensagem+'\n'+resultado.detalhes)
                if self.depois_trabalho:
                    try:
                        self.depois_trabalho()
                    except Exception as exc:
                        self.exibir_erro(exc)
                if self.notificar:
                    aviso = messagebox.showwarning if resultado.pendencias else messagebox.showinfo
                    aviso('Custo ECF', resultado.mensagem, parent=self.root)
        self.root.after(100, self.processar_fila)

    def exibir_erro(self, exc):
        from tkinter import messagebox
        self.ultimo_erro = str(exc)
        self.logger.error('%s', exc)
        self.status.set('Não foi possível concluir. Veja os detalhes abaixo.')
        texto = f'{exc}\n\nSe o arquivo estiver aberto no Excel, feche-o e tente novamente.\nRegistro técnico: {self.log_path}'
        self.escrever(texto)
        if self.notificar:
            messagebox.showerror('Não foi possível concluir', texto, parent=self.root)

    def erro_callback(self, tipo, exc, tb):
        self.logger.error('Erro da interface', exc_info=(tipo, exc, tb))
        self.exibir_erro(exc)

    def fechar(self):
        from tkinter import messagebox
        if self.ocupado:
            messagebox.showinfo('Operação em andamento', 'Aguarde a conclusão antes de fechar o programa.', parent=self.root)
        elif self.editor.confirmar_descarte():
            if self.editor.modelo:
                self.editor.modelo.fechar()
            self.root.destroy()


def iniciar_interface():
    try:
        import tkinter as tk
        root = tk.Tk()
        Aplicativo(root)
        root.mainloop()
    except Exception as exc:
        texto = f'Não foi possível iniciar a interface Custo ECF.\n{exc}'
        try:
            logger, arquivo = configurar_log()
            logger.error('Falha de inicialização\n%s', traceback.format_exc())
            texto += f'\nRegistro técnico: {arquivo}'
        except OSError:
            pass
        if sys.platform == 'win32':
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, texto, 'Custo ECF — Erro', 0x10)
        elif sys.stderr:
            print(texto, file=sys.stderr)
        raise SystemExit(1)
