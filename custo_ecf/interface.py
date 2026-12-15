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


def gerar_planilha(empresa, cnpj, ano, estabelecimentos, regime, saida, exemplo=False, moeda='BRL', cambio=1):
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
    from .preenchimento import numero_brasileiro
    taxa=numero_brasileiro(cambio) if isinstance(cambio,str) else cambio
    cfg = Config(ano=ano, empresa=empresa.strip(), cnpj=cnpj.strip(), estabelecimentos=est, regime=regime, moeda=moeda, cambio_brl=taxa)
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
    detalhes += 'Preencha no editor do aplicativo. Apuração fiscal em BRL; moeda escolhida é equivalente por câmbio informado.'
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
        from .widgets import BarraResponsiva,FormularioRolavel
        from .moedas import MOEDAS
        from .reforma import fase
        self.root=root;self.notificar=notificar
        self.logger,self.log_path=configurar_log()
        self.fila=queue.Queue();self.ocupado=False
        self.ultimo_resultado=self.ultimo_erro=None;self.acoes=[]
        root.title(TITULO+' — 0.5.0')
        root.geometry(f'{min(1220,max(780,root.winfo_screenwidth()-80))}x{min(900,max(560,root.winfo_screenheight()-100))}')
        root.minsize(780,560)
        root.protocol('WM_DELETE_WINDOW',self.fechar)
        root.report_callback_exception=self.erro_callback
        estilo=ttk.Style(root)
        estilo.configure('Titulo.TLabel',font=('Segoe UI',19,'bold'))
        estilo.configure('TButton',padding=(8,5));estilo.configure('Treeview',rowheight=26)
        root.rowconfigure(0,weight=1);root.columnconfigure(0,weight=1)
        container=ttk.Frame(root,padding=12);container.grid(row=0,column=0,sticky='nsew')
        container.columnconfigure(0,weight=1);container.rowconfigure(2,weight=1)
        self.container=container;self.rotulos_quebra=[]
        topo=ttk.Frame(container);topo.grid(row=0,column=0,sticky='ew')
        topo.columnconfigure(0,weight=1)
        ttk.Label(topo,text='Custo ECF',style='Titulo.TLabel').grid(row=0,column=0,sticky='w')
        self.botao_relatorio=ttk.Button(topo,text='Mostrar relatório',command=self.alternar_relatorio)
        self.botao_relatorio.grid(row=0,column=1,sticky='e')
        ttk.Label(container,text='Preenchimento completo • Valores com milhares • Base fiscal BRL').grid(row=1,column=0,sticky='w',pady=(0,8))
        self.paineis=ttk.Panedwindow(container,orient='vertical');self.paineis.grid(row=2,column=0,sticky='nsew')
        abas=ttk.Notebook(self.paineis);self.abas=abas;self.paineis.add(abas,weight=4)
        form=FormularioRolavel(abas);nova=form.conteudo
        abas.add(form,text='1. Criar planilha')
        self.empresa=tk.StringVar();self.cnpj=tk.StringVar(value='00.000.000/0000-00')
        self.ano=tk.StringVar(value=str(date.today().year));self.estabelecimentos=tk.StringVar(value='matriz')
        self.regime=tk.StringVar(value=REGIMES[0]);self.exemplo=tk.BooleanVar(value=False)
        self.moeda=tk.StringVar(value='BRL');self.cambio=tk.StringVar(value='1,000000')
        self.saida=tk.StringVar(value=str(pasta_documentos()/f'custo-ecf-{self.ano.get()}.xlsx'))
        self.arquivo=tk.StringVar();self.motor=tk.StringVar(value=next(iter(MOTORES)))
        self.status=tk.StringVar(value='Pronto. Crie ou carregue uma planilha para preencher.')
        from .editor import Editor
        self.editor=Editor(abas,self);abas.add(self.editor,text='2. Preencher dados')
        outro=FormularioRolavel(abas);existente=outro.conteudo;abas.add(outro,text='3. Conferir e operar')
        def campo(frame,row,label,variavel):
            ttk.Label(frame,text=label,wraplength=235).grid(row=row,column=0,sticky='w',pady=5,padx=(0,12))
            e=ttk.Entry(frame,textvariable=variavel);e.grid(row=row,column=1,sticky='ew',pady=5);return e
        nova.columnconfigure(1,weight=1)
        self.campo_empresa=campo(nova,0,'Empresa',self.empresa)
        campo(nova,1,'CNPJ da matriz',self.cnpj);campo(nova,2,'Ano-base',self.ano)
        campo(nova,3,'Estabelecimentos separados por vírgula',self.estabelecimentos)
        ttk.Label(nova,text='Regime de apuração').grid(row=4,column=0,sticky='w')
        ttk.Combobox(nova,textvariable=self.regime,values=REGIMES,state='readonly').grid(row=4,column=1,sticky='ew',pady=5)
        ttk.Label(nova,text='Moeda de preenchimento / relatório').grid(row=5,column=0,sticky='w')
        ttk.Combobox(nova,textvariable=self.moeda,values=list(MOEDAS),state='readonly').grid(row=5,column=1,sticky='ew',pady=5)
        self.campo_cambio=campo(nova,6,'Câmbio: BRL por 1 unidade da moeda',self.cambio)
        self.moeda.trace_add('write',lambda *a:self.ajustar_moeda())
        self.ajustar_moeda()
        campo(nova,7,'Salvar planilha em',self.saida)
        ttk.Button(nova,text='Escolher…',command=self.escolher_saida).grid(row=7,column=2,padx=6)
        ttk.Checkbutton(nova,text='Dados fictícios de EXEMPLO',variable=self.exemplo).grid(row=8,column=1,sticky='w',pady=5)
        self.botao_gerar=ttk.Button(nova,text='Gerar planilha',command=self.gerar);self.botao_gerar.grid(row=9,column=1,sticky='w',pady=7);self.acoes.append(self.botao_gerar)
        self.fase_reforma=tk.StringVar(value=fase(int(self.ano.get())))
        aviso=ttk.Label(nova,textvariable=self.fase_reforma,wraplength=600);aviso.grid(row=10,column=0,columnspan=3,sticky='ew',pady=7)
        self.rotulos_quebra.append(aviso)
        self._ano_nome=self.ano.get();self.ano.trace_add('write',lambda *a:self.ajustar_ano())
        info=ttk.Label(nova,text='Moeda escolhida não altera os limites fiscais: dados e IRPJ/CSLL são armazenados em reais. Câmbio informado, sem cotação automática. Reforma: controle gerencial; integração somente após confirmação.',wraplength=600)
        info.grid(row=11,column=0,columnspan=3,sticky='ew',pady=6);self.rotulos_quebra.append(info)
        existente.columnconfigure(1,weight=1)
        campo(existente,0,'Arquivo .xlsx',self.arquivo)
        ttk.Button(existente,text='Selecionar…',command=self.escolher_arquivo).grid(row=0,column=2,padx=6)
        ttk.Label(existente,text='Aplicativo de recálculo').grid(row=1,column=0,sticky='w')
        ttk.Combobox(existente,textvariable=self.motor,values=list(MOTORES),state='readonly').grid(row=1,column=1,sticky='ew',pady=6)
        botoes=BarraResponsiva(existente);botoes.grid(row=2,column=0,columnspan=3,sticky='ew',pady=10)
        self.botoes_operacao={}
        for label,acao in [('Abrir planilha','abrir'),('Validar','validar'),('Recalcular e salvar','recalcular'),('Sincronizar regime','sincronizar'),('Limpar entradas…','limpar')]:
            b=ttk.Button(botoes,text=label,command=lambda a=acao:self.executar(a));botoes.adicionar(b)
            self.botoes_operacao[acao]=b;self.acoes.append(b)
        aviso=ttk.Label(existente,text='Antes de modificar, será criado backup automático. Feche o arquivo no Excel. Validar não altera o original. A moeda selecionada é uma apresentação equivalente; cálculos fiscais continuam em reais.',wraplength=600)
        aviso.grid(row=3,column=0,columnspan=3,sticky='ew');self.rotulos_quebra.append(aviso)
        self.painel_relatorio=ttk.Frame(self.paineis)
        self.painel_relatorio.rowconfigure(0,weight=1);self.painel_relatorio.columnconfigure(0,weight=1)
        self.relatorio=ScrolledText(self.painel_relatorio,height=5,wrap='word',state='disabled');self.relatorio.grid(row=0,column=0,sticky='nsew')
        self.relatorio_visivel=False
        statuslabel=ttk.Label(container,textvariable=self.status,wraplength=750);statuslabel.grid(row=3,column=0,sticky='ew',pady=(6,3));self.rotulos_quebra.append(statuslabel)
        self.progresso=ttk.Progressbar(container,mode='indeterminate');self.progresso.grid(row=4,column=0,sticky='ew')
        rodape=ttk.Label(container,text='Preencher/salvar não exige Excel. Validar/recalcular usa Excel desktop ou LibreOffice. Revisão contábil obrigatória.',wraplength=750)
        rodape.grid(row=5,column=0,sticky='ew',pady=(5,0));self.rotulos_quebra.append(rodape)
        container.bind('<Configure>',self.redimensionar)
        self.campo_empresa.focus_set();root.after(100,self.processar_fila)
        self.logger.info('Interface 0.5.0 iniciada; executável=%s; diretório=%s',sys.executable,Path.cwd())
        if os.environ.get('CUSTO_ECF_TESTE_PRONTO'):root.after(300,self.sinalizar_pronto)

    def ajustar_moeda(self):
        if self.moeda.get()=='BRL':
            self.cambio.set('1,000000');self.campo_cambio.configure(state='disabled')
        else:self.campo_cambio.configure(state='normal')

    def ajustar_ano(self):
        from .reforma import fase
        try:
            ano=int(self.ano.get());self.fase_reforma.set(fase(ano))
            anterior=str(pasta_documentos()/f'custo-ecf-{self._ano_nome}.xlsx')
            if self.saida.get()==anterior:self.saida.set(str(pasta_documentos()/f'custo-ecf-{ano}.xlsx'))
            self._ano_nome=str(ano)
        except ValueError:self.fase_reforma.set('Informe um ano-base válido.')

    def redimensionar(self,event=None):
        largura=max(250,self.container.winfo_width()-55)
        for rotulo in self.rotulos_quebra:rotulo.configure(wraplength=largura)

    def alternar_relatorio(self):
        if self.relatorio_visivel:
            self.paineis.forget(self.painel_relatorio);self.botao_relatorio.configure(text='Mostrar relatório')
        else:
            self.paineis.add(self.painel_relatorio,weight=1);self.botao_relatorio.configure(text='Ocultar relatório')
        self.relatorio_visivel=not self.relatorio_visivel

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
            args = (self.empresa.get(), self.cnpj.get(), self.ano.get(), self.estabelecimentos.get(), self.regime.get(), p, self.exemplo.get(), self.moeda.get(), self.cambio.get())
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
        if not self.relatorio_visivel:self.alternar_relatorio()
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
