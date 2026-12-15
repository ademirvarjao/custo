"""Grade de preenchimento da interface gráfica; apenas entradas são editáveis."""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl.utils import get_column_letter
from .preenchimento import Preenchimento


class Editor(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, padding=10)
        self.app = app
        self.modelo = None
        self.selecao = None
        self.inicial = ''
        self.aba = tk.StringVar()
        self.caminho = tk.StringVar(value='Nenhuma planilha carregada')
        self.resumo = tk.StringVar(value='Carregue uma planilha ou gere uma nova na primeira aba.')
        self.campo_info = tk.StringVar(value='Selecione uma célula verde para preencher.')
        self.valor = tk.StringVar()
        self.filtro = tk.StringVar()
        barra = ttk.Frame(self);barra.pack(fill='x')
        self.botao_carregar = ttk.Button(barra, text='Carregar planilha…', command=self.escolher)
        self.botao_carregar.pack(side='left')
        self.botao_salvar = ttk.Button(barra, text='Salvar preenchimento', command=self.salvar)
        self.botao_salvar.pack(side='left', padx=8)
        self.botao_recarregar = ttk.Button(barra, text='Recarregar do arquivo', command=self.recarregar)
        self.botao_recarregar.pack(side='left')
        self.botao_visual = ttk.Button(barra, text='Atualizar apresentação', command=self.atualizar_visual)
        self.botao_visual.pack(side='left', padx=8)
        ttk.Label(self, textvariable=self.caminho, wraplength=1000).pack(anchor='w', pady=4)
        linha = ttk.Frame(self);linha.pack(fill='x', pady=4)
        ttk.Label(linha, text='Grupo de dados:').pack(side='left')
        self.combo = ttk.Combobox(linha, textvariable=self.aba, state='readonly', width=42)
        self.combo.pack(side='left', padx=6)
        self.combo.bind('<<ComboboxSelected>>', lambda e: self.mostrar())
        ttk.Label(linha, text='Filtrar rótulos:').pack(side='left', padx=(12, 4))
        ttk.Entry(linha, textvariable=self.filtro, width=24).pack(side='left')
        self.filtro.trace_add('write', lambda *a: self.mostrar())
        grade = ttk.Frame(self);grade.pack(fill='both', expand=True)
        grade.rowconfigure(0, weight=1);grade.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(grade, show='tree headings', height=10, selectmode='browse')
        self.tree.grid(row=0, column=0, sticky='nsew')
        sv = ttk.Scrollbar(grade, orient='vertical', command=self.tree.yview)
        sv.grid(row=0, column=1, sticky='ns')
        sh = ttk.Scrollbar(grade, orient='horizontal', command=self.tree.xview)
        sh.grid(row=1, column=0, sticky='ew')
        self.tree.configure(yscrollcommand=sv.set, xscrollcommand=sh.set)
        self.tree.tag_configure('entrada', background='#EDF5E9')
        self.tree.tag_configure('alterada', background='#FFF1CB')
        self.tree.tag_configure('cabecalho', background='#203957', foreground='white')
        self.tree.bind('<ButtonRelease-1>', self.clicar)
        self.tree.bind('<Double-1>', self.clicar)
        self.tree.bind('<Control-v>', lambda e: self.colar())
        ttk.Label(self, textvariable=self.campo_info, wraplength=1000).pack(anchor='w', pady=(7, 2))
        controles = ttk.Frame(self);controles.pack(fill='x')
        self.campo_container = ttk.Frame(controles);self.campo_container.pack(side='left', fill='x', expand=True)
        self.campo = ttk.Entry(self.campo_container, textvariable=self.valor)
        self.campo.pack(fill='x')
        self.botao_aplicar = ttk.Button(controles, text='Aplicar valor', command=self.aplicar)
        self.botao_aplicar.pack(side='left', padx=6)
        self.botao_colar = ttk.Button(controles, text='Colar tabela', command=self.colar)
        self.botao_colar.pack(side='left')
        self.botao_padrao = ttk.Button(controles, text='Usar padrão de custo', command=self.padrao)
        self.botao_padrao.pack(side='left', padx=(6, 0))
        ttk.Label(self, text='Datas: dd/mm/aaaa • Valores: 1.234,56 • Percentuais: 60% ou 0,60 • Células calculadas não são alteradas.\nCole dados tabulados a partir de uma célula de entrada (Ctrl+V na grade ou botão Colar tabela).', wraplength=1050).pack(anchor='w', pady=4)
        ttk.Label(self, textvariable=self.resumo).pack(anchor='w')
        self.botoes = [self.botao_carregar, self.botao_salvar, self.botao_recarregar, self.botao_aplicar, self.botao_colar, self.botao_padrao, self.botao_visual]
        app.acoes.extend(self.botoes)

    def bloquear(self, ocupado):
        self.combo.configure(state='disabled' if ocupado else 'readonly')
        self.campo.configure(state='disabled' if ocupado else 'readonly' if self.selecao and self.modelo.opcoes(*self.selecao) else 'normal')

    @property
    def pendente(self):
        return bool(self.modelo and (self.modelo.pendente or (self.selecao and self.valor.get() != self.inicial)))

    def confirmar_descarte(self):
        return not self.pendente or messagebox.askyesno('Dados não salvos', 'Descartar as alterações não salvas? Use Salvar preenchimento se desejar mantê-las.', parent=self.app.root)

    def escolher(self):
        if self.app.ocupado:
            return
        arquivo = filedialog.askopenfilename(parent=self.app.root, title='Preencher planilha existente', filetypes=[('Planilha Excel', '*.xlsx')])
        if arquivo:
            try:
                self.carregar(arquivo)
            except Exception as exc:
                self.app.exibir_erro(exc)

    def carregar(self, arquivo, confirmar=True):
        if confirmar and not self.confirmar_descarte():
            return
        novo = Preenchimento(arquivo)
        if self.modelo:
            self.modelo.fechar()
        self.modelo = novo
        self.selecao = None
        self.valor.set('');self.inicial = ''
        self.caminho.set(str(novo.arquivo))
        self.app.arquivo.set(str(novo.arquivo))
        self.combo['values'] = list(novo.entradas)
        if self.aba.get() not in novo.entradas:
            self.aba.set(next(iter(novo.entradas)))
        self.mostrar()

    def recarregar(self):
        if self.modelo:
            try:
                self.carregar(self.modelo.arquivo)
            except Exception as exc:
                self.app.exibir_erro(exc)

    def mostrar(self):
        if not self.modelo or self.app.ocupado:
            return
        # O campo em edição permanece aplicado à aba anterior antes de trocar.
        if self.selecao and self.valor.get() != self.inicial:
            if not self.aplicar(atualizar=False):
                self.aba.set(self.selecao[0])
                return
        self.selecao = None;self.valor.set('');self.inicial = ''
        aba = self.aba.get()
        ws = self.modelo.wb[aba]
        colunas = [get_column_letter(c) for c in range(1, ws.max_column+1)]
        self.tree.delete(*self.tree.get_children())
        self.tree['columns'] = colunas
        self.tree.column('#0', width=45, stretch=False);self.tree.heading('#0', text='Linha')
        mensal = ws['B4'].value in ('Jan', 'T1')
        tabela = aba in ('Lancamentos_LALUR', 'Transferencias', 'Recolhimento')
        for c in colunas:
            coluna = ws[f'{c}4'].column
            titulo = ws.cell(4 if mensal else 5, coluna).value if mensal or tabela else c
            self.tree.heading(c, text=str(titulo or c))
            self.tree.column(c, width=320 if c == 'A' and not tabela else 170 if tabela else 125, stretch=False)
        rows = {ws[c].row for c in self.modelo.entradas[aba]}
        for r in list(rows):
            if r > 4 and r-1 not in rows and any(ws.cell(r-1, c).value is not None for c in range(1, ws.max_column+1)):
                rows.add(r-1)
        if any(ws.cell(4, c).value for c in range(1, ws.max_column+1)):
            rows.add(4)
        filtro = self.filtro.get().casefold().strip()
        for r in sorted(rows):
            valores = [self.modelo.valor_exibido(aba, f'{c}{r}') for c in colunas]
            if filtro and filtro not in ' '.join(valores).casefold():
                continue
            alterada = any((aba, f'{c}{r}') in self.modelo.alteracoes for c in colunas)
            entrada = any(f'{c}{r}' in self.modelo.entradas[aba] for c in colunas)
            tag = 'alterada' if alterada else 'entrada' if entrada else 'cabecalho'
            self.tree.insert('', 'end', iid=str(r), text=str(r), values=valores, tags=(tag,))
        self.atualizar_resumo()
        self.campo_info.set('Selecione uma célula de entrada. Linhas amarelas têm alterações ainda não salvas.')

    def atualizar_resumo(self):
        if self.modelo:
            self.resumo.set(f'{len(self.modelo.entradas)} grupos disponíveis • {len(self.modelo.alteracoes)} células alteradas nesta sessão • Salvar cria backup automático.')

    def clicar(self, event):
        if not self.modelo or self.app.ocupado:
            return
        row = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not row or not col or col == '#0':
            return
        letra = self.tree['columns'][int(col[1:])-1]
        self.selecionar(self.aba.get(), f'{letra}{row}')

    def selecionar(self, aba, endereco):
        if self.app.ocupado:
            return False
        try:
            if self.selecao and self.valor.get() != self.inicial and not self.aplicar(atualizar=False):
                return False
            self.modelo.celula(aba, endereco)
            self.selecao = (aba, endereco)
            self.inicial = self.modelo.valor_exibido(aba, endereco)
            self.valor.set(self.inicial)
            opcoes = self.modelo.opcoes(aba, endereco)
            self.campo.destroy()
            self.campo = ttk.Combobox(self.campo_container, textvariable=self.valor, values=opcoes, state='readonly') if opcoes else ttk.Entry(self.campo_container, textvariable=self.valor)
            self.campo.pack(fill='x')
            self.campo.bind('<Return>', lambda e: self.aplicar())
            self.campo.bind('<Tab>', lambda e: self.aplicar())
            self.campo.focus_set()
            if not opcoes:
                self.campo.selection_range(0, 'end')
            c = self.modelo.wb[aba][endereco]
            rotulo = str(self.modelo.wb[aba].cell(c.row, 1).value or '')
            periodo = str(self.tree.heading(self.tree['columns'][c.column-1], 'text'))
            if periodo == c.column_letter:
                periodo = str(self.modelo.wb[aba].cell(4, c.column).value or '')
            self.campo_info.set(f'{rotulo} • {periodo} • {aba} / {endereco} • Tipo: {self.modelo.tipo(aba, endereco)}. Use Aplicar valor ou Enter.')
            return True
        except Exception as exc:
            self.app.exibir_erro(exc)
            return False

    def aplicar(self, atualizar=True):
        if not self.selecao or self.app.ocupado:
            return self.selecao is None
        try:
            aba, endereco = self.selecao
            self.modelo.definir(aba, endereco, self.valor.get())
            self.inicial = self.modelo.valor_exibido(aba, endereco)
            self.valor.set(self.inicial)
            if atualizar:
                self.atualizar_linha(aba, endereco)
            self.atualizar_resumo()
            self.app.ultimo_erro = None
            self.app.status.set('Valor aplicado no editor. Use Salvar preenchimento para gravar.')
            return True
        except Exception as exc:
            self.app.exibir_erro(exc)
            return False

    def atualizar_linha(self, aba, endereco):
        if aba != self.aba.get():
            return
        r = str(self.modelo.wb[aba][endereco].row)
        if self.tree.exists(r):
            self.tree.item(r, values=[self.modelo.valor_exibido(aba, f'{c}{r}') for c in self.tree['columns']], tags=('alterada',))

    def colar(self):
        if not self.selecao or self.app.ocupado:
            return
        try:
            aba, endereco = self.selecao
            n = self.modelo.colar(aba, endereco, self.clipboard_get())
            self.inicial = self.modelo.valor_exibido(aba, endereco)
            self.valor.set(self.inicial)
            self.mostrar()
            self.app.status.set(f'{n} valores colados. Use Salvar preenchimento para gravar.')
        except Exception as exc:
            self.app.exibir_erro(exc)
        return 'break'

    def padrao(self):
        if not self.selecao or self.app.ocupado:
            return
        try:
            aba, endereco = self.selecao
            self.modelo.usar_padrao(aba, endereco)
            self.inicial = self.modelo.valor_exibido(aba, endereco);self.valor.set(self.inicial)
            self.atualizar_linha(aba, endereco);self.atualizar_resumo()
        except Exception as exc:
            self.app.exibir_erro(exc)

    def atualizar_visual(self):
        if not self.modelo or self.app.ocupado or not self.aplicar():
            return
        if not messagebox.askyesno('Atualizar apresentação', 'Aplicar o novo visual e salvar esta planilha, incluindo preenchimentos pendentes? Será criado backup antes de substituir o arquivo.', parent=self.app.root):
            return
        modelo = self.modelo
        def trabalho():
            from .interface import Resultado
            modelo.atualizar_visual()
            copia = modelo.salvar()
            return Resultado('Apresentação atualizada.', f'Arquivo: {modelo.arquivo}\nBackup: {copia}')
        self.app.iniciar(trabalho, 'Atualizando apresentação…', depois=lambda: self.carregar(modelo.arquivo, confirmar=False))

    def salvar(self):
        if not self.modelo or self.app.ocupado or not self.aplicar():
            return
        if not self.modelo.pendente:
            self.app.status.set('Não há alterações para salvar.')
            return
        modelo = self.modelo
        # A edição é bloqueada enquanto o modelo é serializado em background.
        def trabalho():
            from .interface import Resultado
            copia = modelo.salvar()
            return Resultado('Preenchimento salvo.', f'Arquivo: {modelo.arquivo}\nBackup: {copia}\nRecalcule para atualizar os resultados.')
        self.app.iniciar(trabalho, 'Salvando preenchimento…', depois=lambda: self.carregar(modelo.arquivo, confirmar=False))
