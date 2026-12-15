"""Grade de preenchimento da interface gráfica; apenas entradas são editáveis."""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl.utils import get_column_letter
from .preenchimento import Preenchimento


class Editor(ttk.Frame):
    def __init__(self,parent,app):
        from .widgets import BarraResponsiva
        super().__init__(parent,padding=8)
        self.app=app;self.modelo=None;self.selecao=None;self.inicial=''
        self.aba=tk.StringVar();self.caminho=tk.StringVar(value='Nenhuma planilha carregada')
        self.resumo=tk.StringVar(value='Carregue ou gere uma planilha.')
        self.campo_info=tk.StringVar(value='Selecione uma célula verde para preencher.')
        self.valor=tk.StringVar();self.filtro=tk.StringVar()
        self.columnconfigure(0,weight=1);self.rowconfigure(3,weight=1)
        barra=BarraResponsiva(self);self.barra=barra;self.compacto=None;barra.grid(row=0,column=0,sticky='ew')
        self.botoes=[]
        for atributo,texto,comando in [('botao_carregar','Carregar…',self.escolher),('botao_salvar','Salvar preenchimento',self.salvar),('botao_recarregar','Recarregar',self.recarregar),('botao_visual','Atualizar apresentação',self.atualizar_visual),('botao_moeda','Moeda e câmbio…',self.abrir_moeda)]:
            b=ttk.Button(barra,text=texto,command=comando);barra.adicionar(b);setattr(self,atributo,b);self.botoes.append(b)
        self.mais=ttk.Menubutton(barra,text='Mais…')
        menu=tk.Menu(self.mais,tearoff=False);menu.add_command(label='Recarregar',command=self.recarregar);menu.add_command(label='Atualizar apresentação',command=self.atualizar_visual)
        self.mais.configure(menu=menu);barra.adicionar(self.mais);barra.ocultos.add(self.mais);self.botoes.append(self.mais)
        self.rotulos=[]
        pathlabel=ttk.Label(self,textvariable=self.caminho,wraplength=1000);pathlabel.grid(row=1,column=0,sticky='ew',pady=2);self.rotulos.append(pathlabel);self.rotulo_caminho=pathlabel
        linha=ttk.Frame(self);linha.grid(row=2,column=0,sticky='ew',pady=3);linha.columnconfigure(1,weight=3);linha.columnconfigure(3,weight=1)
        ttk.Label(linha,text='Grupo:').grid(row=0,column=0,sticky='w')
        self.combo=ttk.Combobox(linha,textvariable=self.aba,state='readonly',width=26);self.combo.grid(row=0,column=1,sticky='ew',padx=5)
        self.combo.bind('<<ComboboxSelected>>',lambda e:self.mostrar())
        ttk.Label(linha,text='Filtrar:').grid(row=0,column=2,sticky='w')
        ttk.Entry(linha,textvariable=self.filtro,width=14).grid(row=0,column=3,sticky='ew')
        self.filtro.trace_add('write',lambda *a:self.mostrar())
        grade=ttk.Frame(self);grade.grid(row=3,column=0,sticky='nsew')
        grade.rowconfigure(0,weight=1);grade.columnconfigure(0,weight=1)
        self.tree=ttk.Treeview(grade,show='tree headings',height=5,selectmode='browse');self.tree.grid(row=0,column=0,sticky='nsew')
        sv=ttk.Scrollbar(grade,orient='vertical',command=self.tree.yview);sv.grid(row=0,column=1,sticky='ns')
        sh=ttk.Scrollbar(grade,orient='horizontal',command=self.tree.xview);sh.grid(row=1,column=0,sticky='ew')
        self.tree.configure(yscrollcommand=sv.set,xscrollcommand=sh.set)
        self.tree.tag_configure('entrada',background='#EDF5E9');self.tree.tag_configure('alterada',background='#FFF1CB');self.tree.tag_configure('cabecalho',background='#203957',foreground='white')
        self.tree.bind('<ButtonRelease-1>',self.clicar);self.tree.bind('<Double-1>',self.clicar);self.tree.bind('<Control-v>',lambda e:self.colar())
        rotulo=ttk.Label(self,textvariable=self.campo_info,wraplength=1000);rotulo.grid(row=4,column=0,sticky='ew',pady=3);self.rotulos.append(rotulo);self.rotulo_campo=rotulo
        controles=ttk.Frame(self);controles.grid(row=5,column=0,sticky='ew');controles.columnconfigure(0,weight=1)
        self.campo_container=ttk.Frame(controles);self.campo_container.grid(row=0,column=0,sticky='ew')
        self.campo=ttk.Entry(self.campo_container,textvariable=self.valor);self.campo.pack(fill='x')
        self.botao_aplicar=ttk.Button(controles,text='Aplicar valor',command=self.aplicar);self.botao_aplicar.grid(row=0,column=1,padx=(6,0));self.botoes.append(self.botao_aplicar)
        ferramentas=BarraResponsiva(self);ferramentas.grid(row=6,column=0,sticky='ew',pady=2)
        for atributo,texto,comando in [('botao_colar','Colar tabela',self.colar),('botao_padrao','Padrão de custo',self.padrao),('botao_reforma','Preparar reforma…',self.preparar_reforma)]:
            b=ttk.Button(ferramentas,text=texto,command=comando);ferramentas.adicionar(b);setattr(self,atributo,b);self.botoes.append(b)
        dica=ttk.Label(self,text='Datas: dd/mm/aaaa • Percentuais: 60% • Moeda escolhida: veja resumo. Amarelo = não salvo.',wraplength=1000);dica.grid(row=7,column=0,sticky='ew');self.rotulos.append(dica);self.rotulo_dica=dica
        resumo=ttk.Label(self,textvariable=self.resumo,wraplength=1000);resumo.grid(row=8,column=0,sticky='ew');self.rotulos.append(resumo)
        self.bind('<Configure>',self.redimensionar)
        app.acoes.extend(self.botoes)

    def redimensionar(self,event=None):
        largura=max(200,self.winfo_width()-25)
        compacto=self.winfo_height()<500
        if compacto!=self.compacto:
            self.compacto=compacto
            self.barra.ocultos={self.botao_recarregar,self.botao_visual} if compacto else {self.mais}
            self.barra.organizar()
        for label in self.rotulos:label.configure(wraplength=largura)
        for label in (self.rotulo_caminho,self.rotulo_dica,self.rotulo_campo):
            if self.winfo_height()<500:label.grid_remove()
            else:label.grid()

    def abrir_moeda(self):
        if not self.modelo or self.app.ocupado or not self.aplicar():return
        from .moedas import MOEDAS,configuracao,formatar_numero
        codigo,taxa=configuracao(self.modelo.wb)
        janela=tk.Toplevel(self);janela.title('Moeda de preenchimento e relatório');janela.transient(self.app.root)
        janela.columnconfigure(1,weight=1);janela.minsize(480,240)
        codigo_var=tk.StringVar(value=codigo);taxa_var=tk.StringVar(value=formatar_numero(taxa,6))
        ttk.Label(janela,text='Moeda:').grid(row=0,column=0,padx=12,pady=12)
        ttk.Combobox(janela,textvariable=codigo_var,values=list(MOEDAS),state='readonly').grid(row=0,column=1,sticky='ew',padx=12)
        ttk.Label(janela,text='BRL por 1 unidade:').grid(row=1,column=0,padx=12,pady=8)
        ttk.Entry(janela,textvariable=taxa_var).grid(row=1,column=1,sticky='ew',padx=12)
        ttk.Label(janela,text='A apuração fiscal e os valores armazenados continuam em reais. A apresentação usa câmbio informado, sem cotação automática. Para BRL, use 1.',wraplength=440).grid(row=2,column=0,columnspan=2,padx=12,pady=10)
        def aplicar():
            try:
                from .preenchimento import numero_brasileiro
                self.modelo.escolher_moeda(codigo_var.get(),numero_brasileiro(taxa_var.get()))
                self.selecao=None;self.valor.set('');self.inicial='';self.mostrar()
                self.app.status.set('Moeda ajustada. Salve o preenchimento para persistir a escolha.');janela.destroy()
            except Exception as exc:messagebox.showerror('Moeda/câmbio inválido',str(exc),parent=janela)
        botao=ttk.Button(janela,text='Aplicar moeda',command=aplicar);botao.grid(row=3,column=0,columnspan=2,pady=10)
        # Controles expostos para o autoteste nativo do binário.
        self.dialogo_moeda=(janela,codigo_var,taxa_var,botao)

    def preparar_reforma(self):
        if not self.modelo or self.app.ocupado or not self.aplicar():return
        if 'Reforma_Modo' in self.modelo.wb.defined_names:
            self.aba.set(next(n for n in self.modelo.entradas if n.startswith('Entradas_Reforma_')));self.mostrar();return
        if not messagebox.askyesno('Preparar reforma','Acrescentar controles gerenciais CBS/IBS/IS a este arquivo antigo? Dados e fórmulas originais serão preservados. A integração automática ficará desativada; para integrá-los, gere um novo modelo.',parent=self.app.root):return
        try:
            self.modelo.preparar_reforma();self.combo['values']=list(self.modelo.entradas);self.mostrar()
            self.app.status.set('Controles informativos adicionados. Use Salvar preenchimento; será criado backup.')
        except Exception as exc:self.app.exibir_erro(exc)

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
            from .moedas import configuracao,formatar_numero
            codigo,taxa=configuracao(self.modelo.wb)
            self.resumo.set(f'Moeda: {codigo} • BRL/unidade: {formatar_numero(taxa,6)} • {len(self.modelo.alteracoes)} células alteradas • Base fiscal BRL • Backup ao salvar.')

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
