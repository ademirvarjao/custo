"""Componentes Tk com rolagem e barras que quebram linha ao redimensionar."""
import tkinter as tk
from tkinter import ttk


class BarraResponsiva(ttk.Frame):
    def __init__(self,parent,**kw):
        super().__init__(parent,**kw);self.itens=[];self._agendado=None
        self.bind('<Configure>',self._configurar)
    def adicionar(self,widget):
        self.itens.append(widget);self.after_idle(self.organizar);return widget
    def _configurar(self,event=None):
        if self._agendado:self.after_cancel(self._agendado)
        self._agendado=self.after(40,self.organizar)
    def organizar(self):
        self._agendado=None
        largura=max(self.winfo_width(),100);x=0;linha=0;col=0
        for item in self.itens:
            tamanho=item.winfo_reqwidth()+8
            if x and x+tamanho>largura:linha+=1;x=0;col=0
            item.grid(row=linha,column=col,sticky='w',padx=(0,8),pady=3)
            x+=tamanho;col+=1


class FormularioRolavel(ttk.Frame):
    def __init__(self,parent):
        super().__init__(parent)
        self.columnconfigure(0,weight=1);self.rowconfigure(0,weight=1)
        self.canvas=tk.Canvas(self,highlightthickness=0)
        self.canvas.grid(row=0,column=0,sticky='nsew')
        barra=ttk.Scrollbar(self,orient='vertical',command=self.canvas.yview);barra.grid(row=0,column=1,sticky='ns')
        self.canvas.configure(yscrollcommand=barra.set)
        self.conteudo=ttk.Frame(self.canvas,padding=12)
        self.janela=self.canvas.create_window(0,0,window=self.conteudo,anchor='nw')
        self.conteudo.bind('<Configure>',lambda e:self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<Configure>',lambda e:self.canvas.itemconfigure(self.janela,width=e.width))
        self.canvas.bind('<MouseWheel>',lambda e:self.canvas.yview_scroll(-int(e.delta/120),'units'))
