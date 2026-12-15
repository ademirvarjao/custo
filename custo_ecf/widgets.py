"""Componentes Tk com rolagem e barras que quebram linha ao redimensionar."""
import tkinter as tk
from tkinter import ttk


class BarraResponsiva(ttk.Frame):
    def __init__(self,parent,**kw):
        super().__init__(parent,**kw);self.itens=[];self.ocultos=set();self._agendado=None
        self.bind('<Configure>',self._configurar)
    def adicionar(self,widget):
        self.itens.append(widget);self.after_idle(self.organizar);return widget
    def _configurar(self,event=None):
        if self._agendado:self.after_cancel(self._agendado)
        self._agendado=self.after(40,self.organizar)
    def organizar(self):
        self._agendado=None
        largura=max(self.winfo_width(),100);x=0;y=0;altura=0
        for item in self.itens:
            if item in self.ocultos:
                item.place_forget();continue
            w=item.winfo_reqwidth();h=item.winfo_reqheight()
            if x and x+w>largura:y+=altura+5;x=0;altura=0
            item.place(x=x,y=y,width=w,height=h)
            x+=w+8;altura=max(altura,h)
        self.configure(height=y+altura+3)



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
