# -*- coding: utf-8 -*-
"""
Paleta clara compartilhada pelas janelas do Gerador de Plano Alimentar
(interface completa e assistente em passos).

Tons quentes, combinando com o rosa do modelo do plano. Usa o tema "clam" do
Tkinter em todos os sistemas: o tema padrão do Windows ("vista") ignora as cores
de fundo de botões e campos.
"""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk

FUNDO = "#FFFCFA"        # fundo das telas: quase branco, levemente quente
CAMPO = "#FFFFFF"        # campos, listas e caixas de texto
BORDA = "#E8D6D9"        # contornos suaves
FAIXA = "#FFEBEB"        # faixas de destaque e títulos de tabelas
TEXTO = "#3A3A3A"
TITULO = "#5A2A3A"       # títulos (tom vinho)
DICA = "#7A7070"
DESTAQUE = "#B0476A"     # botões principais e passo atual
DESTAQUE_HOVER = "#963A59"
SELECAO = "#F7D9E3"      # item selecionado nas listas
BOTAO = "#FBEFF2"        # botões secundários
BOTAO_HOVER = "#F6DDE4"
TRILHO = "#F3E6E8"       # trilho de barras de rolagem e de progresso
SUCESSO = "#1B7F3B"
AVISO = "#9A6700"
ERRO = "#B00020"
INATIVO = "#9A9A9A"

# Estilos de botão principal (rosa com texto branco): nome -> (fonte, espaçamento)
BOTOES_PRINCIPAIS = {
    "Grande.TButton": (("Segoe UI", 11, "bold"), (18, 10)),
    "Avancar.TButton": (("Segoe UI", 10, "bold"), (16, 5)),
    "Gerar.TButton": (("Segoe UI", 10, "bold"), (14, 6)),
}


def aplicar(janela: tk.Tk) -> ttk.Style:
    """Aplica a paleta clara à janela e a todos os widgets ttk."""
    st = ttk.Style(janela)
    st.theme_use("clam")
    janela.configure(background=FUNDO)
    st.configure(".", background=FUNDO, foreground=TEXTO, font=("Segoe UI", 10),
                 bordercolor=BORDA, lightcolor=FUNDO, darkcolor=FUNDO, troughcolor=TRILHO,
                 focuscolor=SELECAO, selectbackground=SELECAO, selectforeground=TEXTO)
    st.configure("Titulo.TLabel", font=("Segoe UI", 14, "bold"), foreground=TITULO)
    st.configure("Texto.TLabel", font=("Segoe UI", 10))
    st.configure("Dica.TLabel", foreground=DICA)
    st.configure("Aviso.TLabel", foreground=AVISO)

    # Botões comuns: rosado bem suave com contorno visível
    st.configure("TButton", background=BOTAO, bordercolor="#D9BCC4", lightcolor=BOTAO,
                 darkcolor=BOTAO, foreground=TITULO, padding=(10, 4))
    st.map("TButton", background=[("disabled", FUNDO), ("active", BOTAO_HOVER)],
           lightcolor=[("active", BOTAO_HOVER)], darkcolor=[("active", BOTAO_HOVER)],
           bordercolor=[("disabled", BORDA)], foreground=[("disabled", "#B8AFAF")])
    st.configure("Nav.TButton", padding=(14, 5))
    for estilo, (fonte, pad) in BOTOES_PRINCIPAIS.items():
        st.configure(estilo, background=DESTAQUE, foreground="white", bordercolor=DESTAQUE,
                     lightcolor=DESTAQUE, darkcolor=DESTAQUE, font=fonte, padding=pad)
        st.map(estilo, background=[("disabled", "#D9B8C3"), ("active", DESTAQUE_HOVER)],
               foreground=[("disabled", "white")],
               lightcolor=[("active", DESTAQUE_HOVER)], darkcolor=[("active", DESTAQUE_HOVER)])

    # Campos
    st.configure("TEntry", fieldbackground=CAMPO, bordercolor=BORDA, padding=3)
    st.map("TEntry", bordercolor=[("focus", DESTAQUE)], lightcolor=[("focus", CAMPO)])
    for w in ("TCombobox", "TSpinbox"):
        st.configure(w, fieldbackground=CAMPO, background=BOTAO, arrowcolor=TITULO,
                     bordercolor=BORDA, lightcolor=CAMPO, darkcolor=CAMPO)
        st.map(w, fieldbackground=[("readonly", CAMPO)], background=[("active", BOTAO_HOVER)],
               bordercolor=[("focus", DESTAQUE)])
    for w in ("TRadiobutton", "TCheckbutton"):
        st.configure(w, background=FUNDO, indicatorbackground=CAMPO,
                     indicatorforeground=DESTAQUE, upperbordercolor=BORDA,
                     lowerbordercolor=BORDA)
        st.map(w, background=[("active", FUNDO)],
               indicatorbackground=[("pressed", SELECAO), ("selected", CAMPO)])

    # Tabelas, abas e molduras
    st.configure("Treeview", background=CAMPO, fieldbackground=CAMPO, bordercolor=BORDA,
                 rowheight=24)
    st.map("Treeview", background=[("selected", SELECAO)], foreground=[("selected", TEXTO)])
    st.configure("Treeview.Heading", background=FAIXA, bordercolor=BORDA,
                 font=("Segoe UI", 10, "bold"), relief="flat")
    st.map("Treeview.Heading", background=[("active", "#FADDE3")])
    st.configure("TNotebook", background=FUNDO, bordercolor=BORDA, tabmargins=(2, 4, 2, 0))
    st.configure("TNotebook.Tab", background=BOTAO, foreground=DICA, bordercolor=BORDA,
                 lightcolor=BOTAO, padding=(12, 5), font=("Segoe UI", 10))
    st.map("TNotebook.Tab", background=[("selected", FUNDO), ("active", BOTAO_HOVER)],
           foreground=[("selected", TITULO)], lightcolor=[("selected", FUNDO)],
           font=[("selected", ("Segoe UI", 10, "bold"))])
    st.configure("TLabelframe", background=FUNDO, bordercolor=BORDA, lightcolor=FUNDO,
                 darkcolor=FUNDO)
    st.configure("TLabelframe.Label", background=FUNDO, foreground=TITULO,
                 font=("Segoe UI", 10, "bold"))
    st.configure("TPanedwindow", background=FUNDO)
    st.configure("Sash", background=FUNDO, sashthickness=6, gripcount=0)
    st.configure("TProgressbar", background=DESTAQUE, bordercolor=BORDA,
                 lightcolor=DESTAQUE, darkcolor=DESTAQUE)
    st.configure("TScrollbar", background=TRILHO, arrowcolor="#8A7A7E", bordercolor=BORDA)
    st.configure("TSeparator", background=BORDA)
    return st


def caixa(widget: tk.Widget) -> None:
    """Aparência clara para widgets tk clássicos (Listbox, Text, ScrolledText)."""
    widget.configure(background=CAMPO, foreground=TEXTO, relief=tk.FLAT, borderwidth=4,
                     highlightthickness=1, highlightbackground=BORDA, highlightcolor=DESTAQUE,
                     selectbackground=SELECAO, selectforeground=TEXTO)
    if isinstance(widget, tk.Text):
        widget.configure(insertbackground=TEXTO)
    barra = getattr(widget, "vbar", None)  # ScrolledText
    if barra is not None:
        barra.configure(background=TRILHO, troughcolor=FUNDO, activebackground=BORDA,
                        relief=tk.FLAT, borderwidth=0)
