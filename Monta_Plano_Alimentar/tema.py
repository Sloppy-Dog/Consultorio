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
    if VARIANTE == "metalico":
        aplicar_metalico(janela, st)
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


# --------------------------------------------------------------------------- #
# Variante "rosé metálico": botões com o degradê rosa metálico do modelo
# (letras "Josy Barbosa", asas e ondas da capa). Só o fundo dos botões muda.
# --------------------------------------------------------------------------- #
# Paradas do degradê (posição de 0 a 1, de cima para baixo -> cor), medidas nas
# imagens do modelo: escuro em cima, brilho no meio, escurecendo embaixo.
METAL_PRINCIPAL = ((0.0, "#A87771"), (0.18, "#BC8B85"), (0.42, "#E9B8AD"),
                   (0.55, "#F0BFB9"), (0.75, "#D5A49E"), (1.0, "#BF8E80"))
# Versão suave (ondas dos cantos) para os botões secundários
METAL_SUAVE = ((0.0, "#E9C2BD"), (0.45, "#FBE6E3"), (0.6, "#FDEDEB"), (1.0, "#EBC3BE"))
METAL_TEXTO = "#4A1E2C"       # texto dos botões (vinho escuro, legível no degradê)
METAL_BORDA = "#A8746E"
METAL_BORDA_SUAVE = "#D6AAA4"
RAIO = 5                      # cantos arredondados (px)

VARIANTE = "claro"            # "claro" ou "metalico" (definido ao abrir a janela)


def variante_da_linha_de_comando(argv: list[str]) -> list[str]:
    """Lê --metalico dos argumentos e devolve os demais argumentos."""
    global VARIANTE
    if "--metalico" in argv:
        VARIANTE = "metalico"
    return [a for a in argv if a != "--metalico"]


def _rgb(hexa: str) -> tuple[int, int, int]:
    hexa = hexa.lstrip("#")
    return int(hexa[0:2], 16), int(hexa[2:4], 16), int(hexa[4:6], 16)


def _cor_no_degrade(paradas, t: float, clarear: float = 0.0) -> str:
    """Cor do degradê na posição t (0-1). clarear > 0 clareia, < 0 escurece."""
    for (t0, c0), (t1, c1) in zip(paradas, paradas[1:]):
        if t <= t1:
            f = 0 if t1 == t0 else (t - t0) / (t1 - t0)
            break
    else:
        (t0, c0), (t1, c1), f = paradas[-2], paradas[-1], 1.0
    a, b = _rgb(c0), _rgb(c1)
    cor = [x + (y - x) * f for x, y in zip(a, b)]
    if clarear > 0:
        cor = [x + (255 - x) * clarear for x in cor]
    elif clarear < 0:
        cor = [x * (1 + clarear) for x in cor]
    return "#%02X%02X%02X" % tuple(max(0, min(255, round(x))) for x in cor)


def _desbotar(hexa: str) -> str:
    """Versão clara e acinzentada (botão desativado)."""
    r, g, b = _rgb(hexa)
    m = (r + g + b) / 3
    return "#%02X%02X%02X" % tuple(round(255 - (255 - (x * 0.35 + m * 0.65)) * 0.45)
                                  for x in (r, g, b))


def _imagem_degrade(janela, altura: int, paradas, borda: str, clarear: float = 0.0,
                    inverter: bool = False, desbotado: bool = False) -> tk.PhotoImage:
    """Imagem pequena (largura fixa) com o degradê vertical, borda e cantos arredondados."""
    largura = 2 * RAIO + 4
    img = tk.PhotoImage(master=janela, width=largura, height=altura)
    for y in range(altura):
        t = y / max(1, altura - 1)
        cor = _cor_no_degrade(paradas, 1 - t if inverter else t, clarear)
        linha_borda = y in (0, altura - 1)
        if desbotado:
            cor = _desbotar(cor)
        cor_borda = _desbotar(borda) if desbotado else borda
        img.put("{" + " ".join([cor_borda if linha_borda else cor] * largura) + "}", to=(0, y))
        img.put(cor_borda, to=(0, y))
        img.put(cor_borda, to=(largura - 1, y))
    # cantos arredondados: pixels fora do raio ficam transparentes
    for cy in range(RAIO):
        for cx in range(RAIO):
            dx, dy = RAIO - cx - 0.5, RAIO - cy - 0.5
            if dx * dx + dy * dy > RAIO * RAIO:
                for x, y in ((cx, cy), (largura - 1 - cx, cy), (cx, altura - 1 - cy),
                             (largura - 1 - cx, altura - 1 - cy)):
                    img.transparency_set(x, y, True)
            elif dx * dx + dy * dy > (RAIO - 1.2) ** 2:  # contorno do canto
                cor_borda = _desbotar(borda) if desbotado else borda
                for x, y in ((cx, cy), (largura - 1 - cx, cy), (cx, altura - 1 - cy),
                             (largura - 1 - cx, altura - 1 - cy)):
                    img.put(cor_borda, to=(x, y))
    return img


def _botao_metalico(janela, st: ttk.Style, estilo: str, fonte, pad, paradas, borda) -> None:
    """Cria o estilo de botão 'estilo' com fundo em degradê (imagens geradas na hora)."""
    from tkinter import font as tkfont
    f = tkfont.Font(root=janela, font=fonte)
    pad_y = pad[1] if isinstance(pad, (tuple, list)) and len(pad) > 1 else 4
    altura = f.metrics("linespace") + 2 * pad_y + 4  # altura do botão (fundo sem esticar)
    imgs = {
        "normal": _imagem_degrade(janela, altura, paradas, borda),
        "active": _imagem_degrade(janela, altura, paradas, borda, clarear=0.18),
        "pressed": _imagem_degrade(janela, altura, paradas, borda, clarear=-0.06, inverter=True),
        "disabled": _imagem_degrade(janela, altura, paradas, borda, desbotado=True),
    }
    janela._imagens_tema = getattr(janela, "_imagens_tema", []) + list(imgs.values())
    elemento = f"{estilo}.fundo"
    if elemento not in st.element_names():
        meio = altura // 2 - 1
        st.element_create(elemento, "image", imgs["normal"],
                          ("disabled", imgs["disabled"]), ("pressed", imgs["pressed"]),
                          ("active", imgs["active"]),
                          border=(RAIO + 1, meio, RAIO + 1, altura - meio - 2),
                          padding=(2, 2, 2, 2),  # o espaço interno vem do 'padding' do estilo
                          sticky="nsew")
    st.layout(estilo, [(elemento, {"sticky": "nsew", "children": [
        ("Button.padding", {"sticky": "nsew", "children": [
            ("Button.label", {"sticky": "nsew"})]})]})])
    # background = cor da tela: aparece nos cantos arredondados (transparentes)
    st.configure(estilo, font=fonte, padding=pad, foreground=METAL_TEXTO, anchor="center",
                 background=FUNDO)
    st.map(estilo, foreground=[("disabled", "#A99A9C")], background=[])


def aplicar_metalico(janela: tk.Tk, st: ttk.Style) -> None:
    """Troca o fundo de todos os botões pelo degradê rosa metálico do modelo."""
    _botao_metalico(janela, st, "TButton", ("Segoe UI", 10), (10, 4), METAL_SUAVE,
                    METAL_BORDA_SUAVE)
    _botao_metalico(janela, st, "Nav.TButton", ("Segoe UI", 10), (14, 5), METAL_SUAVE,
                    METAL_BORDA_SUAVE)
    for estilo, (fonte, pad) in BOTOES_PRINCIPAIS.items():
        _botao_metalico(janela, st, estilo, fonte, pad, METAL_PRINCIPAL, METAL_BORDA)
