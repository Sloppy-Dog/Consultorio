# -*- coding: utf-8 -*-
"""
Interface gráfica do Gerador de Plano Alimentar (versão 5)
==========================================================

Janela para:
  1) escolher um ou mais PDFs "Plano alimentar ativo" do Dietbox;
  2) revisar e editar o plano antes de gerar (paciente, data, refeições e opções);
  3) escolher a formatação (fonte, redução automática, cor do cabeçalho, "OU");
  4) escolher a saída (Word e/ou PDF, pasta, modelo, nome do arquivo).

As preferências de formatação e de saída são lembradas entre um uso e outro
(arquivo preferencias.json, nesta pasta).

Uso:  python interface.py   (ou duplo clique em "Gerar Plano Alimentar.bat")
"""
from __future__ import annotations

import json
import os
import queue
import re
import subprocess
import sys
import threading
from dataclasses import asdict
from pathlib import Path

# Com pythonw.exe (sem console) não existe stdout/stderr; alguns módulos
# (ex.: a barra de progresso do docx2pdf) escrevem neles e falhariam.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import gerar_plano as gp
import tema
from gerar_plano import Formato, Opcao, Plano, Refeicao

ARQ_PREFERENCIAS = gp.BASE_DIR / "preferencias.json"
RE_HORARIO = re.compile(r"^\d{1,2}:\d{2}$")
BULLET = "• "

SAIDAS = {"ambos": "Word e PDF", "word": "Somente Word", "pdf": "Somente PDF"}


# --------------------------------------------------------------------------- #
# Preferências
# --------------------------------------------------------------------------- #
def preferencias_padrao() -> dict:
    return {
        "formato": asdict(Formato()),
        "saida": "ambos",
        "pasta_saida": "",
        "modelo": "",
        "padrao_nome": gp.NOME_ARQUIVO_PADRAO,
        "abrir_pasta": True,
        "abrir_pdf": False,
        "ultima_pasta_pdfs": "",
    }


def carregar_preferencias() -> dict:
    prefs = preferencias_padrao()
    try:
        salvas = json.loads(ARQ_PREFERENCIAS.read_text(encoding="utf-8"))
        prefs["formato"].update(salvas.pop("formato", {}) or {})
        prefs.update({k: v for k, v in salvas.items() if k in prefs})
    except (OSError, ValueError, AttributeError, TypeError):
        pass
    return prefs


def salvar_preferencias(prefs: dict) -> None:
    try:
        ARQ_PREFERENCIAS.write_text(json.dumps(prefs, ensure_ascii=False, indent=2),
                                    encoding="utf-8")
    except OSError:
        pass  # lembrar as preferências é só uma conveniência


def abrir_arquivo(caminho: Path) -> None:
    """Abre um arquivo ou pasta com o programa padrão do sistema."""
    try:
        if sys.platform == "win32":
            os.startfile(caminho)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(caminho)])
        else:
            subprocess.Popen(["xdg-open", str(caminho)], stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL)
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# Janela principal
# --------------------------------------------------------------------------- #
class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"Montar Plano Alimentar – versão {gp.VERSAO}")
        self.geometry("1200x780")
        self.minsize(980, 640)

        self.prefs = carregar_preferencias()
        self.arquivos: list[Path] = []          # PDFs na lista
        self.planos: dict[Path, Plano] = {}     # planos lidos (e possivelmente editados)
        self.editados: set[Path] = set()
        self.atual: Path | None = None          # PDF em edição
        self.ref_idx: int | None = None         # refeição selecionada
        self.op_idx: int | None = None          # opção selecionada
        self._carregando = False                # evita gravar enquanto preenche os campos
        self.fila_log: queue.Queue = queue.Queue()
        self.gerando = False

        self._estilo()
        self._montar_tela()
        self._aplicar_preferencias()
        self.protocol("WM_DELETE_WINDOW", self._fechar)
        self.after(100, self._ler_fila_log)
        self.after(50, self._posicionar_divisores)

    def _posicionar_divisores(self) -> None:
        self.update_idletasks()
        self.painel_raiz.sashpos(0, 300)
        self.painel_edicao.sashpos(0, 350)

    # ------------------------------------------------------------------ layout
    def _estilo(self) -> None:
        st = tema.aplicar(self)  # paleta clara, a mesma do assistente
        st.configure("Titulo.TLabel", font=("Segoe UI", 11, "bold"))

    def _montar_tela(self) -> None:
        # --- rodapé: log e botões ---
        rod = ttk.Frame(self, padding=(8, 0, 8, 8))
        rod.pack(fill=tk.X, side=tk.BOTTOM)
        self.txt_log = ScrolledText(rod, height=6, state=tk.DISABLED, font=("Consolas", 9),
                                    wrap=tk.WORD)
        self.txt_log.pack(fill=tk.X, side=tk.TOP, pady=(6, 6))
        tema.caixa(self.txt_log)
        self.txt_log.tag_configure("erro", foreground=tema.ERRO)
        self.txt_log.tag_configure("aviso", foreground=tema.AVISO)
        self.txt_log.tag_configure("ok", foreground=tema.SUCESSO)
        botoes = ttk.Frame(rod)
        botoes.pack(fill=tk.X, side=tk.BOTTOM)
        self.lbl_status = ttk.Label(botoes, text="Adicione um PDF do Dietbox para começar.")
        self.lbl_status.pack(side=tk.LEFT)
        self.bt_todos = ttk.Button(botoes, text="Gerar todos", command=lambda: self.gerar(True))
        self.bt_todos.pack(side=tk.RIGHT)
        self.bt_gerar = ttk.Button(botoes, text="Gerar plano selecionado", style="Gerar.TButton",
                                   command=lambda: self.gerar(False))
        self.bt_gerar.pack(side=tk.RIGHT, padx=6)
        ttk.Button(botoes, text="Abrir pasta de saída", command=self._abrir_saida).pack(
            side=tk.RIGHT, padx=6)

        raiz = self.painel_raiz = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        raiz.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8, 4))

        # --- coluna esquerda: arquivos ---
        esq = ttk.Frame(raiz, padding=4)
        raiz.add(esq, weight=1)
        esq.configure(width=250)
        ttk.Label(esq, text="PDFs do Dietbox", style="Titulo.TLabel").pack(anchor=tk.W)
        bt = ttk.Frame(esq)
        bt.pack(fill=tk.X, pady=4)
        for txt, cmd in (("+ PDFs…", self.adicionar_pdfs), ("+ Pasta…", self.adicionar_pasta),
                         ("Remover", self.remover_pdf)):
            ttk.Button(bt, text=txt, command=cmd, width=8).pack(side=tk.LEFT, fill=tk.X,
                                                                 expand=True, padx=1)
        self.lst_arquivos = tk.Listbox(esq, exportselection=False, activestyle="none", width=30)
        tema.caixa(self.lst_arquivos)
        self.lst_arquivos.pack(fill=tk.BOTH, expand=True)
        self.lst_arquivos.bind("<<ListboxSelect>>", lambda e: self._selecionar_arquivo())
        ttk.Label(esq, text="✎ = plano editado", style="Dica.TLabel").pack(anchor=tk.W, pady=(2, 0))

        # --- coluna direita: abas ---
        dir_ = ttk.Frame(raiz, padding=4)
        raiz.add(dir_, weight=4)
        self.abas = ttk.Notebook(dir_)
        self.abas.pack(fill=tk.BOTH, expand=True)
        self._aba_editar()
        self._aba_formatacao()
        self._aba_saida()

    def _aba_editar(self) -> None:
        aba = ttk.Frame(self.abas, padding=8)
        self.abas.add(aba, text="  Revisar e editar  ")

        topo = ttk.Frame(aba)
        topo.pack(fill=tk.X)
        ttk.Label(topo, text="Paciente:").pack(side=tk.LEFT)
        self.var_paciente = tk.StringVar()
        ttk.Entry(topo, textvariable=self.var_paciente, width=40).pack(side=tk.LEFT, padx=(4, 16))
        ttk.Label(topo, text="Data:").pack(side=tk.LEFT)
        self.var_data = tk.StringVar()
        ttk.Entry(topo, textvariable=self.var_data, width=12).pack(side=tk.LEFT, padx=4)
        self.var_paciente.trace_add("write", lambda *a: self._editou_cabecalho())
        self.var_data.trace_add("write", lambda *a: self._editou_cabecalho())
        ttk.Button(topo, text="Desfazer edições",
                   command=self.recarregar).pack(side=tk.RIGHT)

        corpo = self.painel_edicao = ttk.PanedWindow(aba, orient=tk.HORIZONTAL)
        corpo.pack(fill=tk.BOTH, expand=True, pady=(8, 0))

        # Refeições
        fr = ttk.LabelFrame(corpo, text="Refeições", padding=6)
        corpo.add(fr, weight=2)
        self.tree_ref = ttk.Treeview(fr, columns=("hora", "nome", "ops"), show="headings",
                                     selectmode="browse", height=10)
        for col, txt, larg in (("hora", "Horário", 62), ("nome", "Refeição", 160),
                               ("ops", "Opções", 66)):
            self.tree_ref.heading(col, text=txt)
            self.tree_ref.column(col, width=larg, minwidth=larg if col != "nome" else 100,
                                 stretch=col == "nome", anchor=tk.W if col == "nome" else tk.CENTER)
        self.tree_ref.pack(fill=tk.BOTH, expand=True)
        self.tree_ref.bind("<<TreeviewSelect>>", lambda e: self._selecionar_refeicao())
        b = ttk.Frame(fr)
        b.pack(fill=tk.X, pady=4)
        ttk.Button(b, text="▲", width=3, command=lambda: self.mover_refeicao(-1)).pack(side=tk.LEFT)
        ttk.Button(b, text="▼", width=3, command=lambda: self.mover_refeicao(1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(b, text="+ Nova", width=7, command=self.nova_refeicao).pack(side=tk.LEFT, padx=2)
        ttk.Button(b, text="Excluir", width=7, command=self.excluir_refeicao).pack(side=tk.LEFT, padx=2)
        ed = ttk.Frame(fr)
        ed.pack(fill=tk.X, pady=(4, 0))
        ttk.Label(ed, text="Horário:").grid(row=0, column=0, sticky=tk.W)
        self.var_hora = tk.StringVar()
        self.ent_hora = ttk.Entry(ed, textvariable=self.var_hora, width=8)
        self.ent_hora.grid(row=0, column=1, sticky=tk.W, padx=4)
        ttk.Label(ed, text="Nome:").grid(row=1, column=0, sticky=tk.W, pady=(4, 0))
        self.var_nome = tk.StringVar()
        ttk.Entry(ed, textvariable=self.var_nome).grid(row=1, column=1, sticky=tk.EW, padx=4,
                                                       pady=(4, 0))
        ed.columnconfigure(1, weight=1)
        self.var_hora.trace_add("write", lambda *a: self._editou_refeicao())
        self.var_nome.trace_add("write", lambda *a: self._editou_refeicao())
        self.lbl_previa = ttk.Label(fr, text="", style="Dica.TLabel", wraplength=280)
        self.lbl_previa.pack(anchor=tk.W, pady=(4, 0))

        # Opções
        fo = ttk.LabelFrame(corpo, text="Opções da refeição", padding=6)
        corpo.add(fo, weight=3)
        topo_op = ttk.Frame(fo)
        topo_op.pack(fill=tk.X)
        self.lst_opcoes = tk.Listbox(topo_op, height=8, width=16, exportselection=False,
                                     activestyle="none")
        tema.caixa(self.lst_opcoes)
        self.lst_opcoes.pack(side=tk.LEFT, fill=tk.Y)
        self.lst_opcoes.bind("<<ListboxSelect>>", lambda e: self._selecionar_opcao())
        bo = ttk.Frame(topo_op)
        bo.pack(side=tk.LEFT, fill=tk.Y, padx=6)
        for txt, cmd in (("▲ Subir", lambda: self.mover_opcao(-1)),
                         ("▼ Descer", lambda: self.mover_opcao(1)),
                         ("+ Nova", self.nova_opcao), ("Duplicar", self.duplicar_opcao),
                         ("Excluir", self.excluir_opcao)):
            ttk.Button(bo, text=txt, command=cmd, width=10).pack(fill=tk.X, pady=1)
        ttk.Label(topo_op, text=("OPÇÃO 1 = refeição principal;\n"
                                 "as demais = substituições.\n\n"
                                 f"Máximo: {gp.MAX_OPCOES} opções.\n"
                                 "Opções vazias são ignoradas."),
                  style="Dica.TLabel", justify=tk.LEFT, wraplength=150).pack(side=tk.LEFT, padx=8, anchor=tk.N)

        ttk.Label(fo, text="Alimentos (um por linha):").pack(anchor=tk.W, pady=(8, 2))
        self.txt_itens = tk.Text(fo, height=10, wrap=tk.WORD, undo=True, font=("Segoe UI", 10))
        tema.caixa(self.txt_itens)
        self.txt_itens.pack(fill=tk.BOTH, expand=True)
        self.lbl_obs = ttk.Label(fo, text="Obs:")
        self.lbl_obs.pack(anchor=tk.W, pady=(6, 2))
        self.txt_obs = tk.Text(fo, height=3, wrap=tk.WORD, undo=True, font=("Segoe UI", 10))
        tema.caixa(self.txt_obs)
        self.txt_obs.pack(fill=tk.X)
        for t in (self.txt_itens, self.txt_obs):
            t.bind("<<Modified>>", self._texto_modificado)

    def _aba_formatacao(self) -> None:
        aba = ttk.Frame(self.abas, padding=16)
        self.abas.add(aba, text="  Formatação  ")
        aba.columnconfigure(1, weight=1)

        ttk.Label(aba, text="Tamanho da fonte das refeições (pt):").grid(row=0, column=0, sticky=tk.W)
        self.var_fonte = tk.IntVar()
        ttk.Spinbox(aba, from_=10, to=16, textvariable=self.var_fonte, width=5,
                    state="readonly").grid(row=0, column=1, sticky=tk.W, padx=6)
        ttk.Label(aba, text="Padrão do modelo: 14 pt.", style="Dica.TLabel").grid(
            row=1, column=1, sticky=tk.W, padx=6)

        self.var_reduzir = tk.BooleanVar()
        ttk.Checkbutton(aba, text="Reduzir a fonte automaticamente quando a refeição não "
                                  "couber numa página (até 11 pt)",
                        variable=self.var_reduzir).grid(row=2, column=0, columnspan=3,
                                                        sticky=tk.W, pady=(14, 0))

        ttk.Label(aba, text="Cor do cabeçalho (OPÇÃO 1…):").grid(row=3, column=0, sticky=tk.W,
                                                                pady=(14, 0))
        cor = ttk.Frame(aba)
        cor.grid(row=3, column=1, sticky=tk.W, padx=6, pady=(14, 0))
        self.var_cor = tk.StringVar()
        self.amostra_cor = tk.Label(cor, width=4, relief=tk.SOLID, borderwidth=1,
                                    background="#" + gp.COR_CABECALHO)
        self.amostra_cor.pack(side=tk.LEFT)
        ttk.Entry(cor, textvariable=self.var_cor, width=9).pack(side=tk.LEFT, padx=6)
        ttk.Button(cor, text="Escolher cor…", command=self._escolher_cor).pack(side=tk.LEFT)
        self.var_cor.trace_add("write", lambda *a: self._atualizar_amostra())

        self.var_ou = tk.BooleanVar()
        ttk.Checkbutton(aba, text='Destacar a palavra "OU" em negrito',
                        variable=self.var_ou).grid(row=4, column=0, columnspan=3, sticky=tk.W,
                                                   pady=(14, 0))

        ttk.Button(aba, text="Restaurar padrão", command=self._formato_padrao).grid(
            row=5, column=0, sticky=tk.W, pady=(24, 0))

    def _aba_saida(self) -> None:
        aba = ttk.Frame(self.abas, padding=16)
        self.abas.add(aba, text="  Saída e arquivos  ")
        aba.columnconfigure(1, weight=1)

        ttk.Label(aba, text="Gerar:").grid(row=0, column=0, sticky=tk.W)
        self.var_saida = tk.StringVar()
        fr = ttk.Frame(aba)
        fr.grid(row=0, column=1, sticky=tk.W, padx=6)
        for chave, txt in SAIDAS.items():
            ttk.Radiobutton(fr, text=txt, value=chave, variable=self.var_saida).pack(
                side=tk.LEFT, padx=(0, 12))

        ttk.Label(aba, text="Pasta de saída:").grid(row=1, column=0, sticky=tk.W, pady=(14, 0))
        self.var_pasta = tk.StringVar()
        ttk.Entry(aba, textvariable=self.var_pasta).grid(row=1, column=1, sticky=tk.EW, padx=6,
                                                         pady=(14, 0))
        ttk.Button(aba, text="Escolher…", command=self._escolher_pasta).grid(row=1, column=2,
                                                                             pady=(14, 0))
        ttk.Label(aba, text=f"Em branco = {gp.SAIDA_PADRAO}", style="Dica.TLabel").grid(
            row=2, column=1, sticky=tk.W, padx=6)

        ttk.Label(aba, text="Modelo Word:").grid(row=3, column=0, sticky=tk.W, pady=(14, 0))
        self.var_modelo = tk.StringVar()
        ttk.Entry(aba, textvariable=self.var_modelo).grid(row=3, column=1, sticky=tk.EW, padx=6,
                                                          pady=(14, 0))
        ttk.Button(aba, text="Escolher…", command=self._escolher_modelo).grid(row=3, column=2,
                                                                              pady=(14, 0))
        ttk.Label(aba, text=f"Em branco = {gp.MODELO_PADRAO.name} (pasta modelo)",
                  style="Dica.TLabel").grid(row=4, column=1, sticky=tk.W, padx=6)

        ttk.Label(aba, text="Nome do arquivo:").grid(row=5, column=0, sticky=tk.W, pady=(14, 0))
        self.var_padrao = tk.StringVar()
        ttk.Entry(aba, textvariable=self.var_padrao).grid(row=5, column=1, sticky=tk.EW, padx=6,
                                                          pady=(14, 0))
        ttk.Button(aba, text="Padrão",
                   command=lambda: self.var_padrao.set(gp.NOME_ARQUIVO_PADRAO)).grid(
            row=5, column=2, pady=(14, 0))
        self.lbl_nome = ttk.Label(aba, text="", style="Dica.TLabel")
        self.lbl_nome.grid(row=6, column=1, sticky=tk.W, padx=6)
        self.var_padrao.trace_add("write", lambda *a: self._previa_nome())

        ttk.Label(aba, text="Ao terminar:").grid(row=7, column=0, sticky=tk.W, pady=(14, 0))
        fr = ttk.Frame(aba)
        fr.grid(row=7, column=1, sticky=tk.W, padx=6, pady=(14, 0))
        self.var_abrir_pasta = tk.BooleanVar()
        self.var_abrir_pdf = tk.BooleanVar()
        ttk.Checkbutton(fr, text="Abrir a pasta de saída", variable=self.var_abrir_pasta).pack(
            side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(fr, text="Abrir o PDF gerado", variable=self.var_abrir_pdf).pack(
            side=tk.LEFT)

        ttk.Label(aba, text="As preferências das abas Formatação e Saída são lembradas "
                            "para a próxima vez.", style="Dica.TLabel").grid(
            row=8, column=0, columnspan=3, sticky=tk.W, pady=(24, 0))

    # ------------------------------------------------------------ preferências
    def _aplicar_preferencias(self) -> None:
        f = self.prefs["formato"]
        self.var_fonte.set(int(f.get("fonte_max", 14)))
        self.var_reduzir.set(bool(f.get("reduzir_auto", True)))
        self.var_cor.set("#" + str(f.get("cor_cabecalho", gp.COR_CABECALHO)).lstrip("#"))
        self.var_ou.set(bool(f.get("destacar_ou", True)))
        self.var_saida.set(self.prefs["saida"] if self.prefs["saida"] in SAIDAS else "ambos")
        self.var_pasta.set(self.prefs["pasta_saida"])
        self.var_modelo.set(self.prefs["modelo"])
        self.var_padrao.set(self.prefs["padrao_nome"])
        self.var_abrir_pasta.set(bool(self.prefs["abrir_pasta"]))
        self.var_abrir_pdf.set(bool(self.prefs["abrir_pdf"]))

    def _coletar_preferencias(self) -> dict:
        self.prefs.update({
            "formato": asdict(self._formato()),
            "saida": self.var_saida.get(),
            "pasta_saida": self.var_pasta.get().strip(),
            "modelo": self.var_modelo.get().strip(),
            "padrao_nome": self.var_padrao.get(),
            "abrir_pasta": self.var_abrir_pasta.get(),
            "abrir_pdf": self.var_abrir_pdf.get(),
        })
        return self.prefs

    def _formato(self) -> Formato:
        cor = self.var_cor.get().strip().lstrip("#").upper()
        if not re.fullmatch(r"[0-9A-F]{6}", cor):
            cor = gp.COR_CABECALHO
        try:
            fonte = int(self.var_fonte.get())
        except (tk.TclError, ValueError):
            fonte = 14
        return Formato(fonte_max=fonte, reduzir_auto=self.var_reduzir.get(),
                       cor_cabecalho=cor, destacar_ou=self.var_ou.get())

    def _formato_padrao(self) -> None:
        self._coletar_preferencias()
        self.prefs["formato"] = asdict(Formato())
        self._aplicar_preferencias()

    def _atualizar_amostra(self) -> None:
        cor = self.var_cor.get().strip().lstrip("#")
        if re.fullmatch(r"[0-9A-Fa-f]{6}", cor):
            self.amostra_cor.configure(background="#" + cor)

    def _escolher_cor(self) -> None:
        _, hexa = colorchooser.askcolor(color=self.var_cor.get() or "#FFEBEB",
                                        title="Cor do cabeçalho", parent=self)
        if hexa:
            self.var_cor.set(hexa.upper())

    def _escolher_pasta(self) -> None:
        p = filedialog.askdirectory(title="Pasta onde salvar os planos", parent=self,
                                    initialdir=self.var_pasta.get() or str(gp.SAIDA_PADRAO))
        if p:
            self.var_pasta.set(p)

    def _escolher_modelo(self) -> None:
        p = filedialog.askopenfilename(title="Modelo Word do plano", parent=self,
                                       initialdir=str(gp.MODELO_PADRAO.parent),
                                       filetypes=[("Word", "*.docx")])
        if p:
            self.var_modelo.set(p)

    def _previa_nome(self) -> None:
        plano = self.planos.get(self.atual) if self.atual else None
        exemplo = plano or Plano(paciente="Fulana de Tal", data="04/12/2026", refeicoes=[])
        nome = gp.nome_base(exemplo, self.var_padrao.get())
        self.lbl_nome.configure(text=f"Use {{paciente}} e {{data}}.  Exemplo: {nome}.docx")

    # --------------------------------------------------------------- arquivos
    def adicionar_pdfs(self) -> None:
        arqs = filedialog.askopenfilenames(
            title="Selecione o(s) Plano(s) alimentar(es) ativo(s) do Dietbox", parent=self,
            initialdir=self.prefs.get("ultima_pasta_pdfs") or None,
            filetypes=[("PDF", "*.pdf")])
        self._incluir([Path(a) for a in arqs])

    def adicionar_pasta(self) -> None:
        p = filedialog.askdirectory(title="Pasta com os PDFs do Dietbox", parent=self,
                                    initialdir=self.prefs.get("ultima_pasta_pdfs") or None)
        if not p:
            return
        pdfs = sorted(x for x in Path(p).glob("*.pdf") if "ativo" in x.name.lower())
        if not pdfs:
            messagebox.showinfo("Nenhum PDF", 'Nenhum PDF com "ativo" no nome foi encontrado '
                                "nessa pasta.", parent=self)
        self._incluir(pdfs)

    def _incluir(self, pdfs: list[Path]) -> None:
        novos = [p for p in pdfs if p not in self.arquivos]
        if not novos:
            return
        self.prefs["ultima_pasta_pdfs"] = str(novos[0].parent)
        self.arquivos += novos
        self._atualizar_lista()
        idx = self.arquivos.index(novos[0])
        self.lst_arquivos.selection_clear(0, tk.END)
        self.lst_arquivos.selection_set(idx)
        self._selecionar_arquivo()

    def remover_pdf(self) -> None:
        sel = self.lst_arquivos.curselection()
        if not sel:
            return
        pdf = self.arquivos[sel[0]]
        if pdf in self.editados and not messagebox.askyesno(
                "Remover", "Este plano foi editado. Remover da lista e perder as edições?",
                parent=self):
            return
        self.arquivos.pop(sel[0])
        self.planos.pop(pdf, None)
        self.editados.discard(pdf)
        if pdf == self.atual:
            self.atual = None
            self._mostrar_plano()
        self._atualizar_lista()

    def _atualizar_lista(self) -> None:
        sel = self.lst_arquivos.curselection()
        self.lst_arquivos.delete(0, tk.END)
        for p in self.arquivos:
            marca = "✎ " if p in self.editados else "    "
            self.lst_arquivos.insert(tk.END, marca + p.name)
        if sel and sel[0] < len(self.arquivos):
            self.lst_arquivos.selection_set(sel[0])
        n = len(self.arquivos)
        self.lbl_status.configure(text=f"{n} PDF(s) na lista." if n else
                                  "Adicione um PDF do Dietbox para começar.")

    def _carregar(self, pdf: Path, forcar: bool = False) -> Plano | None:
        if pdf in self.planos and not forcar:
            return self.planos[pdf]
        try:
            plano = gp.ler_plano_dietbox(pdf)
        except Exception as e:
            self.log(f"[ERRO] {pdf.name}: falha ao ler o PDF: {e}")
            return None
        self.planos[pdf] = plano
        self.log(f"Lido: {pdf.name} — {plano.paciente}, {len(plano.refeicoes)} refeição(ões).")
        for a in plano.avisos:
            self.log(f"   [AVISO] {a}")
        return plano

    def _selecionar_arquivo(self) -> None:
        sel = self.lst_arquivos.curselection()
        if not sel:
            return
        pdf = self.arquivos[sel[0]]
        if pdf == self.atual:
            return
        self._gravar_opcao()
        self.atual = pdf
        self._carregar(pdf)
        self.ref_idx = self.op_idx = None
        self._mostrar_plano()

    def recarregar(self) -> None:
        if not self.atual:
            return
        if self.atual in self.editados and not messagebox.askyesno(
                "Recarregar", "Descartar as edições deste plano e ler o PDF de novo?",
                parent=self):
            return
        self._carregar(self.atual, forcar=True)
        self.editados.discard(self.atual)
        self.ref_idx = self.op_idx = None
        self._mostrar_plano()
        self._atualizar_lista()

    # ----------------------------------------------------------------- edição
    @property
    def plano(self) -> Plano | None:
        return self.planos.get(self.atual) if self.atual else None

    @property
    def refeicao(self) -> Refeicao | None:
        p = self.plano
        if p and self.ref_idx is not None and self.ref_idx < len(p.refeicoes):
            return p.refeicoes[self.ref_idx]
        return None

    def _marcar_editado(self) -> None:
        if self.atual and self.atual not in self.editados:
            self.editados.add(self.atual)
            self._atualizar_lista()

    def _mostrar_plano(self) -> None:
        """Preenche toda a aba de edição com o plano atual."""
        self._carregando = True
        p = self.plano
        self.var_paciente.set(p.paciente if p else "")
        self.var_data.set(p.data if p else "")
        self._carregando = False
        self._preencher_refeicoes()
        self._previa_nome()

    def _preencher_refeicoes(self) -> None:
        self._carregando = True
        self.tree_ref.delete(*self.tree_ref.get_children())
        p = self.plano
        if p:
            for i, r in enumerate(p.refeicoes):
                self.tree_ref.insert("", tk.END, iid=str(i),
                                     values=(r.horario, r.nome, len(r.opcoes)))
            if p.refeicoes:
                if self.ref_idx is None or self.ref_idx >= len(p.refeicoes):
                    self.ref_idx = 0
                self.tree_ref.selection_set(str(self.ref_idx))
                self.tree_ref.see(str(self.ref_idx))
            else:
                self.ref_idx = None
        self._carregando = False
        self._mostrar_refeicao()

    def _mostrar_refeicao(self) -> None:
        self._carregando = True
        r = self.refeicao
        self.var_hora.set(r.horario if r else "")
        self.var_nome.set(r.nome if r else "")
        self._carregando = False
        self._atualizar_previa_titulo()
        self._preencher_opcoes()

    def _preencher_opcoes(self) -> None:
        self.lst_opcoes.delete(0, tk.END)
        r = self.refeicao
        if r:
            for i, o in enumerate(r.opcoes, start=1):
                rotulo = "OPÇÃO 1 (principal)" if i == 1 else f"OPÇÃO {i}"
                self.lst_opcoes.insert(tk.END, rotulo + ("" if o.itens else "  (vazia)"))
            if r.opcoes:
                if self.op_idx is None or self.op_idx >= len(r.opcoes):
                    self.op_idx = 0
                self.lst_opcoes.selection_set(self.op_idx)
                self.lst_opcoes.see(self.op_idx)
            else:
                self.op_idx = None
        else:
            self.op_idx = None
        self._mostrar_opcao()

    def _mostrar_opcao(self) -> None:
        self._carregando = True
        op = self._opcao()
        for t in (self.txt_itens, self.txt_obs):
            t.configure(state=tk.NORMAL)
            t.delete("1.0", tk.END)
        if op:
            itens = [i[len(BULLET):] if i.startswith(BULLET) else i.lstrip("• ") for i in op.itens]
            self.txt_itens.insert("1.0", "\n".join(itens))
            self.txt_obs.insert("1.0", op.obs)
            self.lbl_obs.configure(
                text="Obs (vira uma linha mesclada abaixo de todas as opções):"
                if self.op_idx == 0 else "Obs (aparece dentro da célula desta opção):")
        else:
            for t in (self.txt_itens, self.txt_obs):
                t.configure(state=tk.DISABLED)
        for t in (self.txt_itens, self.txt_obs):
            t.edit_modified(False)
            t.edit_reset()
        self._carregando = False

    def _opcao(self) -> Opcao | None:
        r = self.refeicao
        if r and self.op_idx is not None and self.op_idx < len(r.opcoes):
            return r.opcoes[self.op_idx]
        return None

    def _gravar_opcao(self) -> None:
        """Copia o conteúdo das caixas de texto para a opção selecionada."""
        op = self._opcao()
        if not op or self._carregando:
            return
        linhas = [l.strip() for l in self.txt_itens.get("1.0", tk.END).splitlines()]
        itens = [BULLET + l.lstrip("•").strip() for l in linhas if l.lstrip("•").strip()]
        obs = " ".join(self.txt_obs.get("1.0", tk.END).split())
        if itens != op.itens or obs != op.obs:
            op.itens, op.obs = itens, obs
            self._marcar_editado()
            # atualiza o rótulo "(vazia)" sem perder a seleção
            if self.op_idx is not None:
                rotulo = "OPÇÃO 1 (principal)" if self.op_idx == 0 else f"OPÇÃO {self.op_idx + 1}"
                self.lst_opcoes.delete(self.op_idx)
                self.lst_opcoes.insert(self.op_idx, rotulo + ("" if itens else "  (vazia)"))
                self.lst_opcoes.selection_set(self.op_idx)

    def _texto_modificado(self, evento) -> None:
        w = evento.widget
        if w.edit_modified() and not self._carregando:
            w.edit_modified(False)
            self._gravar_opcao()

    def _editou_cabecalho(self) -> None:
        p = self.plano
        if self._carregando or not p:
            return
        pac, data = self.var_paciente.get().strip(), self.var_data.get().strip()
        if (pac, data) != (p.paciente, p.data):
            p.paciente, p.data = pac, data
            self._marcar_editado()
            self._previa_nome()

    def _editou_refeicao(self) -> None:
        r = self.refeicao
        if self._carregando or not r:
            return
        hora, nome = self.var_hora.get().strip(), self.var_nome.get().strip()
        mudou = False
        if RE_HORARIO.match(hora) and int(hora.split(":")[1]) < 60 and hora != r.horario:
            r.horario, mudou = hora, True
        if nome and nome != r.nome:
            r.nome, mudou = nome, True
        valido = bool(RE_HORARIO.match(hora))
        self.ent_hora.configure(foreground=tema.TEXTO if valido else tema.ERRO)
        if mudou:
            self._marcar_editado()
            self.tree_ref.item(str(self.ref_idx), values=(r.horario, r.nome, len(r.opcoes)))
        self._atualizar_previa_titulo()

    def _atualizar_previa_titulo(self) -> None:
        r = self.refeicao
        self.lbl_previa.configure(text=f"No Word: {r.titulo}" if r else "")

    def _selecionar_refeicao(self) -> None:
        if self._carregando:
            return
        sel = self.tree_ref.selection()
        if not sel:
            return
        novo = int(sel[0])
        if novo == self.ref_idx:
            return
        self._gravar_opcao()
        self.ref_idx, self.op_idx = novo, 0
        self._mostrar_refeicao()

    def _selecionar_opcao(self) -> None:
        sel = self.lst_opcoes.curselection()
        if not sel or sel[0] == self.op_idx:
            return
        self._gravar_opcao()
        self.op_idx = sel[0]
        self._mostrar_opcao()

    # Ações sobre refeições
    def mover_refeicao(self, passo: int) -> None:
        p, i = self.plano, self.ref_idx
        if not p or i is None or not 0 <= i + passo < len(p.refeicoes):
            return
        self._gravar_opcao()
        p.refeicoes[i], p.refeicoes[i + passo] = p.refeicoes[i + passo], p.refeicoes[i]
        self.ref_idx = i + passo
        self._marcar_editado()
        self._preencher_refeicoes()

    def nova_refeicao(self) -> None:
        p = self.plano
        if not p:
            return
        self._gravar_opcao()
        pos = (self.ref_idx + 1) if self.ref_idx is not None else len(p.refeicoes)
        p.refeicoes.insert(pos, Refeicao(horario="00:00", nome="Nova refeição",
                                         opcoes=[Opcao()]))
        self.ref_idx, self.op_idx = pos, 0
        self._marcar_editado()
        self._preencher_refeicoes()

    def excluir_refeicao(self) -> None:
        r = self.refeicao
        if not r or not messagebox.askyesno("Excluir refeição",
                                            f"Excluir a refeição '{r.nome}' do plano?",
                                            parent=self):
            return
        self.plano.refeicoes.pop(self.ref_idx)
        self.op_idx = 0
        self._marcar_editado()
        self._preencher_refeicoes()

    # Ações sobre opções
    def mover_opcao(self, passo: int) -> None:
        r, i = self.refeicao, self.op_idx
        if not r or i is None or not 0 <= i + passo < len(r.opcoes):
            return
        self._gravar_opcao()
        r.opcoes[i], r.opcoes[i + passo] = r.opcoes[i + passo], r.opcoes[i]
        self.op_idx = i + passo
        self._marcar_editado()
        self._preencher_opcoes()

    def _pode_incluir_opcao(self, r: Refeicao) -> bool:
        if len(r.opcoes) >= gp.MAX_OPCOES:
            messagebox.showinfo("Limite de opções",
                                f"O modelo comporta no máximo {gp.MAX_OPCOES} opções por refeição.",
                                parent=self)
            return False
        return True

    def nova_opcao(self) -> None:
        r = self.refeicao
        if not r or not self._pode_incluir_opcao(r):
            return
        self._gravar_opcao()
        r.opcoes.append(Opcao())
        self.op_idx = len(r.opcoes) - 1
        self._marcar_editado()
        self._preencher_opcoes()
        self.tree_ref.item(str(self.ref_idx), values=(r.horario, r.nome, len(r.opcoes)))
        self.txt_itens.focus_set()

    def duplicar_opcao(self) -> None:
        r, op = self.refeicao, self._opcao()
        if not r or not op or not self._pode_incluir_opcao(r):
            return
        self._gravar_opcao()
        r.opcoes.insert(self.op_idx + 1, Opcao(itens=list(op.itens), obs=op.obs))
        self.op_idx += 1
        self._marcar_editado()
        self._preencher_opcoes()
        self.tree_ref.item(str(self.ref_idx), values=(r.horario, r.nome, len(r.opcoes)))

    def excluir_opcao(self) -> None:
        r, op = self.refeicao, self._opcao()
        if not r or not op:
            return
        if op.itens and not messagebox.askyesno(
                "Excluir opção", f"Excluir a OPÇÃO {self.op_idx + 1} de '{r.nome}'?", parent=self):
            return
        r.opcoes.pop(self.op_idx)
        self.op_idx = max(0, self.op_idx - 1)
        self._marcar_editado()
        self._preencher_opcoes()
        self.tree_ref.item(str(self.ref_idx), values=(r.horario, r.nome, len(r.opcoes)))

    # ---------------------------------------------------------------- geração
    def log(self, msg: str) -> None:
        """Pode ser chamado de qualquer thread."""
        self.fila_log.put(msg)

    def _ler_fila_log(self) -> None:
        try:
            while True:
                msg = self.fila_log.get_nowait()
                if callable(msg):  # tarefa a executar na thread da interface
                    msg()
                    continue
                tag = ("erro" if "[ERRO]" in msg else "aviso" if "[AVISO]" in msg
                       else "ok" if "[OK]" in msg else None)
                self.txt_log.configure(state=tk.NORMAL)
                self.txt_log.insert(tk.END, msg.rstrip() + "\n", tag)
                self.txt_log.see(tk.END)
                self.txt_log.configure(state=tk.DISABLED)
        except queue.Empty:
            pass
        self.after(100, self._ler_fila_log)

    def _validar_plano(self, pdf: Path, plano: Plano) -> list[str]:
        problemas = []
        if not plano.paciente:
            problemas.append("nome do paciente em branco")
        for r in plano.refeicoes:
            if not RE_HORARIO.match(r.horario):
                problemas.append(f"horário inválido em '{r.nome}'")
            if not any(o.itens for o in r.opcoes):
                problemas.append(f"'{r.nome}' não tem nenhum alimento")
        if not plano.refeicoes:
            problemas.append("o plano não tem refeições")
        return problemas

    def gerar(self, todos: bool) -> None:
        if self.gerando:
            return
        self._gravar_opcao()
        if todos:
            pdfs = list(self.arquivos)
        else:
            pdfs = [self.atual] if self.atual else []
        if not pdfs:
            messagebox.showinfo("Gerar", "Adicione e selecione um PDF do Dietbox.", parent=self)
            return

        modelo = Path(self.var_modelo.get().strip() or gp.MODELO_PADRAO)
        if not modelo.exists():
            messagebox.showerror("Modelo", f"Modelo não encontrado:\n{modelo}", parent=self)
            return
        pasta = Path(self.var_pasta.get().strip()) if self.var_pasta.get().strip() else None

        trabalhos = []
        for pdf in pdfs:
            plano = self._carregar(pdf)
            if plano is None:
                continue
            problemas = self._validar_plano(pdf, plano)
            if problemas:
                messagebox.showwarning(
                    "Plano incompleto",
                    f"{pdf.name}:\n- " + "\n- ".join(problemas) + "\n\nCorrija na aba "
                    "'Revisar e editar' antes de gerar.", parent=self)
                return
            trabalhos.append((pdf, plano))
        if not trabalhos:
            return

        salvar_preferencias(self._coletar_preferencias())
        saida = self.var_saida.get()
        opcoes = dict(modelo=modelo, pasta_saida=pasta, fmt=self._formato(),
                      gerar_word=saida in ("ambos", "word"), gerar_pdf=saida in ("ambos", "pdf"),
                      padrao_nome=self.var_padrao.get())
        abrir_pasta, abrir_pdf = self.var_abrir_pasta.get(), self.var_abrir_pdf.get()

        self.gerando = True
        for b in (self.bt_gerar, self.bt_todos):
            b.configure(state=tk.DISABLED)
        self.lbl_status.configure(text="Gerando… (a conversão para PDF pode levar alguns segundos)")
        self.configure(cursor="watch")
        threading.Thread(target=self._gerar_thread, args=(trabalhos, opcoes, abrir_pasta,
                                                           abrir_pdf), daemon=True).start()

    def _gerar_thread(self, trabalhos, opcoes, abrir_pasta: bool, abrir_pdf: bool) -> None:
        com = None
        if sys.platform == "win32":  # o Word (via docx2pdf) exige COM iniciado nesta thread
            try:
                import pythoncom  # type: ignore
                pythoncom.CoInitialize()
                com = pythoncom
            except ImportError:
                pass
        criados_total: list[Path] = []
        ok = 0
        try:
            for pdf, plano in trabalhos:
                self.log(f"\n>> {pdf.name} — {plano.paciente}")
                try:
                    criados = gp.gerar_arquivos(plano, log=self.log, **opcoes)
                except Exception as e:
                    self.log(f"   [ERRO] {e}")
                    continue
                criados_total += criados
                ok += bool(criados)
        finally:
            if com:
                com.CoUninitialize()
        self.log(f"\nConcluído: {ok} de {len(trabalhos)} plano(s) gerado(s).")

        def terminar() -> None:
            self.gerando = False
            for b in (self.bt_gerar, self.bt_todos):
                b.configure(state=tk.NORMAL)
            self.configure(cursor="")
            self.lbl_status.configure(text=f"Concluído: {ok} de {len(trabalhos)} plano(s) gerado(s).")
            if abrir_pasta:
                for pasta in dict.fromkeys(p.parent for p in criados_total):
                    abrir_arquivo(pasta)
            if abrir_pdf:
                for p in criados_total:
                    if p.suffix.lower() == ".pdf":
                        abrir_arquivo(p)
        self.fila_log.put(terminar)

    def _abrir_saida(self) -> None:
        pasta = Path(self.var_pasta.get().strip() or gp.SAIDA_PADRAO)
        pasta.mkdir(parents=True, exist_ok=True)
        abrir_arquivo(pasta)

    def _fechar(self) -> None:
        if self.gerando and not messagebox.askyesno(
                "Sair", "Ainda há planos sendo gerados. Sair mesmo assim?", parent=self):
            return
        salvar_preferencias(self._coletar_preferencias())
        self.destroy()


def main() -> None:
    args = tema.variante_da_linha_de_comando(sys.argv[1:])  # --metalico: botões rosé metálico
    app = App()
    # PDFs passados na linha de comando (ex.: arrastados sobre o .bat) já entram na lista
    app._incluir([Path(a) for a in args if a.lower().endswith(".pdf") and Path(a).exists()])
    app.mainloop()


if __name__ == "__main__":
    main()
