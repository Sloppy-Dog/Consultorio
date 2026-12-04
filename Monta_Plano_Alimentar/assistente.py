# -*- coding: utf-8 -*-
"""
Assistente do Gerador de Plano Alimentar (versão 5 - interface simplificada)
============================================================================

Gera o plano em quatro passos, com os botões Voltar / Avançar:
  1) Origem   - escolher o(s) PDF(s) "Plano alimentar ativo" do Dietbox;
  2) Destino  - pasta de saída e tipo de arquivo (Word, PDF ou ambos);
  3) Conferir - paciente, data e refeições lidas do PDF (com avisos);
  4) Gerar    - gera os arquivos e oferece abrir a pasta ou o PDF.

A formatação (fonte, cor do cabeçalho, "OU" em negrito) e o nome do arquivo
seguem as preferências salvas pela interface completa (interface.py).
Para editar refeições e opções, use a interface completa.

Uso:  python assistente.py   (ou duplo clique em "Gerar Plano Alimentar (assistente).bat")
"""
from __future__ import annotations

import queue
import sys
import threading
from pathlib import Path

import interface as ui  # também prepara stdout/stderr para o pythonw
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import gerar_plano as gp
from gerar_plano import Formato, Plano

PASSOS = ("Origem", "Destino", "Conferir", "Gerar")
COR_ATIVA = "#B0476A"
COR_FEITA = "#1B7F3B"
COR_INATIVA = "#9A9A9A"
# Paleta clara (tons quentes, combinando com o rosa do modelo)
FUNDO = "#FFFCFA"        # fundo das telas: quase branco, levemente quente
CAMPO = "#FFFFFF"        # campos, listas e caixas de texto
BORDA = "#E8D6D9"        # contornos suaves
FAIXA = "#FFEBEB"        # faixa dos passos e títulos das tabelas
TEXTO = "#3A3A3A"
DESTAQUE = COR_ATIVA     # botões principais
DESTAQUE_HOVER = "#963A59"
SELECAO = "#F7D9E3"      # item selecionado nas listas
BOTAO = "#FBEFF2"        # botões secundários (Voltar, Remover, Escolher…)


class Assistente(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"Plano Alimentar – Assistente (versão {gp.VERSAO})")
        self.geometry("760x580")
        self.minsize(680, 520)

        self.prefs = ui.carregar_preferencias()
        self.pdfs: list[Path] = []
        self.planos: dict[Path, Plano] = {}
        self.passo = 0
        self.gerando = False
        self.criados: list[Path] = []
        self.fila: queue.Queue = queue.Queue()

        self._estilo()
        self._montar()
        self._mostrar_passo(0)
        self.protocol("WM_DELETE_WINDOW", self._fechar)
        self.after(100, self._ler_fila)

    # ------------------------------------------------------------------ layout
    def _estilo(self) -> None:
        # O tema "clam" respeita as cores em todos os sistemas (o "vista" do
        # Windows ignora a cor de fundo de botões e campos).
        st = ttk.Style(self)
        st.theme_use("clam")
        self.configure(background=FUNDO)
        st.configure(".", background=FUNDO, foreground=TEXTO, font=("Segoe UI", 10),
                     bordercolor=BORDA, lightcolor=FUNDO, darkcolor=FUNDO,
                     troughcolor="#F3E6E8", focuscolor=SELECAO, selectbackground=SELECAO,
                     selectforeground=TEXTO)
        st.configure("Titulo.TLabel", font=("Segoe UI", 14, "bold"), foreground="#5A2A3A")
        st.configure("Texto.TLabel", font=("Segoe UI", 10))
        st.configure("Dica.TLabel", foreground="#7A7070")
        st.configure("Aviso.TLabel", foreground="#9A6700")

        # Botões comuns: rosado bem suave com contorno visível
        st.configure("TButton", background=BOTAO, bordercolor="#D9BCC4", lightcolor=BOTAO,
                     darkcolor=BOTAO, foreground="#5A2A3A", padding=(10, 4))
        st.map("TButton", background=[("disabled", FUNDO), ("active", "#F6DDE4")],
               lightcolor=[("active", "#F6DDE4")], darkcolor=[("active", "#F6DDE4")],
               bordercolor=[("disabled", BORDA)], foreground=[("disabled", "#B8AFAF")])
        st.configure("Nav.TButton", padding=(14, 5))
        # Botões principais (Avançar, Escolher PDF, Gerar): rosa com texto branco
        for estilo, fonte, pad in (("Grande.TButton", ("Segoe UI", 11, "bold"), (18, 10)),
                                   ("Avancar.TButton", ("Segoe UI", 10, "bold"), (16, 5))):
            st.configure(estilo, background=DESTAQUE, foreground="white", bordercolor=DESTAQUE,
                         lightcolor=DESTAQUE, darkcolor=DESTAQUE, font=fonte, padding=pad)
            st.map(estilo, background=[("disabled", "#D9B8C3"), ("active", DESTAQUE_HOVER)],
                   foreground=[("disabled", "white")],
                   lightcolor=[("active", DESTAQUE_HOVER)], darkcolor=[("active", DESTAQUE_HOVER)])

        st.configure("TEntry", fieldbackground=CAMPO, bordercolor=BORDA, padding=3)
        st.map("TEntry", bordercolor=[("focus", DESTAQUE)], lightcolor=[("focus", CAMPO)])
        st.configure("TCombobox", fieldbackground=CAMPO, background=CAMPO, arrowcolor=TEXTO)
        st.map("TCombobox", fieldbackground=[("readonly", CAMPO)],
               background=[("readonly", CAMPO)])
        for w in ("TRadiobutton", "TCheckbutton"):
            st.configure(w, background=FUNDO, indicatorbackground=CAMPO,
                         indicatorforeground=DESTAQUE, upperbordercolor=BORDA,
                         lowerbordercolor=BORDA)
            st.map(w, background=[("active", FUNDO)],
                   indicatorbackground=[("pressed", SELECAO), ("selected", CAMPO)])
        st.configure("Treeview", background=CAMPO, fieldbackground=CAMPO, bordercolor=BORDA,
                     rowheight=24)
        st.map("Treeview", background=[("selected", SELECAO)],
               foreground=[("selected", TEXTO)])
        st.configure("Treeview.Heading", background=FAIXA, bordercolor=BORDA,
                     font=("Segoe UI", 10, "bold"), relief="flat")
        st.map("Treeview.Heading", background=[("active", "#FADDE3")])
        st.configure("TProgressbar", background=DESTAQUE, bordercolor=BORDA,
                     lightcolor=DESTAQUE, darkcolor=DESTAQUE)
        st.configure("TScrollbar", background="#F3E6E8", arrowcolor="#8A7A7E",
                     bordercolor=BORDA)
        st.configure("TSeparator", background=BORDA)

    def _caixa(self, widget: tk.Widget) -> None:
        """Aplica a aparência clara a widgets tk (Listbox, Text)."""
        widget.configure(background=CAMPO, foreground=TEXTO, relief=tk.FLAT, borderwidth=4,
                         highlightthickness=1, highlightbackground=BORDA,
                         highlightcolor=DESTAQUE, selectbackground=SELECAO,
                         selectforeground=TEXTO)

    def _montar(self) -> None:
        # Indicador de passos
        topo = tk.Frame(self, background=FAIXA, padx=16, pady=10)
        topo.pack(fill=tk.X)
        self.rotulos_passo = []
        for i, nome in enumerate(PASSOS):
            if i:
                tk.Label(topo, text="›", background=FAIXA, foreground=COR_INATIVA,
                         font=("Segoe UI", 13)).pack(side=tk.LEFT, padx=8)
            lb = tk.Label(topo, text=f"{i + 1}  {nome}", background=FAIXA,
                          font=("Segoe UI", 11, "bold"))
            lb.pack(side=tk.LEFT)
            self.rotulos_passo.append(lb)

        # Navegação (embaixo)
        nav = ttk.Frame(self, padding=(16, 8, 16, 12))
        nav.pack(fill=tk.X, side=tk.BOTTOM)
        ttk.Separator(self).pack(fill=tk.X, side=tk.BOTTOM)
        self.bt_voltar = ttk.Button(nav, text="‹ Voltar", style="Nav.TButton",
                                    command=lambda: self._ir(self.passo - 1))
        self.bt_voltar.pack(side=tk.LEFT)
        self.bt_avancar = ttk.Button(nav, text="Avançar ›", style="Avancar.TButton",
                                     command=lambda: self._ir(self.passo + 1))
        self.bt_avancar.pack(side=tk.RIGHT)

        # Conteúdo
        self.area = ttk.Frame(self, padding=(20, 14, 20, 6))
        self.area.pack(fill=tk.BOTH, expand=True)
        self.paginas = [self._pg_origem(), self._pg_destino(), self._pg_conferir(),
                        self._pg_gerar()]

    def _pagina(self, titulo: str, texto: str) -> ttk.Frame:
        pg = ttk.Frame(self.area)
        ttk.Label(pg, text=titulo, style="Titulo.TLabel").pack(anchor=tk.W)
        ttk.Label(pg, text=texto, style="Texto.TLabel", wraplength=700,
                  justify=tk.LEFT).pack(anchor=tk.W, pady=(4, 12))
        return pg

    # Passo 1 - Origem
    def _pg_origem(self) -> ttk.Frame:
        pg = self._pagina("De onde vem o plano?",
                          'Escolha o PDF "Plano alimentar ativo" exportado do Dietbox. '
                          "Pode escolher mais de um para gerar vários planos de uma vez.")
        ttk.Button(pg, text="Escolher PDF(s) do Dietbox…", style="Grande.TButton",
                   command=self._escolher_pdfs).pack(anchor=tk.W)
        fr = ttk.Frame(pg)
        fr.pack(fill=tk.BOTH, expand=True, pady=(14, 0))
        self.lst_pdfs = tk.Listbox(fr, height=8, activestyle="none", font=("Segoe UI", 10))
        self._caixa(self.lst_pdfs)
        self.lst_pdfs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lado = ttk.Frame(fr)
        lado.pack(side=tk.LEFT, fill=tk.Y, padx=(8, 0))
        ttk.Button(lado, text="Remover", command=self._remover_pdf).pack(fill=tk.X)
        ttk.Button(lado, text="Limpar", command=self._limpar_pdfs).pack(fill=tk.X, pady=4)
        self.lbl_origem = ttk.Label(pg, text="", style="Dica.TLabel")
        self.lbl_origem.pack(anchor=tk.W, pady=(6, 0))
        return pg

    # Passo 2 - Destino
    def _pg_destino(self) -> ttk.Frame:
        pg = self._pagina("Onde salvar?",
                          "Escolha a pasta e o tipo de arquivo. Essas escolhas são lembradas "
                          "para a próxima vez.")
        ttk.Label(pg, text="Pasta de saída:", style="Texto.TLabel").pack(anchor=tk.W)
        fr = ttk.Frame(pg)
        fr.pack(fill=tk.X, pady=(2, 0))
        self.var_pasta = tk.StringVar(value=self.prefs.get("pasta_saida") or str(gp.SAIDA_PADRAO))
        ttk.Entry(fr, textvariable=self.var_pasta).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(fr, text="Escolher…", command=self._escolher_pasta).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(fr, text="Padrão",
                   command=lambda: self.var_pasta.set(str(gp.SAIDA_PADRAO))).pack(side=tk.LEFT,
                                                                                padx=(4, 0))

        ttk.Label(pg, text="Gerar:", style="Texto.TLabel").pack(anchor=tk.W, pady=(18, 2))
        saida = self.prefs.get("saida")
        self.var_saida = tk.StringVar(value=saida if saida in ui.SAIDAS else "ambos")
        for chave, txt in ui.SAIDAS.items():
            ttk.Radiobutton(pg, text=txt, value=chave, variable=self.var_saida).pack(
                anchor=tk.W, padx=(12, 0), pady=1)

        self.var_abrir_pasta = tk.BooleanVar(value=bool(self.prefs.get("abrir_pasta", True)))
        ttk.Checkbutton(pg, text="Abrir a pasta ao terminar",
                        variable=self.var_abrir_pasta).pack(anchor=tk.W, pady=(18, 0))
        f = self.prefs["formato"]
        ttk.Label(pg, text=(f"Formatação em uso: fonte {f.get('fonte_max', 14)} pt, cabeçalho "
                            f"#{str(f.get('cor_cabecalho', gp.COR_CABECALHO)).lstrip('#')}. "
                            "Para mudar a formatação, use a interface completa."),
                  style="Dica.TLabel", wraplength=700).pack(anchor=tk.W, pady=(18, 0))
        return pg

    # Passo 3 - Conferir
    def _pg_conferir(self) -> ttk.Frame:
        pg = self._pagina("Confira o plano",
                          "Veja se o paciente, a data e as refeições estão corretos. "
                          "O nome e a data podem ser corrigidos aqui. Clique no ▸ de uma "
                          "refeição para ver as opções.")
        sel = ttk.Frame(pg)
        sel.pack(fill=tk.X)
        self.lbl_plano = ttk.Label(sel, text="Plano:", style="Texto.TLabel")
        self.var_plano = tk.StringVar()
        self.cmb_plano = ttk.Combobox(sel, textvariable=self.var_plano, state="readonly", width=60)
        self.cmb_plano.bind("<<ComboboxSelected>>", lambda e: self._mostrar_conferencia())

        cab = ttk.Frame(pg)
        cab.pack(fill=tk.X, pady=(6, 8))
        ttk.Label(cab, text="Paciente:", style="Texto.TLabel").pack(side=tk.LEFT)
        self.var_paciente = tk.StringVar()
        ttk.Entry(cab, textvariable=self.var_paciente, width=38).pack(side=tk.LEFT, padx=(4, 16))
        ttk.Label(cab, text="Data:", style="Texto.TLabel").pack(side=tk.LEFT)
        self.var_data = tk.StringVar()
        ttk.Entry(cab, textvariable=self.var_data, width=12).pack(side=tk.LEFT, padx=4)
        self._preenchendo = False
        self.var_paciente.trace_add("write", lambda *a: self._editou_cabecalho())
        self.var_data.trace_add("write", lambda *a: self._editou_cabecalho())

        fr = ttk.Frame(pg)
        fr.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(fr, columns=("info",), show="tree headings", height=9)
        self.tree.heading("#0", text="Refeição / opção")
        self.tree.heading("info", text="Conteúdo")
        self.tree.column("#0", width=230, stretch=False)
        self.tree.column("info", width=420)
        barra = ttk.Scrollbar(fr, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=barra.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        barra.pack(side=tk.LEFT, fill=tk.Y)
        self.lbl_avisos = ttk.Label(pg, text="", style="Aviso.TLabel", wraplength=700,
                                    justify=tk.LEFT)
        self.lbl_avisos.pack(anchor=tk.W, pady=(6, 0))
        self.lbl_arquivo = ttk.Label(pg, text="", style="Dica.TLabel", wraplength=700)
        self.lbl_arquivo.pack(anchor=tk.W)
        return pg

    # Passo 4 - Gerar
    def _pg_gerar(self) -> ttk.Frame:
        pg = self._pagina("Tudo pronto", "")
        self.lbl_resumo = pg.winfo_children()[1]
        self.bt_gerar = ttk.Button(pg, text="Gerar plano", style="Grande.TButton",
                                   command=self._gerar)
        self.bt_gerar.pack(anchor=tk.W)
        self.barra = ttk.Progressbar(pg, mode="indeterminate")
        self.barra.pack(fill=tk.X, pady=(12, 6))
        self.txt_log = ScrolledText(pg, height=8, state=tk.DISABLED, font=("Consolas", 9),
                                    wrap=tk.WORD)
        self._caixa(self.txt_log)
        self.txt_log.vbar.configure(background="#F3E6E8", troughcolor=FUNDO,
                                    activebackground="#E8D6D9", relief=tk.FLAT, borderwidth=0)
        self.txt_log.pack(fill=tk.BOTH, expand=True)
        self.txt_log.tag_configure("erro", foreground="#B00020")
        self.txt_log.tag_configure("aviso", foreground="#9A6700")
        self.txt_log.tag_configure("ok", foreground=COR_FEITA)
        fim = ttk.Frame(pg)
        fim.pack(fill=tk.X, pady=(8, 0))
        self.bt_pasta = ttk.Button(fim, text="Abrir pasta", command=self._abrir_pasta)
        self.bt_pdf = ttk.Button(fim, text="Abrir PDF", command=self._abrir_pdf)
        self.bt_novo = ttk.Button(fim, text="Gerar outro plano", command=self._recomecar)
        self.fim = fim
        return pg

    # ------------------------------------------------------------- navegação
    def _mostrar_passo(self, n: int) -> None:
        self.passo = n
        for pg in self.paginas:
            pg.pack_forget()
        self.paginas[n].pack(fill=tk.BOTH, expand=True)
        for i, lb in enumerate(self.rotulos_passo):
            cor = COR_ATIVA if i == n else COR_FEITA if i < n else COR_INATIVA
            lb.configure(foreground=cor, text=("✓ " if i < n else f"{i + 1}  ") + PASSOS[i])
        self.bt_voltar.configure(state=tk.NORMAL if n > 0 and not self.gerando else tk.DISABLED)
        if n < len(PASSOS) - 1:
            self.bt_avancar.pack(side=tk.RIGHT)
        else:
            self.bt_avancar.pack_forget()
        {0: self._atualizar_origem, 2: self._preparar_conferencia,
         3: self._preparar_gerar}.get(n, lambda: None)()

    def _ir(self, n: int) -> None:
        if self.gerando or not 0 <= n < len(PASSOS):
            return
        if n > self.passo and not self._validar(self.passo):
            return
        if n < self.passo:
            self.criados = []  # voltou para mudar algo: o passo Gerar recomeça
        self._mostrar_passo(n)

    def _validar(self, passo: int) -> bool:
        if passo == 0:
            if not self.pdfs:
                messagebox.showinfo("Origem", "Escolha pelo menos um PDF do Dietbox.", parent=self)
                return False
            return self._ler_planos()
        if passo == 1:
            pasta = self.var_pasta.get().strip()
            if not pasta:
                messagebox.showinfo("Destino", "Informe a pasta de saída.", parent=self)
                return False
            try:
                Path(pasta).mkdir(parents=True, exist_ok=True)
            except OSError as e:
                messagebox.showerror("Destino", f"Não foi possível usar essa pasta:\n{e}",
                                     parent=self)
                return False
        if passo == 2:
            for pdf, plano in self.planos.items():
                if not plano.paciente.strip():
                    messagebox.showinfo("Conferir", f"Informe o nome do paciente ({pdf.name}).",
                                        parent=self)
                    return False
        return True

    # ------------------------------------------------------------ passo 1
    def _escolher_pdfs(self) -> None:
        arqs = filedialog.askopenfilenames(
            title="Selecione o(s) Plano(s) alimentar(es) ativo(s) do Dietbox", parent=self,
            initialdir=self.prefs.get("ultima_pasta_pdfs") or None,
            filetypes=[("PDF", "*.pdf")])
        novos = [Path(a) for a in arqs if Path(a) not in self.pdfs]
        if novos:
            self.prefs["ultima_pasta_pdfs"] = str(novos[0].parent)
            self.pdfs += novos
            self._atualizar_origem()

    def _remover_pdf(self) -> None:
        for i in reversed(self.lst_pdfs.curselection()):
            self.planos.pop(self.pdfs.pop(i), None)
        self._atualizar_origem()

    def _limpar_pdfs(self) -> None:
        self.pdfs.clear()
        self.planos.clear()
        self._atualizar_origem()

    def _atualizar_origem(self) -> None:
        self.lst_pdfs.delete(0, tk.END)
        for p in self.pdfs:
            self.lst_pdfs.insert(tk.END, p.name)
        n = len(self.pdfs)
        self.lbl_origem.configure(text="Nenhum PDF escolhido." if not n else
                                  f"{n} PDF(s) escolhido(s). Clique em Avançar.")

    def _ler_planos(self) -> bool:
        erros = []
        self.configure(cursor="watch")
        self.update_idletasks()
        for pdf in list(self.pdfs):
            if pdf in self.planos:
                continue
            try:
                self.planos[pdf] = gp.ler_plano_dietbox(pdf)
            except Exception as e:
                erros.append(f"{pdf.name}: {e}")
                self.pdfs.remove(pdf)
        self.configure(cursor="")
        self._atualizar_origem()
        if erros:
            messagebox.showerror("Não foi possível ler",
                                 "Estes PDFs foram retirados da lista:\n\n" + "\n".join(erros),
                                 parent=self)
        return bool(self.pdfs)

    # ------------------------------------------------------------ passo 2
    def _escolher_pasta(self) -> None:
        p = filedialog.askdirectory(title="Pasta onde salvar os planos", parent=self,
                                    initialdir=self.var_pasta.get() or str(gp.SAIDA_PADRAO))
        if p:
            self.var_pasta.set(p)

    # ------------------------------------------------------------ passo 3
    def _preparar_conferencia(self) -> None:
        nomes = [p.name for p in self.pdfs]
        self.cmb_plano.configure(values=nomes)
        if len(nomes) > 1:
            self.lbl_plano.pack(side=tk.LEFT)
            self.cmb_plano.pack(side=tk.LEFT, padx=4)
        else:
            self.lbl_plano.pack_forget()
            self.cmb_plano.pack_forget()
        if self.var_plano.get() not in nomes:
            self.var_plano.set(nomes[0])
        self._mostrar_conferencia()

    def _plano_atual(self) -> Plano | None:
        for p in self.pdfs:
            if p.name == self.var_plano.get():
                return self.planos.get(p)
        return None

    def _mostrar_conferencia(self) -> None:
        plano = self._plano_atual()
        if not plano:
            return
        self._preenchendo = True
        self.var_paciente.set(plano.paciente)
        self.var_data.set(plano.data)
        self._preenchendo = False
        self.tree.delete(*self.tree.get_children())
        for r in plano.refeicoes:
            n = len(r.opcoes)
            no = self.tree.insert("", tk.END, text=r.titulo,
                                  values=(f"{n} opção" if n == 1 else f"{n} opções",))
            for i, o in enumerate(r.opcoes, start=1):
                itens = "; ".join(x.lstrip("• ").strip() for x in o.itens)
                self.tree.insert(no, tk.END, text=f"   OPÇÃO {i}", values=(itens,))
            if r.obs_principal:
                self.tree.insert(no, tk.END, text="   Obs", values=(r.obs_principal,))
        avisos = [a for a in plano.avisos if not a.startswith("Linha ignorada")]
        ignoradas = len(plano.avisos) - len(avisos)
        if ignoradas:
            avisos.append(f"{ignoradas} linha(s) do PDF não foram reconhecidas e ficaram de fora.")
        self.lbl_avisos.configure(text="⚠ " + "\n⚠ ".join(avisos) if avisos else "")
        self._atualizar_nome_arquivo()

    def _editou_cabecalho(self) -> None:
        plano = self._plano_atual()
        if self._preenchendo or not plano:
            return
        plano.paciente = self.var_paciente.get().strip()
        plano.data = self.var_data.get().strip()
        self._atualizar_nome_arquivo()

    def _atualizar_nome_arquivo(self) -> None:
        plano = self._plano_atual()
        if plano:
            nome = gp.nome_base(plano, self.prefs.get("padrao_nome", gp.NOME_ARQUIVO_PADRAO))
            self.lbl_arquivo.configure(text=f"Arquivo: {nome}")

    # ------------------------------------------------------------ passo 4
    def _tipos(self) -> tuple[bool, bool]:
        s = self.var_saida.get()
        return s in ("ambos", "word"), s in ("ambos", "pdf")

    def _preparar_gerar(self) -> None:
        if self.gerando or self.criados:
            return
        word, pdf = self._tipos()
        tipo = "Word e PDF" if word and pdf else "Word" if word else "PDF"
        n = len(self.pdfs)
        pacientes = ", ".join(self.planos[p].paciente for p in self.pdfs)
        self.lbl_resumo.configure(
            text=f"{'1 plano' if n == 1 else f'{n} planos'} ({pacientes}) em {tipo}, "
                 f"salvo(s) em:\n{self.var_pasta.get().strip()}")
        self.bt_gerar.configure(text="Gerar plano" if n == 1 else f"Gerar {n} planos")
        self.bt_gerar.pack(anchor=tk.W, before=self.barra)
        for b in (self.bt_pasta, self.bt_pdf, self.bt_novo):
            b.pack_forget()
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _salvar_preferencias(self) -> None:
        pasta = self.var_pasta.get().strip()
        self.prefs.update({
            "pasta_saida": "" if Path(pasta) == gp.SAIDA_PADRAO else pasta,
            "saida": self.var_saida.get(),
            "abrir_pasta": self.var_abrir_pasta.get(),
        })
        ui.salvar_preferencias(self.prefs)

    def _gerar(self) -> None:
        if self.gerando:
            return
        modelo = Path(self.prefs.get("modelo") or gp.MODELO_PADRAO)
        if not modelo.exists():
            modelo = gp.MODELO_PADRAO
        word, pdf = self._tipos()
        f = Formato(**{k: v for k, v in self.prefs["formato"].items()
                       if k in Formato.__dataclass_fields__})
        opcoes = dict(modelo=modelo, pasta_saida=Path(self.var_pasta.get().strip()), fmt=f,
                      gerar_word=word, gerar_pdf=pdf,
                      padrao_nome=self.prefs.get("padrao_nome", gp.NOME_ARQUIVO_PADRAO))
        self._salvar_preferencias()
        self.gerando = True
        self.bt_gerar.pack_forget()
        self.bt_voltar.configure(state=tk.DISABLED)
        self.barra.start(12)
        self.configure(cursor="watch")
        trabalhos = [(p, self.planos[p]) for p in self.pdfs]
        threading.Thread(target=self._gerar_thread, args=(trabalhos, opcoes),
                         daemon=True).start()

    def _gerar_thread(self, trabalhos, opcoes) -> None:
        com = None
        if sys.platform == "win32":  # o Word (via docx2pdf) exige COM iniciado nesta thread
            try:
                import pythoncom  # type: ignore
                pythoncom.CoInitialize()
                com = pythoncom
            except ImportError:
                pass
        criados: list[Path] = []
        ok = 0
        try:
            for pdf, plano in trabalhos:
                self.fila.put(f">> {plano.paciente}")
                try:
                    novos = gp.gerar_arquivos(plano, log=self.fila.put, **opcoes)
                except Exception as e:
                    self.fila.put(f"   [ERRO] {e}")
                    continue
                criados += novos
                ok += bool(novos)
        finally:
            if com:
                com.CoUninitialize()
        self.fila.put(lambda: self._terminou(criados, ok, len(trabalhos)))

    def _terminou(self, criados: list[Path], ok: int, total: int) -> None:
        self.gerando = False
        self.criados = criados
        self.barra.stop()
        self.configure(cursor="")
        self.bt_voltar.configure(state=tk.NORMAL)
        self._log(f"\nConcluído: {ok} de {total} plano(s) gerado(s).")
        if criados:
            self.lbl_resumo.configure(text="Plano(s) gerado(s) com sucesso!" if ok == total
                                      else "Alguns planos não puderam ser gerados (veja abaixo).")
            self.bt_pasta.pack(side=tk.LEFT)
            if any(p.suffix.lower() == ".pdf" for p in criados):
                self.bt_pdf.pack(side=tk.LEFT, padx=6)
            if self.var_abrir_pasta.get():
                self._abrir_pasta()
        else:
            self.lbl_resumo.configure(text="Nenhum arquivo foi gerado (veja os erros abaixo).")
            self.bt_gerar.configure(text="Tentar de novo")
            self.bt_gerar.pack(anchor=tk.W, before=self.barra)
        self.bt_novo.pack(side=tk.RIGHT)

    def _abrir_pasta(self) -> None:
        for pasta in dict.fromkeys(p.parent for p in self.criados):
            ui.abrir_arquivo(pasta)

    def _abrir_pdf(self) -> None:
        for p in self.criados:
            if p.suffix.lower() == ".pdf":
                ui.abrir_arquivo(p)

    def _recomecar(self) -> None:
        self.pdfs.clear()
        self.planos.clear()
        self.criados = []
        self.var_plano.set("")
        self._mostrar_passo(0)

    # ------------------------------------------------------------------ util
    def _log(self, msg: str) -> None:
        tag = ("erro" if "[ERRO]" in msg else "aviso" if "[AVISO]" in msg
               else "ok" if "[OK]" in msg else None)
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.insert(tk.END, msg.rstrip() + "\n", tag)
        self.txt_log.see(tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _ler_fila(self) -> None:
        try:
            while True:
                item = self.fila.get_nowait()
                item() if callable(item) else self._log(item)
        except queue.Empty:
            pass
        self.after(100, self._ler_fila)

    def _fechar(self) -> None:
        if self.gerando and not messagebox.askyesno(
                "Sair", "O plano ainda está sendo gerado. Sair mesmo assim?", parent=self):
            return
        self.destroy()


def main() -> None:
    app = Assistente()
    # PDFs arrastados sobre o .bat já entram na lista
    app.pdfs += [Path(a) for a in sys.argv[1:] if a.lower().endswith(".pdf") and Path(a).exists()]
    app._atualizar_origem()
    app.mainloop()


if __name__ == "__main__":
    main()
