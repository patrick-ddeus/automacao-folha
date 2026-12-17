"""Tela para leigos: arrastar os arquivos e clicar em Processar."""
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog

import main as folha

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    Base = TkinterDnD.Tk
except ImportError:  # sem a biblioteca, só funciona o clique para escolher
    Base, DND_FILES = tk.Tk, None

SAIDA = Path(__file__).parent / "saida"
FUNDO, CARD, AZUL, CINZA, TEXTO = "#F4F6FA", "#FFFFFF", "#2563EB", "#9CA3AF", "#111827"
CORES = {"[OK]": "#15803D", "[PULOU]": "#B45309", "[ERRO]": "#B91C1C"}
FONTE = "Segoe UI"


class App(Base):
    def __init__(self):
        super().__init__()
        self.title("Horas Extras · Folha de Pagamento")
        self.geometry("700x760")
        self.minsize(620, 680)
        self.configure(bg=FUNDO)
        self.pdfs, self.planilha, self.fila = [], None, queue.Queue()
        self.destino = None
        self._montar()
        self._atualizar()

    # ---------- tela ----------
    def _montar(self):
        tk.Label(self, text="Horas Extras", font=(FONTE, 20, "bold"), bg=FUNDO, fg=TEXTO
                 ).pack(anchor="w", padx=28, pady=(24, 0))
        tk.Label(self, text="Arraste os cartões de ponto (PDF) e a planilha da folha (Excel) para a caixa abaixo.",
                 font=(FONTE, 10), bg=FUNDO, fg="#6B7280", wraplength=640, justify="left"
                 ).pack(anchor="w", padx=28, pady=(2, 14))

        self.zona = tk.Canvas(self, height=130, bg=CARD, highlightthickness=0, cursor="hand2")
        self.zona.pack(fill="x", padx=28)
        self.zona.bind("<Configure>", lambda e: self._desenhar_zona(CINZA))
        self.zona.bind("<Button-1>", lambda e: self._escolher())
        if DND_FILES:
            self.zona.drop_target_register(DND_FILES)
            self.zona.dnd_bind("<<Drop>>", self._soltou)
            self.zona.dnd_bind("<<DropEnter>>", lambda e: self._desenhar_zona(AZUL))
            self.zona.dnd_bind("<<DropLeave>>", lambda e: self._desenhar_zona(CINZA))

        self.resumo = tk.Label(self, font=(FONTE, 10), bg=FUNDO, fg=TEXTO, justify="left", anchor="w")
        self.resumo.pack(fill="x", padx=28, pady=(14, 4))

        caixa = tk.Frame(self, bg=CARD)
        caixa.pack(fill="x", padx=28)
        self.lista = tk.Listbox(caixa, height=5, bd=0, highlightthickness=0, font=(FONTE, 10),
                                bg=CARD, fg=TEXTO, activestyle="none", selectbackground="#DBEAFE",
                                selectforeground=TEXTO)
        self.lista.pack(side="left", fill="x", expand=True, padx=10, pady=8)
        barra = tk.Frame(self, bg=FUNDO)
        barra.pack(fill="x", padx=28, pady=(6, 0))
        self._botao(barra, "Escolher arquivos…", self._escolher, secundario=True).pack(side="left")
        self._botao(barra, "Remover selecionado", self._remover, secundario=True).pack(side="left", padx=8)
        self._botao(barra, "Limpar tudo", self._limpar, secundario=True).pack(side="left")
        self._botao(barra, "Abrir salários", self._abrir_salarios, secundario=True).pack(side="right")

        self.btn = self._botao(self, "Processar", self._processar)
        self.btn.config(font=(FONTE, 12, "bold"), pady=10)
        self.btn.pack(fill="x", padx=28, pady=(16, 10))

        self.log = tk.Text(self, height=9, bd=0, highlightthickness=0, font=("Consolas", 9),
                           bg=CARD, fg=TEXTO, wrap="word", state="disabled", padx=10, pady=8)
        self.log.pack(fill="both", expand=True, padx=28)
        for tag, cor in CORES.items():
            self.log.tag_config(tag, foreground=cor)

        self.abrir = self._botao(self, "Abrir pasta com o resultado", self._abrir_pasta, secundario=True)
        self.abrir.pack(anchor="e", padx=28, pady=(8, 20))
        self.abrir.pack_forget()

    def _botao(self, pai, texto, cmd, secundario=False):
        return tk.Button(pai, text=texto, command=cmd, relief="flat", bd=0, cursor="hand2",
                         font=(FONTE, 10), padx=12, pady=5,
                         bg="#E5E7EB" if secundario else AZUL, fg=TEXTO if secundario else "white",
                         activebackground="#D1D5DB" if secundario else "#1D4ED8",
                         activeforeground=TEXTO if secundario else "white")

    def _desenhar_zona(self, cor):
        z = self.zona
        z.delete("all")
        w, h = z.winfo_width(), z.winfo_height()
        z.create_rectangle(6, 6, w - 6, h - 6, outline=cor, width=2, dash=(6, 4))
        z.create_text(w / 2, h / 2 - 12, text="Arraste os arquivos aqui", font=(FONTE, 13, "bold"), fill=TEXTO)
        z.create_text(w / 2, h / 2 + 14, text="ou clique para escolher", font=(FONTE, 10), fill="#6B7280")

    # ---------- arquivos ----------
    def _soltou(self, e):
        self._adicionar(self.tk.splitlist(e.data))
        self._desenhar_zona(CINZA)

    def _escolher(self):
        self._adicionar(filedialog.askopenfilenames(
            title="Escolha os PDFs e a planilha", filetypes=[("PDF e Excel", "*.pdf *.xlsx"), ("Todos", "*.*")]))

    def _adicionar(self, caminhos):
        for c in map(Path, caminhos):
            for f in (sorted(c.iterdir()) if c.is_dir() else [c]):  # pasta solta = os arquivos dela
                ext = f.suffix.lower()
                if ext == ".pdf" and f not in self.pdfs:
                    self.pdfs.append(f)
                elif ext == ".xlsx" and not f.name.startswith("~$") and f.name != folha.SALARIOS.name:
                    self.planilha = f
        self._atualizar()

    def _remover(self):
        for i in reversed(self.lista.curselection()):
            item = self.itens[i]
            if item == self.planilha:
                self.planilha = None
            else:
                self.pdfs.remove(item)
        self._atualizar()

    def _limpar(self):
        self.pdfs, self.planilha = [], None
        self._atualizar()

    def _atualizar(self):
        self.itens = ([self.planilha] if self.planilha else []) + self.pdfs
        self.lista.delete(0, "end")
        for f in self.itens:
            self.lista.insert("end", f"{'Planilha' if f == self.planilha else 'Ponto':9} {f.name}")
        plan = f"Planilha: {self.planilha.name}" if self.planilha else "Planilha: falta arrastar o arquivo Excel"
        self.resumo.config(text=f"{plan}\nCartões de ponto: {len(self.pdfs)} PDF(s)")
        pronto = bool(self.planilha and self.pdfs)
        self.btn.config(state="normal" if pronto else "disabled", bg=AZUL if pronto else CINZA)

    # ---------- processamento ----------
    def _escrever(self, msg):
        self.log.config(state="normal")
        tag = next((t for t in CORES if msg.startswith(t)), None)
        self.log.insert("end", msg + "\n", tag or ())
        self.log.see("end")
        self.log.config(state="disabled")

    def _processar(self):
        self.btn.config(state="disabled", text="Processando… pode levar alguns segundos", bg=CINZA)
        self.abrir.pack_forget()
        self.log.config(state="normal"); self.log.delete("1.0", "end"); self.log.config(state="disabled")
        self.contagem = {t: 0 for t in CORES}

        def trabalho():
            try:
                destino = folha.processar_lote(self.pdfs, self.planilha, SAIDA,
                                               log=lambda m: self.fila.put(("log", m)))
                self.fila.put(("fim", destino))
            except Exception as e:
                self.fila.put(("erro", e))
        threading.Thread(target=trabalho, daemon=True).start()
        self.after(100, self._ouvir)

    def _ouvir(self):
        try:
            while True:
                tipo, dado = self.fila.get_nowait()
                if tipo == "log":
                    self._escrever(dado)
                    for t in CORES:
                        if dado.startswith(t):
                            self.contagem[t] += 1
                    continue
                self.btn.config(text="Processar")
                self._atualizar()
                if tipo == "fim":
                    self.destino = dado
                    c = self.contagem
                    self._escrever(f"\nPronto: {c['[OK]']} inserido(s), {c['[PULOU]']} pulado(s), "
                                   f"{c['[ERRO]']} com erro.\nArquivo salvo em: {dado}")
                    self.abrir.pack(anchor="e", padx=28, pady=(8, 20))
                else:
                    msg = ("Não consegui salvar o arquivo. Se a planilha de resultado estiver aberta no "
                           "Excel, feche-a e tente de novo." if isinstance(dado, PermissionError)
                           else f"Erro inesperado: {dado}")
                    self._escrever("[ERRO] " + msg)
                return
        except queue.Empty:
            self.after(100, self._ouvir)

    def _abrir_salarios(self):
        os.startfile(folha.SALARIOS)

    def _abrir_pasta(self):
        os.startfile(SAIDA)


if __name__ == "__main__":
    App().mainloop()
