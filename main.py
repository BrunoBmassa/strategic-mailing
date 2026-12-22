# -*- coding: utf-8 -*-
"""
main.py
=======
Interface gráfica do Mailing Estratégico. A lógica fica em processamento.py.
"""

import os
import sys
import time
import queue
import threading
import tkinter as tk
from tkinter import ttk, scrolledtext, filedialog, messagebox
from datetime import datetime, date

from processamento import (ENTRADAS, ETAPAS, ProcessadorRemessa,
                           verificar_arquivos_entrada)

# ─── Paleta ──────────────────────────────────────────────────────────────────
BG        = "#0d1f2d"
SURFACE   = "#122333"
BORDER    = "#1e3a50"
ACCENT    = "#3fb8a9"
ACCENT_HV = "#62d1c3"
TEXT      = "#e8e4d8"
TEXT_MUT  = "#7a8fa0"
SUCCESS   = "#3aaf76"
WARNING   = "#e6a817"
ERROR     = "#e05555"
INFO      = "#5baad4"

ROTULO_RAIZ = {
    "controle": "pasta de controle",
    "remessa": "pasta das remessas",
    "financeiro": "pasta do financeiro",
}


def caminho_recurso(*partes) -> str:
    """Resolve arquivos empacotados (funciona no .py e no .exe do PyInstaller)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *partes)


LOGO_ESQUERDA = os.getenv("MAILING_LOGO_ESQUERDA", caminho_recurso("assets", "logo_esquerda.png"))
LOGO_DIREITA = os.getenv("MAILING_LOGO_DIREITA", caminho_recurso("assets", "logo_direita.png"))


def _load_photo(caminho: str, height: int):
    """Carrega uma imagem opcional do cabeçalho. Sem arquivo, devolve None."""
    if not caminho or not os.path.isfile(caminho):
        return None
    try:
        from PIL import Image, ImageTk
        img = Image.open(caminho).convert("RGBA")
        ratio = height / img.height
        new_w = max(1, int(img.width * ratio))
        img = img.resize((new_w, height), Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except Exception:
        return None


class JanelaVerificar(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Verificar Arquivos de Entrada")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.grab_set()

        tk.Label(self, text="Verificando arquivos...",
                 font=("Segoe UI", 13, "bold"), bg=BG, fg=ACCENT).pack(
            padx=30, pady=(20, 4))
        tk.Label(self,
                 text=f"Data de referência: {date.today().strftime('%d/%m/%Y')}  —  arquivos mais recentes aceitos se não houver do dia",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_MUT).pack(padx=30, pady=(0, 14))

        self.frame_lista = tk.Frame(self, bg=SURFACE,
                                    highlightbackground=BORDER, highlightthickness=1)
        self.frame_lista.pack(fill="both", expand=True, padx=24, pady=(0, 8))

        self.lbl_resumo = tk.Label(self, text="", font=("Segoe UI", 10),
                                   bg=BG, fg=TEXT_MUT)
        self.lbl_resumo.pack(pady=(4, 0))

        tk.Button(self, text="Fechar",
                  font=("Segoe UI", 10, "bold"),
                  bg=BORDER, fg=TEXT,
                  activebackground=ACCENT, activeforeground=BG,
                  relief="flat", bd=0, padx=20, pady=8, cursor="hand2",
                  command=self.destroy).pack(pady=(8, 20))

        self.after(100, self._carregar)

    def _carregar(self):
        for w in self.frame_lista.winfo_children():
            w.destroy()

        resultados = verificar_arquivos_entrada()
        ok = sum(1 for _, s, _ in resultados if s)
        total = len(resultados)

        for i, (nome, status, detalhe) in enumerate(resultados):
            bg_row = SURFACE if i % 2 == 0 else "#0f1e2e"
            row = tk.Frame(self.frame_lista, bg=bg_row)
            row.pack(fill="x")

            icone = "✅" if status else "❌"
            cor_icone = SUCCESS if status else ERROR
            cor_detalhe = TEXT_MUT if status else WARNING

            tk.Label(row, text=icone, font=("Segoe UI", 11),
                     bg=bg_row, fg=cor_icone, width=3).pack(side="left", padx=(10, 4), pady=6)
            tk.Label(row, text=nome, font=("Segoe UI", 10, "bold"),
                     bg=bg_row, fg=TEXT, width=22, anchor="w").pack(side="left", pady=6)
            tk.Label(row, text=detalhe, font=("Consolas", 9),
                     bg=bg_row, fg=cor_detalhe, anchor="w").pack(
                side="left", padx=(8, 10), pady=6, fill="x", expand=True)

        cor_resumo = SUCCESS if ok == total else WARNING if ok > 0 else ERROR
        self.lbl_resumo.config(text=f"{ok}/{total} arquivos encontrados", fg=cor_resumo)
        self.update_idletasks()
        w = self.winfo_reqwidth()
        h = self.winfo_reqheight()
        x = self.master.winfo_x() + (self.master.winfo_width() - w) // 2
        y = self.master.winfo_y() + (self.master.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")


class JanelaAjuda(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Ajuda — Etapas do Processamento")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.geometry("780x540")
        self.grab_set()

        tk.Label(self, text="Etapas do Processamento",
                 font=("Segoe UI", 14, "bold"), bg=BG, fg=ACCENT).pack(
            padx=30, pady=(20, 4))
        tk.Label(self,
                 text="Cada etapa busca um arquivo nas pastas configuradas e cruza com a base principal.",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_MUT).pack(padx=30, pady=(0, 12))

        outer = tk.Frame(self, bg=BG)
        outer.pack(fill="both", expand=True, padx=20, pady=(0, 8))

        canvas = tk.Canvas(outer, bg=SURFACE, highlightthickness=0)
        scroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = tk.Frame(canvas, bg=SURFACE)
        canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")

        def on_resize(e):
            canvas.itemconfig(canvas_window, width=e.width)
        canvas.bind("<Configure>", on_resize)

        def on_frame_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
        inner.bind("<Configure>", on_frame_configure)

        # Rolagem com a roda do mouse só enquanto esta janela existir
        self.bind_all("<MouseWheel>",
                      lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        self.bind("<Destroy>",
                  lambda e: self.unbind_all("<MouseWheel>") if e.widget is self else None)

        for i, entrada in enumerate(ENTRADAS.values()):
            if entrada.raiz == "remessa":
                pasta = f"{ROTULO_RAIZ[entrada.raiz]} › ano › mês › {entrada.subpasta}"
            elif entrada.subpasta:
                pasta = f"{ROTULO_RAIZ[entrada.raiz]} › {entrada.subpasta} › ano › mês"
            else:
                pasta = f"{ROTULO_RAIZ[entrada.raiz]} › ano › mês"

            bg_row = SURFACE if i % 2 == 0 else "#0f1e2e"
            bloco = tk.Frame(inner, bg=bg_row)
            bloco.pack(fill="x", pady=(0, 1))

            tk.Label(bloco, text=f"{i + 1}. {entrada.rotulo}", font=("Segoe UI", 10, "bold"),
                     bg=bg_row, fg=ACCENT, anchor="w", width=22).grid(
                row=0, column=0, padx=(14, 8), pady=(10, 2), sticky="nw")
            tk.Label(bloco, text=entrada.descricao, font=("Segoe UI", 9),
                     bg=bg_row, fg=TEXT, anchor="w", wraplength=480, justify="left").grid(
                row=0, column=1, padx=(0, 14), pady=(10, 2), sticky="nw")
            tk.Label(bloco, text=f"📄  {entrada.modelo}", font=("Consolas", 8),
                     bg=bg_row, fg=INFO, anchor="w").grid(
                row=1, column=0, padx=(14, 8), pady=(0, 2), sticky="nw")
            tk.Label(bloco, text=f"📁  {pasta}", font=("Consolas", 8),
                     bg=bg_row, fg=TEXT_MUT, anchor="w", wraplength=480).grid(
                row=1, column=1, padx=(0, 14), pady=(0, 10), sticky="nw")

        tk.Button(self, text="Fechar",
                  font=("Segoe UI", 10, "bold"),
                  bg=BORDER, fg=TEXT,
                  activebackground=ACCENT, activeforeground=BG,
                  relief="flat", bd=0, padx=20, pady=8, cursor="hand2",
                  command=self.destroy).pack(pady=(4, 16))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Mailing Estratégico")
        self.geometry("920x700")
        try:
            self.state("zoomed")          # maximizada (Windows)
        except tk.TclError:
            pass
        self.resizable(True, True)
        self.configure(bg=BG)
        self.log_queue = queue.Queue()
        self._caminho_saida = ""
        self._processando = False
        self._cancelar_event = threading.Event()
        self._build_ui()
        self._poll_log()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self):
        if self._processando:
            messagebox.showwarning(
                "Processamento em andamento",
                "Aguarde o processamento concluir ou clique em Cancelar antes de fechar.",
                parent=self
            )
        else:
            self.destroy()

    def _build_ui(self):
        header = tk.Frame(self, bg=BG)
        header.pack(fill="x", padx=28, pady=(20, 0))

        self._img_esquerda = _load_photo(LOGO_ESQUERDA, 64)
        if self._img_esquerda:
            tk.Label(header, image=self._img_esquerda, bg=BG,
                     bd=0, highlightthickness=0).pack(side="left", padx=(0, 18))

        title_frame = tk.Frame(header, bg=BG)
        title_frame.pack(side="left", expand=True)
        tk.Label(title_frame, text="Mailing Estratégico",
                 font=("Segoe UI", 22, "bold"),
                 bg=BG, fg=ACCENT).pack(anchor="w")
        tk.Label(title_frame,
                 text="Dados estratégicos para Supervisão & Monitoria",
                 font=("Segoe UI", 11),
                 bg=BG, fg=TEXT_MUT).pack(anchor="w")

        self._img_direita = _load_photo(LOGO_DIREITA, 56)
        if self._img_direita:
            tk.Label(header, image=self._img_direita, bg=BG,
                     bd=0, highlightthickness=0).pack(side="right", padx=(18, 0))

        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x", padx=28, pady=(16, 0))

        btn_frame = tk.Frame(self, bg=BG)
        btn_frame.pack(fill="x", padx=28, pady=(16, 0))

        self.btn_run = tk.Button(
            btn_frame,
            text="▶  Iniciar Processamento",
            font=("Segoe UI", 12, "bold"),
            bg=ACCENT, fg=BG,
            activebackground=ACCENT_HV, activeforeground=BG,
            relief="flat", bd=0, padx=20, pady=10,
            cursor="hand2",
            command=self._start_processing
        )
        self.btn_run.pack(side="left")

        self.btn_cancelar = tk.Button(
            btn_frame,
            text="⏹  Cancelar",
            font=("Segoe UI", 12, "bold"),
            bg=SURFACE, fg=ERROR,
            activebackground=BORDER, activeforeground=ERROR,
            relief="flat", bd=0, padx=20, pady=10,
            cursor="hand2",
            state="disabled",
            command=self._cancelar_processamento
        )
        self.btn_cancelar.pack(side="left", padx=(10, 0))

        tk.Button(
            btn_frame,
            text="🔍  Verificar Arquivos",
            font=("Segoe UI", 12, "bold"),
            bg=SURFACE, fg=INFO,
            activebackground=BORDER, activeforeground=INFO,
            relief="flat", bd=0, padx=20, pady=10,
            cursor="hand2",
            command=lambda: JanelaVerificar(self)
        ).pack(side="left", padx=(10, 0))

        tk.Button(
            btn_frame,
            text="❓  Ajuda",
            font=("Segoe UI", 12, "bold"),
            bg=SURFACE, fg=TEXT_MUT,
            activebackground=BORDER, activeforeground=TEXT,
            relief="flat", bd=0, padx=20, pady=10,
            cursor="hand2",
            command=lambda: JanelaAjuda(self)
        ).pack(side="left", padx=(10, 0))

        self.lbl_status = tk.Label(
            btn_frame, text="Aguardando início...",
            font=("Segoe UI", 10), bg=BG, fg=TEXT_MUT
        )
        self.lbl_status.pack(side="left", padx=16)

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor=SURFACE, background=ACCENT,
            darkcolor=ACCENT, lightcolor=ACCENT,
            bordercolor=BORDER, thickness=6
        )
        self.progress = ttk.Progressbar(
            self, style="Custom.Horizontal.TProgressbar", mode="indeterminate"
        )
        self.progress.pack(fill="x", padx=28, pady=(10, 4))

        log_frame = tk.Frame(self, bg=SURFACE, bd=0,
                             highlightbackground=BORDER, highlightthickness=1)
        log_frame.pack(fill="both", expand=True, padx=28, pady=(8, 0))

        tk.Label(log_frame, text="Log de execução",
                 font=("Segoe UI", 9), bg=SURFACE, fg=TEXT_MUT).pack(
            anchor="w", padx=10, pady=(6, 0))

        self.log_box = scrolledtext.ScrolledText(
            log_frame,
            font=("Consolas", 10),
            bg=SURFACE, fg=TEXT,
            insertbackground=TEXT,
            relief="flat", bd=0,
            state="disabled",
            wrap="word",
            padx=10, pady=6
        )
        self.log_box.pack(fill="both", expand=True)

        self.log_box.tag_config("info",    foreground=INFO)
        self.log_box.tag_config("ok",      foreground=SUCCESS)
        self.log_box.tag_config("warn",    foreground=WARNING)
        self.log_box.tag_config("err",     foreground=ERROR)
        self.log_box.tag_config("section", foreground=ACCENT,
                                font=("Consolas", 10, "bold"))
        self.log_box.tag_config("muted",   foreground=TEXT_MUT)
        self.log_box.tag_config("time",    foreground=TEXT_MUT,
                                font=("Consolas", 9))

        self.footer = tk.Frame(self, bg=BG)
        self.footer.pack(fill="x", padx=28, pady=(8, 16))

        self.lbl_tempo = tk.Label(
            self.footer, text="", font=("Segoe UI", 10), bg=BG, fg=TEXT_MUT
        )
        self.lbl_tempo.pack(side="left")

        self.lbl_resumo = tk.Label(
            self.footer, text="", font=("Segoe UI", 10), bg=BG, fg=TEXT_MUT
        )
        self.lbl_resumo.pack(side="right")

    # ── Execução ─────────────────────────────────────────────────────────────
    def _start_processing(self):
        self._processando = True
        self._cancelar_event.clear()
        self.btn_run.config(state="disabled", bg=BORDER)
        self.btn_cancelar.config(state="normal")
        self.lbl_status.config(text="Processando...", fg=WARNING)
        self.progress.start(12)
        self._log_clear()
        self.lbl_tempo.config(text="")
        self.lbl_resumo.config(text="")
        self._inicio = time.time()
        threading.Thread(target=self._run_worker, daemon=True).start()

    def _cancelar_processamento(self):
        self._cancelar_event.set()
        self.btn_cancelar.config(state="disabled")
        self.lbl_status.config(text="Cancelando...", fg=WARNING)
        self._enqueue_log("Cancelamento solicitado — aguardando etapa atual concluir...", "warn")

    def _run_worker(self):
        sucesso = False
        cancelado = False
        try:
            proc = ProcessadorRemessa(log_callback=self._enqueue_log)

            for titulo, metodos in ETAPAS:
                if self._cancelar_event.is_set():
                    cancelado = True
                    return
                proc.executar_etapa(titulo, metodos)

            if self._cancelar_event.is_set():
                cancelado = True
                return

            proc._section("12. Exportando resultado")
            self._enqueue_log("Processamento concluído. Escolha onde salvar...Depois aguarde o término do processo", "ok")

            nome_sugerido = f"Base_Principal_{date.today().strftime('%d_%m_%Y')}.xlsx"
            fila_caminho = queue.Queue()

            def pedir_caminho():
                caminho = filedialog.asksaveasfilename(
                    title="Salvar resultado como...",
                    initialfile=nome_sugerido,
                    defaultextension=".xlsx",
                    filetypes=[("Excel", "*.xlsx"), ("Todos os arquivos", "*.*")]
                )
                fila_caminho.put(caminho if caminho else "")

            self.after(0, pedir_caminho)
            caminho_escolhido = fila_caminho.get()

            if not caminho_escolhido:
                self._enqueue_log("Exportação cancelada pelo usuário.", "warn")
            else:
                self._caminho_saida = caminho_escolhido
                proc._exportar_resultado(caminho_completo=self._caminho_saida)

                elapsed = time.time() - self._inicio
                m, s = divmod(int(elapsed), 60)
                proc.log(f"Tempo total: {m}m {s}s", "ok")
                proc.log(f"Registros na base: {len(proc.base)}", "ok")
                proc.log("", "muted")
                proc.log("Arquivos utilizados:", "section")
                for arq in proc.arquivos_usados:
                    proc.log(f"  • {arq}", "info")
            sucesso = True

        except Exception as e:
            self._enqueue_log(f"ERRO FATAL: {e}", "err")
        finally:
            # cancelamento e conclusão são estados diferentes na tela
            if cancelado:
                self._enqueue_log("Processamento cancelado pelo usuário.", "warn")
                self.log_queue.put(("__cancelado__", None))
            else:
                self.log_queue.put(("__done__", sucesso))

    def _enqueue_log(self, mensagem: str, tag: str = "info"):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_queue.put((mensagem, tag, ts))

    def _poll_log(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                if item[0] == "__done__":
                    self._on_done(item[1])
                elif item[0] == "__cancelado__":
                    self._on_cancelado()
                else:
                    msg, tag, ts = item
                    self._append_log(msg, tag, ts)
        except queue.Empty:
            pass
        self.after(50, self._poll_log)

    def _append_log(self, msg: str, tag: str, ts: str):
        self.log_box.config(state="normal")
        self.log_box.insert("end", f"[{ts}] ", "time")
        self.log_box.insert("end", msg + "\n", tag)
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    def _log_clear(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")

    def _on_done(self, sucesso: bool = True):
        self._processando = False
        self.progress.stop()
        elapsed = time.time() - self._inicio
        m, s = divmod(int(elapsed), 60)
        tempo_str = f"{m}m {s}s" if m else f"{s}s"
        self.lbl_tempo.config(text=f"⏱  Tempo total: {tempo_str}", fg=TEXT_MUT)
        self.btn_run.config(state="normal", bg=ACCENT)
        self.btn_cancelar.config(state="disabled")
        self._enqueue_log("─" * 60, "muted")
        if sucesso:
            self.lbl_status.config(text=f"Concluído em {tempo_str}", fg=SUCCESS)
            self._enqueue_log(f"Processamento concluído em {tempo_str}", "ok")
        else:
            self.lbl_status.config(text="Erro no processamento — veja o log", fg=ERROR)
            self._enqueue_log(f"Processamento interrompido por erro após {tempo_str}", "err")

    def _on_cancelado(self):
        self._processando = False
        self.progress.stop()
        self.lbl_status.config(text="Cancelado — pronto para novo processamento.", fg=WARNING)
        self.lbl_tempo.config(text="")
        self.btn_run.config(state="normal", bg=ACCENT)
        self.btn_cancelar.config(state="disabled")
        self._log_clear()
        self._enqueue_log("Processamento cancelado. Base descartada.", "warn")
        self._enqueue_log("Clique em Iniciar para processar novamente.", "info")


if __name__ == "__main__":
    app = App()
    app.mainloop()
