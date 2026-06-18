from __future__ import annotations

import os
import queue
import threading
import traceback
from pathlib import Path
from tkinter import BOTH, END, LEFT, RIGHT, X, filedialog, messagebox
import tkinter as tk
from tkinter import ttk

from bioas_automation.bioas_input import generate_bioas_input
from bioas_automation.report import generate_report


class FileField:
    def __init__(self, parent: ttk.Frame, label: str, row: int, filetypes: list[tuple[str, str]], required: bool = False) -> None:
        self.value = tk.StringVar()
        suffix = " *" if required else ""
        ttk.Label(parent, text=f"{label}{suffix}").grid(row=row, column=0, sticky="w", padx=6, pady=4)
        ttk.Entry(parent, textvariable=self.value).grid(row=row, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(parent, text="Selecionar", command=lambda: self._browse(filetypes)).grid(row=row, column=2, padx=6, pady=4)

    def _browse(self, filetypes: list[tuple[str, str]]) -> None:
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            self.value.set(path)

    def path(self) -> str:
        return self.value.get().strip()


class BioASDesktopApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Solo & Companhia - BioAS Laudo")
        self.geometry("980x720")
        self.minsize(860, 620)
        self.queue: queue.Queue[tuple[str, str]] = queue.Queue()
        self.output_dir = tk.StringVar(value=str((Path.cwd() / "outputs" / "run_bioas").resolve()))
        self.config_path = tk.StringVar()
        self._build()
        self.after(150, self._drain_queue)

    def _build(self) -> None:
        header = ttk.Frame(self, padding=12)
        header.pack(fill=X)
        ttk.Label(header, text="Solo & Companhia - BioAS Laudo", font=("Segoe UI", 18, "bold")).pack(side=LEFT)

        settings = ttk.LabelFrame(self, text="Saida e configuracao", padding=10)
        settings.pack(fill=X, padx=12, pady=(0, 8))
        settings.columnconfigure(1, weight=1)
        ttk.Label(settings, text="Pasta de saida").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        ttk.Entry(settings, textvariable=self.output_dir).grid(row=0, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(settings, text="Selecionar", command=self._browse_output).grid(row=0, column=2, padx=6, pady=4)
        ttk.Label(settings, text="Config JSON opcional").grid(row=1, column=0, sticky="w", padx=6, pady=4)
        ttk.Entry(settings, textvariable=self.config_path).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(settings, text="Selecionar", command=self._browse_config).grid(row=1, column=2, padx=6, pady=4)

        tabs = ttk.Notebook(self)
        tabs.pack(fill=BOTH, expand=True, padx=12)
        self.phase1_tab = ttk.Frame(tabs, padding=10)
        self.phase2_tab = ttk.Frame(tabs, padding=10)
        tabs.add(self.phase1_tab, text="Fase 1 - Entrada BioAS")
        tabs.add(self.phase2_tab, text="Fase 2 - Laudo")
        self._build_phase1(self.phase1_tab)
        self._build_phase2(self.phase2_tab)

        log_frame = ttk.LabelFrame(self, text="Processamento", padding=8)
        log_frame.pack(fill=BOTH, expand=False, padx=12, pady=12)
        self.log = tk.Text(log_frame, height=7, wrap="word")
        self.log.pack(fill=BOTH, expand=True)

    def _build_phase1(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self.p1_lab = FileField(parent, "Resultados laboratoriais", 0, spreadsheet_types(), required=True)
        self.p1_template = FileField(parent, "Template de entrada", 1, xlsx_types(), required=True)
        self.p1_enzymes = FileField(parent, "Arquivo de enzimas", 2, spreadsheet_types())
        ttk.Label(parent, text="Codigo do pedido").grid(row=3, column=0, sticky="w", padx=6, pady=4)
        self.p1_pedido = tk.StringVar()
        ttk.Entry(parent, textvariable=self.p1_pedido).grid(row=3, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(parent, text="Gerar entrada BioAS", command=self._run_phase1).grid(row=4, column=1, sticky="e", padx=6, pady=14)

    def _build_phase2(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self.p2_lab = FileField(parent, "Resultados laboratoriais originais", 0, spreadsheet_types(), required=True)
        self.p2_interpreted = FileField(parent, "Resultado interpretado Embrapa", 1, spreadsheet_types())
        self.p2_output_template = FileField(parent, "Template de saida", 2, xlsx_types())
        self.p2_report_template = FileField(parent, "Modelo de laudo XLSX", 3, xlsx_types(), required=True)
        self.p2_enzymes = FileField(parent, "Arquivo de enzimas", 4, spreadsheet_types())
        self.p2_solo_logo = FileField(parent, "Logo Solo & Companhia", 5, png_types())
        self.p2_embrapa_logo = FileField(parent, "Logo Embrapa/BioAS", 6, png_types())
        self.p2_signature = FileField(parent, "Assinatura responsavel tecnica", 7, png_types())

        meta = ttk.LabelFrame(parent, text="Dados do laudo", padding=8)
        meta.grid(row=8, column=0, columnspan=3, sticky="ew", padx=6, pady=8)
        for col in range(6):
            meta.columnconfigure(col, weight=1)
        self.meta_vars: dict[str, tk.StringVar] = {}
        labels = [
            ("proprietario", "Proprietario"),
            ("fazenda", "Fazenda"),
            ("municipio", "Municipio"),
            ("estado", "Estado"),
            ("cep", "CEP"),
            ("solicitante", "Solicitante"),
            ("data_entrada", "Data de entrada"),
            ("data_emissao", "Data de emissao"),
            ("pedido", "Codigo do pedido"),
        ]
        for index, (key, label) in enumerate(labels):
            row = index // 3
            col = (index % 3) * 2
            self.meta_vars[key] = tk.StringVar(value="PARTICULAR" if key == "solicitante" else "")
            ttk.Label(meta, text=label).grid(row=row, column=col, sticky="w", padx=4, pady=3)
            ttk.Entry(meta, textvariable=self.meta_vars[key]).grid(row=row, column=col + 1, sticky="ew", padx=4, pady=3)

        ttk.Button(parent, text="Gerar laudo", command=self._run_phase2).grid(row=9, column=1, sticky="e", padx=6, pady=10)

    def _browse_output(self) -> None:
        path = filedialog.askdirectory()
        if path:
            self.output_dir.set(path)

    def _browse_config(self) -> None:
        path = filedialog.askopenfilename(filetypes=[("JSON", "*.json"), ("Todos os arquivos", "*.*")])
        if path:
            self.config_path.set(path)

    def _run_phase1(self) -> None:
        if not self.p1_lab.path() or not self.p1_template.path():
            messagebox.showwarning("Campos obrigatorios", "Informe os resultados laboratoriais e o template de entrada.")
            return
        self._start_worker("Fase 1", self._phase1_worker)

    def _run_phase2(self) -> None:
        if not self.p2_lab.path() or not self.p2_report_template.path():
            messagebox.showwarning("Campos obrigatorios", "Informe os resultados laboratoriais originais e o modelo de laudo.")
            return
        if self.p2_interpreted.path() and _same_path(self.p2_lab.path(), self.p2_interpreted.path()):
            messagebox.showwarning(
                "Arquivos da Fase 2",
                "O primeiro campo deve receber a planilha laboratorial original, como Resultados Solo.xlsx. "
                "O CSV interpretado da Embrapa deve ficar apenas no segundo campo.",
            )
            return
        self._start_worker("Fase 2", self._phase2_worker)

    def _start_worker(self, title: str, target) -> None:
        self._log(f"{title}: iniciando...")
        thread = threading.Thread(target=target, daemon=True)
        thread.start()

    def _phase1_worker(self) -> None:
        try:
            result = generate_bioas_input(
                lab_path=self.p1_lab.path(),
                template_path=self.p1_template.path(),
                output_dir=self.output_dir.get(),
                config_path=self.config_path.get() or None,
                enzymes_path=self.p1_enzymes.path() or None,
                pedido_code=self.p1_pedido.get() or None,
            )
            self.queue.put(("ok", f"Fase 1 concluida: {result.sample_count} amostra(s).\nXLSX: {result.xlsx_path}\nCSV: {result.csv_path}"))
            self._open_output_dir()
        except Exception:
            self.queue.put(("error", traceback.format_exc()))

    def _phase2_worker(self) -> None:
        try:
            result = generate_report(
                lab_path=self.p2_lab.path(),
                interpreted_path=self.p2_interpreted.path() or None,
                report_template_path=self.p2_report_template.path(),
                output_dir=self.output_dir.get(),
                config_path=self.config_path.get() or None,
                enzymes_path=self.p2_enzymes.path() or None,
                output_template_path=self.p2_output_template.path() or None,
                pedido_code=self.meta_vars["pedido"].get() or None,
                customer={
                    "proprietario": self.meta_vars["proprietario"].get(),
                    "fazenda": self.meta_vars["fazenda"].get(),
                    "municipio": self.meta_vars["municipio"].get(),
                    "estado": self.meta_vars["estado"].get(),
                    "cep": self.meta_vars["cep"].get(),
                    "solicitante": self.meta_vars["solicitante"].get(),
                    "data_entrada": self.meta_vars["data_entrada"].get(),
                    "data_emissao": self.meta_vars["data_emissao"].get(),
                },
                solo_logo_path=self.p2_solo_logo.path() or None,
                embrapa_logo_path=self.p2_embrapa_logo.path() or None,
                signature_path=self.p2_signature.path() or None,
            )
            self.queue.put(
                (
                    "ok",
                    "Fase 2 concluida: "
                    f"{result.sample_count} amostra(s).\nHTML: {result.html_path}\nPDF: {result.pdf_path}\nXLSX: {result.xlsx_path}",
                )
            )
            self._open_output_dir()
        except Exception:
            self.queue.put(("error", traceback.format_exc()))

    def _drain_queue(self) -> None:
        while True:
            try:
                kind, text = self.queue.get_nowait()
            except queue.Empty:
                break
            self._log(text)
            if kind == "ok":
                messagebox.showinfo("Concluido", text)
            elif kind == "error":
                messagebox.showerror("Erro", text)
        self.after(150, self._drain_queue)

    def _log(self, text: str) -> None:
        self.log.insert(END, text + "\n\n")
        self.log.see(END)

    def _open_output_dir(self) -> None:
        output = self.output_dir.get()
        if output and Path(output).exists():
            try:
                os.startfile(output)
            except OSError:
                pass


def spreadsheet_types() -> list[tuple[str, str]]:
    return [("Planilhas e CSV", "*.xlsx *.xlsm *.xls *.csv"), ("Todos os arquivos", "*.*")]


def xlsx_types() -> list[tuple[str, str]]:
    return [("Excel", "*.xlsx *.xlsm *.xls"), ("Todos os arquivos", "*.*")]


def png_types() -> list[tuple[str, str]]:
    return [("PNG", "*.png"), ("Todos os arquivos", "*.*")]


def _same_path(left: str, right: str) -> bool:
    try:
        return Path(left).resolve() == Path(right).resolve()
    except OSError:
        return left.strip() == right.strip()


if __name__ == "__main__":
    app = BioASDesktopApp()
    app.mainloop()
