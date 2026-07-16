from __future__ import annotations

import shutil
import subprocess
import tempfile
import threading
from datetime import date, datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from pypdf import PdfWriter

    HAS_PYPDF = True
except ImportError:
    PdfWriter = None
    HAS_PYPDF = False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_DND = True
except ImportError:
    HAS_DND = False
    DND_FILES = None
    TkinterDnD = None


CONVERTIBLE_EXTENSIONS = {
    ".doc",
    ".docx",
    ".odt",
    ".rtf",
    ".xls",
    ".xlsx",
    ".xlsm",
    ".xlsb",
    ".ods",
}

MERGE_EXTENSIONS = CONVERTIBLE_EXTENSIONS | {".pdf"}


def find_soffice_binary() -> str | None:
    """Find the LibreOffice executable used for document conversion."""
    which_bin = shutil.which("soffice")
    if which_bin:
        return which_bin

    mac_candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for candidate in mac_candidates:
        if Path(candidate).exists():
            return candidate

    return None


def resolve_downloads_dir() -> Path:
    """Use Descargas if available, otherwise Downloads."""
    home = Path.home()
    candidates = [home / "Descargas", home / "Downloads"]

    for directory in candidates:
        if directory.exists() and directory.is_dir():
            return directory

    fallback = home / "Downloads"
    fallback.mkdir(parents=True, exist_ok=True)
    return fallback


class ConverterApp:
    def __init__(self, root: tk.Tk, has_dnd: bool) -> None:
        self.root = root
        self.has_dnd = has_dnd
        self.soffice_binary = find_soffice_binary()
        self.is_processing = False

        self.root.title("Conversor Excel/Word para PDF")
        self.root.geometry("860x620")
        self.root.minsize(760, 560)
        self.root.configure(bg="#f6f8fb")

        self._setup_style()
        self._build_ui()

        if self.has_dnd:
            self._enable_drop_target()
        else:
            self._log(
                "Aviso: drag and drop indisponivel. Instale 'tkinterdnd2' para ativar."
            )

        if not self.soffice_binary:
            self._log(
                "LibreOffice nao encontrado. Instalacao necessaria para converter Word/Excel em PDF."
            )

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")

        style.configure("App.TFrame", background="#f6f8fb")
        style.configure("Card.TFrame", background="#ffffff")

        style.configure(
            "Title.TLabel",
            background="#f6f8fb",
            foreground="#1f2a37",
            font=("Helvetica", 24, "bold"),
        )
        style.configure(
            "Subtitle.TLabel",
            background="#f6f8fb",
            foreground="#4b5563",
            font=("Helvetica", 11),
        )
        style.configure(
            "Body.TLabel",
            background="#ffffff",
            foreground="#1f2a37",
            font=("Helvetica", 11),
        )
        style.configure(
            "Primary.TButton",
            font=("Helvetica", 11, "bold"),
            padding=10,
        )

    def _build_ui(self) -> None:
        self.main = ttk.Frame(self.root, style="App.TFrame", padding=(28, 24))
        self.main.pack(fill="both", expand=True)

        ttk.Label(
            self.main,
            text="Conversor para PDF",
            style="Title.TLabel",
        ).pack(anchor="w")

        ttk.Label(
            self.main,
            text=(
                "Arraste arquivos Word/Excel para converter ou use Juntar para gerar um PDF unico. "
                "Saida em pasta datada dentro de Descargas/Downloads."
            ),
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(2, 18))

        self.drop_zone = tk.Frame(
            self.main,
            bg="#ffffff",
            bd=2,
            relief="solid",
            highlightthickness=0,
        )
        self.drop_zone.pack(fill="x", pady=(0, 14))

        self.drop_label = ttk.Label(
            self.drop_zone,
            text="Solte os arquivos aqui (drag and drop)",
            style="Body.TLabel",
            anchor="center",
            justify="center",
        )
        self.drop_label.pack(fill="x", padx=14, pady=42)

        actions = ttk.Frame(self.main, style="App.TFrame")
        actions.pack(fill="x", pady=(0, 14))

        self.select_btn = ttk.Button(
            actions,
            text="Selecionar Arquivos",
            style="Primary.TButton",
            command=self._select_files,
        )
        self.select_btn.pack(side="left")

        self.merge_btn = ttk.Button(
            actions,
            text="Juntar",
            style="Primary.TButton",
            command=self._select_files_for_merge,
        )
        self.merge_btn.pack(side="left", padx=(10, 0))

        self.clear_btn = ttk.Button(
            actions,
            text="Limpar Log",
            command=self._clear_log,
        )
        self.clear_btn.pack(side="left", padx=(10, 0))

        self.close_btn = ttk.Button(
            actions,
            text="Fechar",
            command=self.root.destroy,
        )
        self.close_btn.pack(side="right")

        self.status_var = tk.StringVar(value="Pronto")
        self.status = ttk.Label(
            self.main,
            textvariable=self.status_var,
            style="Subtitle.TLabel",
        )
        self.status.pack(anchor="w", pady=(2, 8))

        log_card = ttk.Frame(self.main, style="Card.TFrame", padding=10)
        log_card.pack(fill="both", expand=True)

        ttk.Label(log_card, text="Log", style="Body.TLabel").pack(anchor="w", pady=(0, 8))

        self.log_text = tk.Text(
            log_card,
            height=16,
            wrap="word",
            bg="#fbfcfe",
            fg="#1f2a37",
            relief="flat",
            padx=10,
            pady=10,
            font=("Menlo", 11),
        )
        self.log_text.pack(fill="both", expand=True)
        self.log_text.configure(state="disabled")

    def _enable_drop_target(self) -> None:
        self.drop_zone.drop_target_register(DND_FILES)
        self.drop_zone.dnd_bind("<<Drop>>", self._on_drop)
        self.drop_zone.dnd_bind("<<DragEnter>>", self._on_drag_enter)
        self.drop_zone.dnd_bind("<<DragLeave>>", self._on_drag_leave)

    def _on_drag_enter(self, _event: tk.Event) -> None:
        self.drop_zone.configure(bg="#e9f6ff")

    def _on_drag_leave(self, _event: tk.Event) -> None:
        self.drop_zone.configure(bg="#ffffff")

    def _on_drop(self, event: tk.Event) -> None:
        self.drop_zone.configure(bg="#ffffff")
        file_list = [Path(p) for p in self.root.tk.splitlist(event.data)]
        self._start_conversion(file_list)

    def _select_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Selecione arquivos Word/Excel",
            filetypes=[
                (
                    "Arquivos suportados",
                    "*.doc *.docx *.odt *.rtf *.xls *.xlsx *.xlsm *.xlsb *.ods",
                ),
                ("Todos os arquivos", "*.*"),
            ],
        )
        file_list = [Path(p) for p in paths]
        self._start_conversion(file_list)

    def _select_files_for_merge(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Selecione arquivos para juntar em um unico PDF",
            filetypes=[
                (
                    "Arquivos suportados",
                    "*.pdf *.doc *.docx *.odt *.rtf *.xls *.xlsx *.xlsm *.xlsb *.ods",
                ),
                ("Todos os arquivos", "*.*"),
            ],
        )
        file_list = [Path(p) for p in paths]
        self._start_merge(file_list)

    def _start_conversion(self, files: list[Path]) -> None:
        if self.is_processing:
            self._log("Conversao em andamento. Aguarde concluir.")
            return

        if not files:
            return

        supported = [f for f in files if f.suffix.lower() in CONVERTIBLE_EXTENSIONS]
        ignored = [f for f in files if f.suffix.lower() not in CONVERTIBLE_EXTENSIONS]

        for file in ignored:
            self._log(f"Ignorado (extensao nao suportada): {file}")

        if not supported:
            self._log("Nenhum arquivo valido para conversao.")
            return

        if not self.soffice_binary:
            messagebox.showerror(
                "LibreOffice nao encontrado",
                "Instale o LibreOffice e tente novamente.\n\nmacOS: brew install --cask libreoffice",
            )
            return

        self.is_processing = True
        self._set_controls_state("disabled")
        self.status_var.set("Convertendo...")

        thread = threading.Thread(target=self._convert_batch, args=(supported,), daemon=True)
        thread.start()

    def _start_merge(self, files: list[Path]) -> None:
        if self.is_processing:
            self._log("Conversao em andamento. Aguarde concluir.")
            return

        if not files:
            return

        supported = [f for f in files if f.suffix.lower() in MERGE_EXTENSIONS]
        ignored = [f for f in files if f.suffix.lower() not in MERGE_EXTENSIONS]

        for file in ignored:
            self._log(f"Ignorado (extensao nao suportada): {file}")

        if not supported:
            self._log("Nenhum arquivo valido para juntar.")
            return

        needs_conversion = any(f.suffix.lower() != ".pdf" for f in supported)

        if needs_conversion and not self.soffice_binary:
            messagebox.showerror(
                "LibreOffice nao encontrado",
                "Instale o LibreOffice e tente novamente.\n\nmacOS: brew install --cask libreoffice",
            )
            return

        if not HAS_PYPDF:
            messagebox.showerror(
                "Dependencia ausente",
                "Instale as dependencias do projeto para usar o merge de PDF.\n\npip install -r requirements.txt",
            )
            return

        self.is_processing = True
        self._set_controls_state("disabled")
        self.status_var.set("Juntando em PDF unico...")

        thread = threading.Thread(target=self._merge_batch, args=(supported,), daemon=True)
        thread.start()

    def _convert_batch(self, files: list[Path]) -> None:
        output_dir = self._build_output_directory()
        self._log(f"Pasta de saida: {output_dir}")

        converted = 0
        for file in files:
            ok, message = self._convert_file_to_pdf(file, output_dir)
            self._log(message)
            if ok:
                converted += 1

        self.root.after(0, self._finish_batch, converted, len(files), output_dir)

    def _merge_batch(self, files: list[Path]) -> None:
        output_dir = self._build_output_directory()
        self._log(f"Pasta de saida: {output_dir}")

        with tempfile.TemporaryDirectory(prefix="pdf_merge_") as tmp_dir:
            tmp_path = Path(tmp_dir)
            merge_inputs: list[Path] = []

            for file in files:
                if file.suffix.lower() == ".pdf":
                    if file.exists():
                        merge_inputs.append(file)
                        self._log(f"OK: PDF adicionado para merge -> {file.name}")
                    else:
                        self._log(f"Arquivo nao encontrado: {file}")
                    continue

                ok, message = self._convert_file_to_pdf(file, tmp_path)
                self._log(message)
                if ok:
                    merge_inputs.append(tmp_path / f"{file.stem}.pdf")

            if not merge_inputs:
                self.root.after(
                    0,
                    self._finish_merge,
                    False,
                    "Nenhum arquivo foi convertido/selecionado com sucesso para juntar.",
                )
                return

            timestamp = datetime.now().strftime("%H%M%S")
            merged_pdf = output_dir / f"{date.today().isoformat()}-merge-{timestamp}.pdf"

            try:
                merger = PdfWriter()
                for pdf in merge_inputs:
                    merger.append(str(pdf))
                merger.write(str(merged_pdf))
                merger.close()
            except Exception as exc:
                self.root.after(
                    0,
                    self._finish_merge,
                    False,
                    f"Erro ao juntar PDFs: {exc}",
                )
                return

        self.root.after(
            0,
            self._finish_merge,
            True,
            f"PDF unico gerado: {merged_pdf}",
        )

    def _build_output_directory(self) -> Path:
        base = resolve_downloads_dir()
        folder_name = f"{date.today().isoformat()}-Convertion"
        out_dir = base / folder_name
        out_dir.mkdir(parents=True, exist_ok=True)
        return out_dir

    def _convert_file_to_pdf(self, source_file: Path, output_dir: Path) -> tuple[bool, str]:
        if not source_file.exists():
            return False, f"Arquivo nao encontrado: {source_file}"

        cmd = [
            self.soffice_binary,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(source_file),
        ]

        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                check=False,
            )
        except Exception as exc:
            return False, f"Erro ao converter {source_file.name}: {exc}"

        expected_pdf = output_dir / f"{source_file.stem}.pdf"
        if result.returncode != 0:
            stderr = (result.stderr or "").strip()
            return False, f"Falha em {source_file.name}: {stderr or 'erro desconhecido'}"

        if not expected_pdf.exists():
            return (
                False,
                f"Conversao executada, mas PDF nao encontrado para {source_file.name}",
            )

        return True, f"OK: {source_file.name} -> {expected_pdf.name}"

    def _finish_batch(self, converted: int, total: int, output_dir: Path) -> None:
        self.is_processing = False
        self._set_controls_state("normal")
        self.status_var.set(f"Concluido: {converted}/{total} convertido(s)")

        if converted == total:
            messagebox.showinfo(
                "Conversao concluida",
                f"{converted} arquivo(s) convertido(s).\n\nSaida:\n{output_dir}",
            )
        else:
            messagebox.showwarning(
                "Conversao finalizada com alertas",
                f"Convertidos: {converted}/{total}.\nConsulte o log para detalhes.",
            )

    def _finish_merge(self, success: bool, message: str) -> None:
        self.is_processing = False
        self._set_controls_state("normal")

        if success:
            self.status_var.set("Concluido: PDF unico gerado")
            self._log(message)
            messagebox.showinfo("Merge concluido", message)
            return

        self.status_var.set("Falha ao gerar PDF unico")
        self._log(message)
        messagebox.showwarning("Merge finalizado com erro", message)

    def _set_controls_state(self, state: str) -> None:
        self.select_btn.configure(state=state)
        self.merge_btn.configure(state=state)
        self.clear_btn.configure(state=state)
        self.close_btn.configure(state=state)

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _log(self, text: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{text}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")


def main() -> None:
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    ConverterApp(root, has_dnd=HAS_DND)
    root.mainloop()


if __name__ == "__main__":
    main()
