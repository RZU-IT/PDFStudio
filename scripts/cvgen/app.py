"""Interface graphique du générateur de CV (Tkinter)."""
import json
import os
import sys
import tkinter as tk
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox

from . import create_template_lib
from .excel_reader import ValidationError, load_and_validate
from .pdf_builder import PdfOverflowError, build_pdf

APP_TITLE = "RZU PDFStudio"
APP_ICON = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "app_icon.ico"


def _base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent.parent


SETTINGS_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "RZU" / "PDFStudio" / "settings.json"


def _load_settings() -> dict:
    try:
        return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_settings(data: dict):
    try:
        SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


class CVGeneratorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("720x520")
        self.minsize(620, 440)
        self.configure(bg="#0f1720")
        self.option_add("*Background", "#0f1720")
        self.option_add("*Foreground", "#e7eef3")
        self.option_add("*Font", "{Segoe UI} 10")
        self.option_add("*Entry.Background", "#142330")
        self.option_add("*Entry.Foreground", "#e7eef3")
        self.option_add("*Button.Background", "#20384a")
        self.option_add("*Button.Foreground", "#ffffff")
        if APP_ICON.exists():
            try:
                self.iconbitmap(str(APP_ICON))
            except tk.TclError:
                pass

        settings = _load_settings()
        self.excel_path = tk.StringVar(value=settings.get("excel_path", ""))
        self.output_dir = tk.StringVar(value=settings.get("output_dir", str(Path.home() / "Documents")))

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        header = tk.Label(self, text=APP_TITLE, font=("Segoe UI", 16, "bold"))
        header.pack(anchor="w", **pad)

        row1 = tk.Frame(self)
        row1.pack(fill="x", **pad)
        tk.Label(row1, text="Fichier Excel rempli :", width=20, anchor="w").pack(side="left")
        tk.Entry(row1, textvariable=self.excel_path).pack(side="left", fill="x", expand=True, padx=6)
        tk.Button(row1, text="Parcourir…", command=self._pick_excel).pack(side="left")

        row2 = tk.Frame(self)
        row2.pack(fill="x", **pad)
        tk.Label(row2, text="Dossier de sortie :", width=20, anchor="w").pack(side="left")
        tk.Entry(row2, textvariable=self.output_dir).pack(side="left", fill="x", expand=True, padx=6)
        tk.Button(row2, text="Parcourir…", command=self._pick_output_dir).pack(side="left")

        row3 = tk.Frame(self)
        row3.pack(fill="x", **pad)
        tk.Button(row3, text="Créer un modèle Excel personnalisable…", command=self._create_template).pack(side="left")
        gen_btn = tk.Button(row3, text="Générer le CV", command=self._generate,
                             bg="#2C4A6E", fg="white", font=("Segoe UI", 10, "bold"),
                             padx=16, pady=6)
        gen_btn.pack(side="right")

        tk.Label(self, text="Journal :", anchor="w").pack(fill="x", padx=10)
        log_frame = tk.Frame(self)
        log_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.log = tk.Text(log_frame, height=16, wrap="word", state="disabled", bg="#101c26", fg="#dce7ed", insertbackground="#ffffff", relief="flat")
        scrollbar = tk.Scrollbar(log_frame, command=self.log.yview)
        self.log.configure(yscrollcommand=scrollbar.set)
        self.log.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.log.tag_configure("error", foreground="#ff7373")
        self.log.tag_configure("warning", foreground="#ffc85c")
        self.log.tag_configure("success", foreground="#67d391")
        self.log.tag_configure("info", foreground="#dce7ed")

        self._log("Choisissez un fichier Excel rempli, puis cliquez sur « Générer le CV ».", "info")

    def _log(self, message: str, tag: str = "info"):
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _pick_excel(self):
        path = filedialog.askopenfilename(
            title="Choisir le fichier Excel rempli",
            filetypes=[("Fichiers Excel", "*.xlsx")],
        )
        if path:
            self.excel_path.set(path)

    def _pick_output_dir(self):
        path = filedialog.askdirectory(title="Choisir le dossier de sortie")
        if path:
            self.output_dir.set(path)

    def _create_template(self):
        path = filedialog.asksaveasfilename(
            title="Créer un modèle Excel vierge",
            defaultextension=".xlsx",
            initialfile="CV_template.xlsx",
            filetypes=[("Fichiers Excel", "*.xlsx")],
        )
        if not path:
            return
        try:
            create_template_lib.create_template(path)
            self._log(f"Modèle créé : {path}", "success")
            if messagebox.askyesno(APP_TITLE, "Modèle créé. Voulez-vous l'ouvrir maintenant ?"):
                os.startfile(path)
            self.excel_path.set(path)
        except Exception as exc:
            self._log(f"Impossible de créer le modèle : {exc}", "error")

    def _generate(self):
        self._clear_log()
        excel_path = self.excel_path.get().strip()
        out_dir = self.output_dir.get().strip()

        if not excel_path:
            self._log("Sélectionnez d'abord un fichier Excel rempli.", "error")
            return
        if not Path(excel_path).exists():
            self._log(f"Fichier introuvable : {excel_path}", "error")
            return

        try:
            Path(out_dir).mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            self._log(f"Impossible de créer le dossier de sortie : {exc}", "error")
            return

        _save_settings({"excel_path": excel_path, "output_dir": out_dir})

        self._log("Lecture et vérification du fichier Excel…", "info")
        try:
            data = load_and_validate(excel_path)
        except ValidationError as exc:
            self._log("Le fichier contient des erreurs à corriger avant de générer le CV :", "error")
            for problem in exc.problems:
                self._log(f"  • {problem}", "error")
            return
        except Exception:
            self._log("Erreur inattendue pendant la lecture du fichier :", "error")
            self._log(traceback.format_exc(), "error")
            return

        base_name = f"CV_{data.prenom}_{data.nom}".strip("_") or "CV"
        safe_name = "".join(c for c in base_name if c.isalnum() or c in ("_", "-")) or "CV"
        output_path = str(Path(out_dir) / f"{safe_name}.pdf")

        self._log("Génération du PDF…", "info")
        try:
            warnings = build_pdf(data, output_path)
        except PdfOverflowError as exc:
            self._log("Le CV ne tient pas sur une page :", "error")
            self._log(f"  • {exc}", "error")
            return
        except Exception:
            self._log("Erreur inattendue pendant la génération du PDF :", "error")
            self._log(traceback.format_exc(), "error")
            return

        for w in warnings:
            self._log(f"Avertissement : {w}", "warning")

        self._log(f"CV généré avec succès : {output_path}", "success")
        try:
            os.startfile(output_path)
        except Exception:
            pass


def main():
    app = CVGeneratorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
