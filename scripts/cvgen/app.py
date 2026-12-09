"""Desktop interface for CV generation."""

import json
import os
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

from . import create_template_lib, theme
from .excel_reader import ValidationError, load_and_validate
from .pdf_builder import PdfOverflowError, build_pdf

APP_TITLE = "PDFStudio"
APP_ICON = (
    Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1] / "images"))
    / "app_icon.ico"
)


def _base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent.parent


SETTINGS_PATH = (
    Path(os.environ.get("LOCALAPPDATA", Path.home()))
    / "RZU"
    / "PDFStudio"
    / "settings.json"
)


def _load_settings() -> dict:
    try:
        saved = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        return saved if isinstance(saved, dict) else {}
    except Exception:
        return {}


def _save_settings(data: dict):
    try:
        SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_PATH.write_text(
            json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except Exception:
        pass


class CVGeneratorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("880x530")
        self.minsize(740, 500)
        self.configure(bg=theme.BACKGROUND)
        self.option_add("*Background", theme.BACKGROUND)
        self.option_add("*Foreground", theme.TEXT)
        self.option_add("*Font", "{Segoe UI} 10")
        self.option_add("*Entry.Background", theme.FIELD)
        self.option_add("*Entry.Foreground", theme.TEXT)
        self.option_add("*Button.Background", theme.PANEL)
        self.option_add("*Button.Foreground", theme.TEXT)
        if APP_ICON.exists():
            try:
                self.iconbitmap(str(APP_ICON))
            except tk.TclError:
                pass

        settings = _load_settings()
        self.excel_path = tk.StringVar(value=settings.get("excel_path", ""))
        self.output_dir = tk.StringVar(
            value=settings.get("output_dir", str(Path.home() / "Documents"))
        )

        self._build_ui()
        self.after(0, lambda: theme.style_window(self))

    def _build_ui(self):
        header = tk.Frame(self, bg=theme.BACKGROUND, padx=28, pady=24)
        header.pack(fill="x")
        tk.Label(
            header, text="PDFStudio", font=("Segoe UI", 28, "bold"), fg=theme.TEXT
        ).pack(anchor="w")

        form = tk.Frame(
            self,
            bg=theme.PANEL,
            padx=20,
            pady=18,
            highlightthickness=1,
            highlightbackground=theme.BORDER,
        )
        form.pack(fill="x", padx=28)
        form.columnconfigure(0, weight=1)
        for row, label, variable, callback in (
            (0, "Classeur Excel", self.excel_path, self._pick_excel),
            (2, "Dossier du PDF", self.output_dir, self._pick_output_dir),
        ):
            tk.Label(
                form,
                text=label,
                bg=theme.PANEL,
                fg=theme.MUTED,
                font=("Segoe UI", 10, "bold"),
            ).grid(row=row, column=0, sticky="w", pady=(0, 7))
            entry = tk.Entry(
                form,
                textvariable=variable,
                bg=theme.FIELD,
                fg=theme.TEXT,
                insertbackground=theme.ACCENT,
                relief="flat",
                font=("Segoe UI", 11),
            )
            entry.grid(
                row=row + 1,
                column=0,
                sticky="ew",
                ipady=9,
                pady=(0, 16 if row == 0 else 0),
            )
            tk.Button(
                form,
                text="Choisir…",
                command=callback,
                bg=theme.PANEL,
                fg=theme.ACCENT,
                activebackground=theme.BORDER,
                activeforeground=theme.TEXT,
                relief="flat",
                cursor="hand2",
                padx=14,
            ).grid(
                row=row + 1,
                column=1,
                padx=(12, 0),
                sticky="ns",
                pady=(0, 16 if row == 0 else 0),
            )

        actions = tk.Frame(self, bg=theme.BACKGROUND, padx=28, pady=18)
        actions.pack(fill="x")
        tk.Button(
            actions,
            text="Créer un modèle vierge",
            command=self._create_template,
            bg=theme.PANEL,
            fg=theme.TEXT,
            activebackground=theme.BORDER,
            activeforeground=theme.TEXT,
            relief="flat",
            padx=16,
            pady=10,
            cursor="hand2",
        ).pack(side="left")
        tk.Button(
            actions,
            text="Générer le PDF",
            command=self._generate,
            bg=theme.ACTION,
            fg=theme.TEXT,
            activebackground=theme.ACCENT,
            activeforeground=theme.FIELD,
            relief="flat",
            padx=24,
            pady=10,
            font=("Segoe UI", 11, "bold"),
            cursor="hand2",
        ).pack(side="right")

        self.status = tk.Label(
            self,
            text="",
            anchor="w",
            justify="left",
            wraplength=800,
            bg=theme.BACKGROUND,
            fg=theme.TEXT,
            relief="flat",
            font=("Segoe UI", 10),
            borderwidth=0,
        )
        self.status.pack(fill="x", padx=28, pady=(0, 8))
        footer = tk.Frame(self, bg=theme.BACKGROUND, padx=28, pady=14)
        self.footer = footer
        footer.pack(fill="x", side="bottom")
        tk.Label(
            footer,
            text="PDFStudio " + theme.VERSION + " · RZU Informatique",
            fg=theme.MUTED,
            font=("Segoe UI", 9),
        ).pack(side="left")

    def _set_status(self, message: str, tag: str = "info"):
        color = {"error": theme.ERROR, "warning": theme.ACCENT,
                 "success": theme.SUCCESS}.get(tag, theme.MUTED)
        self.status.configure(text=message, fg=color)

    def _clear_status(self):
        self.status.configure(text="")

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
            self._set_status("Modèle créé.", "success")
            if messagebox.askyesno(
                APP_TITLE, "Modèle créé. Voulez-vous l'ouvrir maintenant ?"
            ):
                os.startfile(path)
            self.excel_path.set(path)
        except Exception as exc:
            self._set_status(f"Impossible de créer le modèle : {exc}", "error")

    def _generate(self):
        self._clear_status()
        excel_path = self.excel_path.get().strip()
        out_dir = self.output_dir.get().strip()

        if not excel_path:
            self._set_status("Sélectionnez d'abord un fichier Excel rempli.", "error")
            return
        if not Path(excel_path).exists():
            self._set_status(f"Fichier introuvable : {excel_path}", "error")
            return

        try:
            Path(out_dir).mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            self._set_status(f"Impossible de créer le dossier de sortie : {exc}", "error")
            return

        _save_settings({"excel_path": excel_path, "output_dir": out_dir})

        self._set_status("Lecture et vérification du fichier Excel…", "info")
        try:
            data = load_and_validate(excel_path)
        except ValidationError as exc:
            self._set_status("\n".join(exc.problems), "error")
            return
        except Exception:
            self._set_status("Impossible de lire le classeur.", "error")
            return

        base_name = f"CV_{data.prenom}_{data.nom}".strip("_") or "CV"
        safe_name = (
            "".join(c for c in base_name if c.isalnum() or c in ("_", "-")) or "CV"
        )
        output_path = str(Path(out_dir) / f"{safe_name}.pdf")

        self._set_status("Génération du PDF…", "info")
        try:
            warnings = build_pdf(data, output_path)
        except PdfOverflowError as exc:
            self._set_status(f"Le CV dépasse une page : {exc}", "error")
            return
        except Exception:
            self._set_status("Impossible de créer le PDF.", "error")
            return

        if warnings:
            self._set_status("PDF créé.\n" + "\n".join(warnings), "warning")
        else:
            self._set_status("PDF créé.", "success")
        try:
            os.startfile(output_path)
        except Exception:
            pass


def main():
    app = CVGeneratorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
