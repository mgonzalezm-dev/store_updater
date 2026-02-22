#!/usr/bin/env python3
from __future__ import annotations

import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk


BASE_DIR = Path(__file__).resolve().parent


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Casa Ideas - Actualizador")
        self.geometry("980x640")
        self.minsize(860, 520)

        self.is_running = False
        self.proc: subprocess.Popen[str] | None = None

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)

        top = ttk.Frame(frm)
        top.pack(fill="x")

        self.btn_run = ttk.Button(top, text="Actualizar archivo Casa Ideas", command=self.run_update)
        self.btn_run.pack(side="left")

        self.var_refresh_all = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            top,
            text="Refrescar metadata completa (mas lento)",
            variable=self.var_refresh_all,
        ).pack(side="left", padx=(12, 0))

        ttk.Button(top, text="Cerrar", command=self.destroy).pack(side="right")

        self.txt = tk.Text(frm, wrap="word", font=("Consolas", 10))
        self.txt.pack(fill="both", expand=True, pady=(12, 0))

        yscroll = ttk.Scrollbar(self.txt, orient="vertical", command=self.txt.yview)
        self.txt.configure(yscrollcommand=yscroll.set)
        yscroll.pack(side="right", fill="y")

        self.append("Listo. Presiona 'Actualizar archivo Casa Ideas' para iniciar.")
        self.append("Salida esperada: casaideas_catalogo_completo_latest.xlsx")

    def append(self, msg: str) -> None:
        self.txt.insert("end", msg + "\n")
        self.txt.see("end")
        self.update_idletasks()

    def run_update(self) -> None:
        if self.is_running:
            return
        self.is_running = True
        self.btn_run.configure(state="disabled")
        self.append("")
        self.append("Iniciando proceso...")
        t = threading.Thread(target=self._worker, daemon=True)
        t.start()

    def _worker(self) -> None:
        try:
            cmd = [sys.executable, "casaideas_actualizar_completo.py"]
            if self.var_refresh_all.get():
                cmd.append("--refresh-all-meta")
            self.proc = subprocess.Popen(
                cmd,
                cwd=str(BASE_DIR),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            assert self.proc.stdout is not None
            for line in self.proc.stdout:
                self.after(0, self.append, line.rstrip())
            rc = self.proc.wait()
            if rc == 0:
                self.after(0, self.append, "")
                self.after(0, self.append, "Proceso completado OK.")
                self.after(0, lambda: messagebox.showinfo("Casa Ideas", "Actualizacion completada."))
            else:
                self.after(0, self.append, "")
                self.after(0, self.append, f"Proceso finalizo con error (codigo {rc}).")
                self.after(0, lambda: messagebox.showerror("Casa Ideas", f"Error en actualizacion (codigo {rc})."))
        except Exception as exc:  # noqa: BLE001
            self.after(0, self.append, f"Error: {exc}")
            self.after(0, lambda: messagebox.showerror("Casa Ideas", str(exc)))
        finally:
            self.proc = None
            self.is_running = False
            self.after(0, lambda: self.btn_run.configure(state="normal"))


if __name__ == "__main__":
    App().mainloop()
