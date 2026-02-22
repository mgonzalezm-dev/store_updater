#!/usr/bin/env python3
from __future__ import annotations

import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

BASE_DIR = Path(r"C:\Users\cfernandez\OneDrive - Llacolenvet\Escritorio")

STORES: list[dict[str, str]] = [
    {
        "id": "sony",
        "name": "Sony",
        "cwd": str(BASE_DIR / "Sony"),
        "script": "sony_actualizar_completo.py",
        "output": "Sony Completo.xlsx",
    },
    {
        "id": "specialized",
        "name": "Specialized",
        "cwd": str(BASE_DIR / "Specialized"),
        "script": "specialized_actualizar_completo.py",
        "output": "Specialized Completo.xlsx",
    },
    {
        "id": "casaideas",
        "name": "Casa Ideas",
        "cwd": str(BASE_DIR / "Casa ideas"),
        "script": "casaideas_actualizar_completo.py",
        "output": "casaideas_catalogo_completo_latest.xlsx",
    },
    {
        "id": "decathlon",
        "name": "Decathlon",
        "cwd": str(BASE_DIR / "Decathlon"),
        "script": "decathlon_actualizar_completo.py",
        "output": "decathlon_catalogo_completo_latest.xlsx",
    },
]


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Actualizador Tiendas")
        self.geometry("1100x720")
        self.minsize(900, 560)

        self.proc: subprocess.Popen[str] | None = None
        self.is_running = False
        self.buttons: list[ttk.Button] = []

        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        top = ttk.Frame(root)
        top.pack(fill="x")

        ttk.Label(top, text="Tienda:").pack(side="left")

        for cfg in STORES:
            b = ttk.Button(top, text=f"Actualizar {cfg['name']}", command=lambda c=cfg: self.run_store(c))
            b.pack(side="left", padx=(8, 0))
            self.buttons.append(b)

        self.btn_all = ttk.Button(top, text="Actualizar TODO", command=self.run_all)
        self.btn_all.pack(side="left", padx=(12, 0))
        self.buttons.append(self.btn_all)

        self.btn_stop = ttk.Button(top, text="Detener", command=self.stop_run, state="disabled")
        self.btn_stop.pack(side="left", padx=(8, 0))

        ttk.Button(top, text="Cerrar", command=self.destroy).pack(side="right")

        info = ttk.Label(
            root,
            text=(
                "Cada botón ejecuta el script oficial de su carpeta y genera el Excel actualizado en esa misma carpeta."
            ),
        )
        info.pack(fill="x", pady=(10, 4))

        self.txt = tk.Text(root, wrap="word", font=("Consolas", 10))
        self.txt.pack(fill="both", expand=True)
        sb = ttk.Scrollbar(self.txt, orient="vertical", command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")

        self.append("Listo para ejecutar.")
        for cfg in STORES:
            self.append(f"- {cfg['name']}: {cfg['output']}")

    def append(self, msg: str) -> None:
        self.txt.insert("end", msg + "\n")
        self.txt.see("end")
        self.update_idletasks()

    def set_busy(self, busy: bool) -> None:
        self.is_running = busy
        for b in self.buttons:
            b.configure(state="disabled" if busy else "normal")
        self.btn_stop.configure(state="normal" if busy else "disabled")

    def run_store(self, cfg: dict[str, str]) -> None:
        if self.is_running:
            return
        self.set_busy(True)
        self.append("")
        self.append(f"Iniciando: {cfg['name']}")
        th = threading.Thread(target=self._worker_one, args=(cfg,), daemon=True)
        th.start()

    def run_all(self) -> None:
        if self.is_running:
            return
        self.set_busy(True)
        self.append("")
        self.append("Iniciando: TODAS las tiendas (secuencial)")
        th = threading.Thread(target=self._worker_all, daemon=True)
        th.start()

    def stop_run(self) -> None:
        if self.proc and self.is_running:
            try:
                self.proc.terminate()
                self.append("Señal de detención enviada al proceso actual.")
            except Exception as exc:  # noqa: BLE001
                self.append(f"No se pudo detener: {exc}")

    def _run_cmd(self, cfg: dict[str, str]) -> int:
        cmd = [sys.executable, cfg["script"]]
        self.proc = subprocess.Popen(
            cmd,
            cwd=cfg["cwd"],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        assert self.proc.stdout is not None
        for line in self.proc.stdout:
            self.after(0, self.append, f"[{cfg['name']}] {line.rstrip()}")
        return self.proc.wait()

    def _worker_one(self, cfg: dict[str, str]) -> None:
        try:
            rc = self._run_cmd(cfg)
            if rc == 0:
                self.after(0, self.append, f"[{cfg['name']}] OK. Archivo: {Path(cfg['cwd']) / cfg['output']}")
                self.after(0, lambda: messagebox.showinfo("Actualizador Tiendas", f"{cfg['name']} actualizado."))
            else:
                self.after(0, self.append, f"[{cfg['name']}] Error (codigo {rc}).")
                self.after(0, lambda: messagebox.showerror("Actualizador Tiendas", f"Error al actualizar {cfg['name']} (codigo {rc})."))
        except Exception as exc:  # noqa: BLE001
            self.after(0, self.append, f"[{cfg['name']}] Excepcion: {exc}")
            self.after(0, lambda: messagebox.showerror("Actualizador Tiendas", str(exc)))
        finally:
            self.proc = None
            self.after(0, lambda: self.set_busy(False))

    def _worker_all(self) -> None:
        has_error = False
        try:
            for cfg in STORES:
                self.after(0, self.append, f"\n===== {cfg['name']} =====")
                rc = self._run_cmd(cfg)
                if rc == 0:
                    self.after(0, self.append, f"[{cfg['name']}] OK")
                else:
                    has_error = True
                    self.after(0, self.append, f"[{cfg['name']}] Error (codigo {rc})")
            if has_error:
                self.after(0, lambda: messagebox.showwarning("Actualizador Tiendas", "Termino con errores en una o mas tiendas."))
            else:
                self.after(0, lambda: messagebox.showinfo("Actualizador Tiendas", "Actualizacion completa OK en todas las tiendas."))
        except Exception as exc:  # noqa: BLE001
            self.after(0, self.append, f"[ALL] Excepcion: {exc}")
            self.after(0, lambda: messagebox.showerror("Actualizador Tiendas", str(exc)))
        finally:
            self.proc = None
            self.after(0, lambda: self.set_busy(False))


if __name__ == "__main__":
    App().mainloop()
