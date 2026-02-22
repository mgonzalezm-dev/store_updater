#!/usr/bin/env python3
from __future__ import annotations

import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import messagebox, ttk

ROOT = Path(__file__).resolve().parent
TIENDAS = ROOT / 'tiendas'

TOOLS = {
    'windows': [
        ('Python 3.11 (Windows)', 'https://www.python.org/downloads/windows/'),
        ('Google Chrome', 'https://www.google.com/chrome/'),
    ],
    'mac': [
        ('Python 3.11 (macOS)', 'https://www.python.org/downloads/macos/'),
        ('Google Chrome', 'https://www.google.com/chrome/'),
    ],
}

STORES = [
    {
        'name': 'Sony',
        'cwd': TIENDAS / 'sony',
        'script': 'sony_actualizar_completo.py',
        'output': 'Sony Completo.xlsx',
    },
    {
        'name': 'Specialized',
        'cwd': TIENDAS / 'specialized',
        'script': 'specialized_actualizar_completo.py',
        'output': 'Specialized Completo.xlsx',
    },
    {
        'name': 'Casa Ideas',
        'cwd': TIENDAS / 'casa_ideas',
        'script': 'casaideas_actualizar_completo.py',
        'output': 'casaideas_catalogo_completo_latest.xlsx',
    },
    {
        'name': 'Decathlon',
        'cwd': TIENDAS / 'decathlon',
        'script': 'decathlon_actualizar_completo.py',
        'output': 'decathlon_catalogo_completo_latest.xlsx',
    },
]


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title('App Tiendas - Compartible')
        self.geometry('1180x760')
        self.minsize(980, 620)

        self.proc = None
        self.is_running = False
        self.buttons: list[ttk.Button] = []
        self.os_var = tk.StringVar(value='windows')

        root = ttk.Frame(self, padding=12)
        root.pack(fill='both', expand=True)

        top = ttk.Frame(root)
        top.pack(fill='x')

        ttk.Label(top, text='Sistema destino:').pack(side='left')
        ttk.Radiobutton(top, text='Windows', variable=self.os_var, value='windows', command=self.refresh_tools).pack(side='left', padx=(8, 0))
        ttk.Radiobutton(top, text='macOS', variable=self.os_var, value='mac', command=self.refresh_tools).pack(side='left', padx=(8, 0))

        ttk.Button(top, text='Abrir carpeta paquete', command=self.open_root).pack(side='left', padx=(14, 0))
        ttk.Button(top, text='Cerrar', command=self.destroy).pack(side='right')

        sec_tools = ttk.LabelFrame(root, text='Descarga de herramientas')
        sec_tools.pack(fill='x', pady=(12, 8))
        self.tools_bar = ttk.Frame(sec_tools)
        self.tools_bar.pack(fill='x', padx=8, pady=8)

        sec_run = ttk.LabelFrame(root, text='Actualizadores de tiendas')
        sec_run.pack(fill='x', pady=(0, 8))
        run_bar = ttk.Frame(sec_run)
        run_bar.pack(fill='x', padx=8, pady=8)

        for cfg in STORES:
            b = ttk.Button(run_bar, text=f"Actualizar {cfg['name']}", command=lambda c=cfg: self.run_store(c))
            b.pack(side='left', padx=(0, 8))
            self.buttons.append(b)

        self.btn_all = ttk.Button(run_bar, text='Actualizar TODO', command=self.run_all)
        self.btn_all.pack(side='left', padx=(8, 8))
        self.buttons.append(self.btn_all)

        self.btn_stop = ttk.Button(run_bar, text='Detener', command=self.stop_current, state='disabled')
        self.btn_stop.pack(side='left')

        sec_info = ttk.LabelFrame(root, text='Salida')
        sec_info.pack(fill='both', expand=True)
        self.txt = tk.Text(sec_info, wrap='word', font=('Consolas', 10))
        self.txt.pack(fill='both', expand=True, padx=8, pady=8)
        sb = ttk.Scrollbar(self.txt, orient='vertical', command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')

        self.refresh_tools()
        self.append('Paquete listo para compartir.')
        self.append('El destinatario puede usar start_windows.bat o start_mac.command.')

    def append(self, msg: str) -> None:
        self.txt.insert('end', msg + '\n')
        self.txt.see('end')
        self.update_idletasks()

    def open_root(self) -> None:
        webbrowser.open(ROOT.as_uri())

    def refresh_tools(self) -> None:
        for w in self.tools_bar.winfo_children():
            w.destroy()
        os_key = self.os_var.get()
        for label, url in TOOLS[os_key]:
            ttk.Button(self.tools_bar, text=label, command=lambda u=url: webbrowser.open(u)).pack(side='left', padx=(0, 8))

    def set_busy(self, busy: bool) -> None:
        self.is_running = busy
        for b in self.buttons:
            b.configure(state='disabled' if busy else 'normal')
        self.btn_stop.configure(state='normal' if busy else 'disabled')

    def stop_current(self) -> None:
        if self.proc and self.is_running:
            try:
                self.proc.terminate()
                self.append('Proceso actual detenido por usuario.')
            except Exception as exc:
                self.append(f'No se pudo detener: {exc}')

    def _run_cmd(self, cfg: dict) -> int:
        cmd = [sys.executable, cfg['script']]
        self.proc = subprocess.Popen(
            cmd,
            cwd=str(cfg['cwd']),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding='utf-8',
            errors='replace',
        )
        assert self.proc.stdout is not None
        for line in self.proc.stdout:
            self.after(0, self.append, f"[{cfg['name']}] {line.rstrip()}")
        return self.proc.wait()

    def run_store(self, cfg: dict) -> None:
        if self.is_running:
            return
        self.set_busy(True)
        self.append(f"\nIniciando: {cfg['name']}")
        threading.Thread(target=self._worker_one, args=(cfg,), daemon=True).start()

    def run_all(self) -> None:
        if self.is_running:
            return
        self.set_busy(True)
        self.append('\nIniciando: TODAS las tiendas')
        threading.Thread(target=self._worker_all, daemon=True).start()

    def _worker_one(self, cfg: dict) -> None:
        try:
            rc = self._run_cmd(cfg)
            if rc == 0:
                out_path = cfg['cwd'] / cfg['output']
                self.after(0, self.append, f"[{cfg['name']}] OK -> {out_path}")
                self.after(0, lambda: messagebox.showinfo('App Tiendas', f"{cfg['name']} actualizado."))
            else:
                self.after(0, self.append, f"[{cfg['name']}] Error ({rc})")
                self.after(0, lambda: messagebox.showerror('App Tiendas', f"Error en {cfg['name']} ({rc})"))
        except Exception as exc:
            self.after(0, self.append, f"[{cfg['name']}] Excepcion: {exc}")
            self.after(0, lambda: messagebox.showerror('App Tiendas', str(exc)))
        finally:
            self.proc = None
            self.after(0, lambda: self.set_busy(False))

    def _worker_all(self) -> None:
        had_error = False
        try:
            for cfg in STORES:
                self.after(0, self.append, f"\n===== {cfg['name']} =====")
                rc = self._run_cmd(cfg)
                if rc == 0:
                    self.after(0, self.append, f"[{cfg['name']}] OK")
                else:
                    had_error = True
                    self.after(0, self.append, f"[{cfg['name']}] Error ({rc})")
            if had_error:
                self.after(0, lambda: messagebox.showwarning('App Tiendas', 'Termino con errores en una o mas tiendas.'))
            else:
                self.after(0, lambda: messagebox.showinfo('App Tiendas', 'Actualizacion completa OK.'))
        except Exception as exc:
            self.after(0, self.append, f"[ALL] Excepcion: {exc}")
            self.after(0, lambda: messagebox.showerror('App Tiendas', str(exc)))
        finally:
            self.proc = None
            self.after(0, lambda: self.set_busy(False))


if __name__ == '__main__':
    App().mainloop()
