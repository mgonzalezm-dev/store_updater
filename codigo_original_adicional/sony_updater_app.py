#!/usr/bin/env python3
from __future__ import annotations
import subprocess, sys, threading, tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

BASE_DIR=Path(__file__).resolve().parent
class App(tk.Tk):
    def __init__(self)->None:
        super().__init__()
        self.title('Sony - Actualizador'); self.geometry('980x660'); self.minsize(860,520)
        self.proc=None; self.is_running=False
        root=ttk.Frame(self,padding=12); root.pack(fill='both',expand=True)
        top=ttk.Frame(root); top.pack(fill='x')
        self.btn=ttk.Button(top,text='Actualizar archivo Sony',command=self.run_update); self.btn.pack(side='left')
        ttk.Label(top,text='Postales:').pack(side='left',padx=(12,4))
        self.postals=tk.StringVar(value='8320000,2520000')
        ttk.Entry(top,textvariable=self.postals,width=24).pack(side='left')
        ttk.Button(top,text='Cerrar',command=self.destroy).pack(side='right')
        self.txt=tk.Text(root,wrap='word',font=('Consolas',10)); self.txt.pack(fill='both',expand=True,pady=(12,0))
        sb=ttk.Scrollbar(self.txt,orient='vertical',command=self.txt.yview); self.txt.configure(yscrollcommand=sb.set); sb.pack(side='right',fill='y')
        self.append('Listo para ejecutar.'); self.append('Salida principal: Sony Completo.xlsx')
    def append(self,m:str)->None:
        self.txt.insert('end',m+'\n'); self.txt.see('end'); self.update_idletasks()
    def run_update(self)->None:
        if self.is_running: return
        self.is_running=True; self.btn.configure(state='disabled'); self.append(''); self.append('Iniciando actualizacion Sony...')
        threading.Thread(target=self._worker,daemon=True).start()
    def _worker(self)->None:
        try:
            cmd=[sys.executable,'sony_actualizar_completo.py','--postal-codes',self.postals.get().strip() or '8320000,2520000']
            self.proc=subprocess.Popen(cmd,cwd=str(BASE_DIR),stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,encoding='utf-8',errors='replace')
            assert self.proc.stdout is not None
            for line in self.proc.stdout: self.after(0,self.append,line.rstrip())
            rc=self.proc.wait()
            if rc==0:
                self.after(0,self.append,''); self.after(0,self.append,'Proceso completado OK.'); self.after(0,lambda:messagebox.showinfo('Sony','Actualizacion completada.'))
            else:
                self.after(0,self.append,''); self.after(0,self.append,f'Proceso finalizo con error ({rc}).'); self.after(0,lambda:messagebox.showerror('Sony',f'Error en actualizacion (codigo {rc}).'))
        except Exception as exc:
            self.after(0,self.append,f'Error: {exc}'); self.after(0,lambda:messagebox.showerror('Sony',str(exc)))
        finally:
            self.proc=None; self.is_running=False; self.after(0,lambda:self.btn.configure(state='normal'))

if __name__=='__main__': App().mainloop()
