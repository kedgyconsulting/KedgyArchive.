import os
import queue
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from .core import Engine, inspect_book, read_documents, digest
from .covers import generate


class App:
    def __init__(self,root):
        self.root=root; root.title('Kedgy Archive V1.0'); root.geometry('1100x820'); root.minsize(900,680)
        root.configure(bg='#10121c')
        style=ttk.Style(); style.theme_use('clam')
        style.configure('.',background='#10121c',foreground='#eff4ff',fieldbackground='#202438')
        style.configure('TButton',background='#203f50',padding=8,foreground='#21e7ef')
        style.configure('TCombobox',fieldbackground='#202438',foreground='#eff4ff')
        style.map('TCombobox',fieldbackground=[('readonly','#202438')],foreground=[('readonly','#eff4ff')])
        style.configure('Accent.TButton',foreground='#ff48c4')
        self.excel=tk.StringVar(); self.source=tk.StringVar(); self.dest=tk.StringVar(); self.sheet=tk.StringVar(); self.mapping=tk.StringVar(value='Documento')
        self.report=tk.BooleanVar(value=False); self.queue=queue.Queue(); self.busy=False; self.rid=None; self.docs=[]; self.specs=[]; self.loaded_sha=None
        state=Path(os.environ.get('LOCALAPPDATA',str(Path.home())), 'KedgyArchive'); state.mkdir(exist_ok=True)
        self.database=state/'archive.sqlite3'
        box=ttk.Frame(root,padding=18); box.pack(fill='both',expand=True)
        ttk.Label(box,text='KEDGY ARCHIVE  V1.0',foreground='#21e7ef',font=('Segoe UI',22,'bold')).pack(anchor='w')
        ttk.Label(box,text='Archivo documental local • validación obligatoria del 100%',foreground='#ff48c4').pack(anchor='w',pady=(0,14))
        self.buttons=[]
        for title,var,is_excel in [('Excel masivo',self.excel,True),('Origen de PDFs',self.source,False),('Destino por proveedor',self.dest,False)]:
            row=ttk.Frame(box); row.pack(fill='x',pady=4)
            ttk.Label(row,text=title,width=24).pack(side='left'); ttk.Entry(row,textvariable=var,state='readonly').pack(side='left',fill='x',expand=True)
            self.button(row,'Seleccionar',lambda v=var,x=is_excel:self.pick(v,x)).pack(side='left',padx=6)
        row=ttk.Frame(box); row.pack(fill='x',pady=8)
        ttk.Label(row,text='Hoja').pack(side='left')
        self.sheets=ttk.Combobox(row,textvariable=self.sheet,state='readonly',width=26); self.sheets.pack(side='left',padx=8)
        self.sheets.bind('<<ComboboxSelected>>',lambda e:self.reset_docs())
        ttk.Label(row,text='Columna del folio').pack(side='left')
        self.maps=ttk.Combobox(row,textvariable=self.mapping,state='readonly',values=['Documento','Dcto_Prov'],width=16); self.maps.pack(side='left',padx=8)
        self.maps.bind('<<ComboboxSelected>>',lambda e:self.reset_docs())
        self.button(row,'Validar hoja / cargar proveedores',self.load).pack(side='left')
        self.info=ttk.Label(box,text='Seleccione un Excel. Revise el mapeo antes de cargar proveedores.',wraplength=1020); self.info.pack(anchor='w',pady=5)
        self.list=tk.Listbox(box,selectmode='extended',exportselection=False,bg='#202438',fg='#eff4ff',selectbackground='#8d276f',height=10,font=('Segoe UI',10))
        self.list.pack(fill='both',expand=True)
        row=ttk.Frame(box); row.pack(fill='x',pady=6)
        self.button(row,'Seleccionar todos',lambda:self.list.select_set(0,'end')).pack(side='left')
        ttk.Checkbutton(row,text='Reporte opcional en Excel',variable=self.report).pack(side='right')
        row=ttk.Frame(box); row.pack(fill='x',pady=6)
        self.button(row,'Procesar selección',self.start,style='Accent.TButton').pack(side='left')
        self.button(row,'Reprocesar incidencias',lambda:self.start(True)).pack(side='left',padx=8)
        self.button(row,'Recuperar ejecución',self.recover).pack(side='left')
        self.status=ttk.Label(box,text='Listo',foreground='#21e7ef'); self.status.pack(anchor='w',pady=6)
        self.text=tk.Text(box,bg='#0a0d14',fg='#d3dff5',height=11,state='disabled',wrap='word'); self.text.pack(fill='both',expand=True)
        root.protocol('WM_DELETE_WINDOW',self.close); root.after(100,self.poll)

    def button(self,parent,text,command,**kw):
        b=ttk.Button(parent,text=text,command=command,**kw); self.buttons.append(b); return b

    def log(self,msg):
        self.text.configure(state='normal'); self.text.insert('end',msg+'\n'); self.text.see('end'); self.text.configure(state='disabled')

    def reset_docs(self):
        self.docs=[]; self.list.delete(0,'end'); self.loaded_sha=None
        self.info.configure(text='Revise la columna del folio y valide la hoja seleccionada.')

    def pick(self,var,is_excel):
        p=filedialog.askopenfilename(filetypes=[('Excel masivo','*.xlsx')]) if is_excel else filedialog.askdirectory()
        if not p:return
        var.set(p)
        if is_excel:
            self.reset_docs()
            try:
                self.specs=inspect_book(p); self.sheets['values']=[s['sheet'] for s in self.specs]
                self.sheet.set(self.specs[0]['sheet'] if self.specs else '')
                self.log('Hojas detectadas: '+', '.join(s['sheet'] for s in self.specs))
                for s in self.specs:
                    if 'error' in s:self.log(s['sheet']+': '+s['error'])
            except Exception as e:messagebox.showerror('Excel inválido',str(e))

    def load(self):
        try:
            spec=next(s for s in self.specs if s['sheet']==self.sheet.get())
            fc=spec['columns'][self.mapping.get().upper()]
            self.docs=read_documents(self.excel.get(),spec,fc)
            self.loaded_sha=digest(self.excel.get())
            self.active_spec=dict(spec,folio_column=fc)
            self.providers=sorted({d.provider for d in self.docs})
            self.list.delete(0,'end')
            for p in self.providers:self.list.insert('end',p)
            samples=', '.join(d.kind+d.folio for d in self.docs[:5])
            self.info.configure(text=f'{len(self.docs)} filas; {len(self.providers)} proveedores. Mapeo: {self.mapping.get()}. Ejemplos: {samples}')
            self.log(self.info.cget('text'))
        except Exception as e:
            self.reset_docs(); messagebox.showerror('Validación de hoja',str(e))

    def recover(self):
        engine=Engine(self.database)
        try: runs=engine.db.execute('SELECT id,created FROM runs ORDER BY created DESC').fetchall()
        finally:engine.close()
        if not runs:messagebox.showinfo('Ejecuciones','No existen ejecuciones guardadas');return
        win=tk.Toplevel(self.root); win.title('Recuperar ejecución'); win.geometry('700x300')
        lb=tk.Listbox(win,exportselection=False);lb.pack(fill='both',expand=True)
        for rid,created in runs:lb.insert('end',created+' — '+rid)
        def select():
            if not lb.curselection():return
            self.rid=runs[lb.curselection()[0]][0]; win.destroy(); self.log('Ejecución recuperada: '+self.rid)
        ttk.Button(win,text='Recuperar',command=select).pack()

    def start(self,retry=False):
        if self.busy:return
        report_path=None
        try:
            if retry:
                if not self.rid:raise ValueError('Recupere o procese una ejecución primero')
                rid=self.rid
            else:
                if not self.source.get() or not self.dest.get(): raise ValueError('Seleccione manualmente origen y destino')
                if not self.docs or digest(self.excel.get())!=self.loaded_sha:raise ValueError('Cargue y valide la hoja actual')
                selected={self.providers[i] for i in self.list.curselection()}
                docs=[d for d in self.docs if d.provider in selected]
                engine=Engine(self.database)
                try:rid=engine.create_run(self.excel.get(),[self.active_spec],docs,self.source.get(),self.dest.get())
                finally:engine.close()
                self.rid=rid
            if self.report.get():
                report_path=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='Reporte_Archive_'+rid[:8]+'.xlsx',filetypes=[('Excel','*.xlsx')])
            self.busy=True
            for b in self.buttons:b.configure(state='disabled')
            self.sheets.configure(state='disabled');self.maps.configure(state='disabled');self.list.configure(state='disabled')
            self.status.configure(text='Procesando… ejecución '+rid)
            def worker():
                engine=Engine(self.database)
                result='CON INCIDENCIAS: revise el registro y reprocese'
                try:
                    ok=engine.process(rid,retry,lambda t:self.queue.put(('log',t)))
                    if ok:
                        self.queue.put(('log','Documentos validados al 100%. Generando carátulas con Excel…'))
                        try:
                            ok=generate(engine,rid,lambda t:self.queue.put(('log',t)))
                        except Exception as e:
                            ok=False; engine.event(rid,'Incidencia de carátulas: '+str(e)); self.queue.put(('log','Incidencia de carátulas: '+str(e)))
                    if ok: result='COMPLETO: documentos y carátulas validados'
                except Exception as e:
                    result='INCIDENCIA: '+str(e)
                    engine.event(rid,result)
                finally:
                    if report_path:
                        try:
                            engine.report(rid,report_path)
                            self.queue.put(('log','Reporte generado: '+report_path))
                        except Exception as e:
                            result+=' | REPORTE NO GENERADO: '+str(e)
                    engine.close()
                    self.queue.put(('done',result))
            threading.Thread(target=worker,daemon=True).start()
        except Exception as e:messagebox.showerror('No se pudo iniciar',str(e))

    def poll(self):
        try:
            while True:
                kind,msg=self.queue.get_nowait(); self.log(msg)
                if kind=='done':
                    self.busy=False;self.status.configure(text=msg)
                    for b in self.buttons:b.configure(state='normal')
                    self.sheets.configure(state='readonly');self.maps.configure(state='readonly');self.list.configure(state='normal')
        except queue.Empty:pass
        self.root.after(100,self.poll)

    def close(self):
        if self.busy:messagebox.showinfo('Proceso activo','Espere a que termine para conservar la trazabilidad.');return
        self.root.destroy()


def main():
    root=tk.Tk();App(root);root.mainloop()
