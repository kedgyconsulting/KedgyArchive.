"""Exportación nativa de Excel; no recrea estilos, logos ni tablas."""
import os
import shutil
import tempfile
from pathlib import Path
from collections import defaultdict
from pypdf import PdfWriter
from .core import safe_name, pdf_check, norm


def generate(engine,rid,log=lambda _:None):
    if os.name!='nt': raise RuntimeError('Carátulas requieren Windows y Microsoft Excel de escritorio')
    import pythoncom
    import win32com.client
    engine.index(engine.manifest(rid)['source'])
    if not engine.audit(rid): raise ValueError('Carátulas bloqueadas: validación documental inferior al 100%')
    m=engine.manifest(rid)
    specs={s['sheet']:s for s in m['specs']}
    grouped=defaultdict(lambda:defaultdict(list))
    for d in m['docs']: grouped[d['provider']][d['sheet']].append(d['row'])
    # Guardar evidencia de carátulas para reintentos sin repetir éxitos.
    engine.db.execute('CREATE TABLE IF NOT EXISTS covers(run TEXT,provider TEXT,status TEXT,detail TEXT,path TEXT,sha TEXT,PRIMARY KEY(run,provider))')
    engine.db.commit()
    pythoncom.CoInitialize()
    excel=None; wb=None
    try:
        with tempfile.TemporaryDirectory(prefix='KedgyArchive-') as tmp:
            copy=Path(tmp,Path(m['excel']).name); shutil.copyfile(m['excel'],copy)
            excel=win32com.client.DispatchEx('Excel.Application')
            excel.Visible=False; excel.DisplayAlerts=False; excel.EnableEvents=False
            excel.AutomationSecurity=3; excel.AskToUpdateLinks=False
            wb=excel.Workbooks.Open(str(copy),UpdateLinks=0,ReadOnly=False,Password='',WriteResPassword='',IgnoreReadOnlyRecommended=True)
            if wb.HasPassword: raise ValueError('Excel protegido con contraseña')
            if wb.ProtectStructure: raise ValueError('Libro protegido')
            for provider,sheets in grouped.items():
                output=Path(m['dest'],safe_name(provider),f'LISTADO PROVEEDOR - {safe_name(provider)}.pdf')
                old=engine.db.execute('SELECT status,path,sha FROM covers WHERE run=? AND provider=?',(rid,provider)).fetchone()
                try:
                    if old and old[0]=='VALIDADO':
                        try: intact=pdf_check(old[1])==old[2]
                        except Exception: intact=False
                        if intact:
                            log('Carátula ya validada: '+provider); continue
                    if len(str(output))>220: raise ValueError('Ruta de carátula mayor de 220 caracteres')
                    parts=[]
                    for title,selected_rows in sheets.items():
                        spec=specs[title]
                        if spec['header']!=13 or set(spec['columns'].values())!=set(range(1,7)):
                            raise ValueError('Plantilla no compatible con A1:F12 + encabezados fila 13; no se modifica el diseño')
                        ws=wb.Worksheets(title)
                        if ws.ProtectContents: raise ValueError('Hoja protegida')
                        if ws.AutoFilterMode: ws.AutoFilterMode=False
                        last=ws.UsedRange.Row+ws.UsedRange.Rows.Count-1
                        ws.Rows(f'14:{last}').Hidden=False
                        # Equivalente al filtro del macro: solo filas del proveedor, sin totales ajenos.
                        keep=set(selected_rows)
                        provider_col=spec['columns']['NOMBRE_PROVEEDOR']
                        for r in range(14,last+1):
                            label=str(ws.Cells(r,provider_col).Value or '').strip()
                            if norm(label)==norm('Total '+provider): keep.add(r)
                        # Incluir todas las filas del proveedor de esta hoja, verificadas en el manifiesto.
                        start=None
                        for r in range(14,last+2):
                            hidden=r<=last and r not in keep
                            if hidden and start is None: start=r
                            if not hidden and start is not None:
                                ws.Rows(f'{start}:{r-1}').Hidden=True; start=None
                        ps=ws.PageSetup
                        ps.Orientation=2; ps.Zoom=False; ps.FitToPagesWide=1; ps.FitToPagesTall=False
                        ps.CenterHorizontally=True; ps.CenterVertically=False
                        ps.PrintArea=f'$A$1:$F${max(keep)}'
                        excel.CalculateFull()
                        part=Path(tmp,f'part-{len(parts)}.pdf')
                        ws.ExportAsFixedFormat(0,str(part),0,True,False,OpenAfterPublish=False)
                        pdf_check(part); parts.append(part)
                        ws.Rows(f'14:{last}').Hidden=False
                    merged=Path(tmp,'cover.pdf')
                    if len(parts)==1: shutil.copyfile(parts[0],merged)
                    else:
                        writer=PdfWriter()
                        for p in parts: writer.append(str(p))
                        with open(merged,'wb') as f: writer.write(f)
                        writer.close()
                    sha=pdf_check(merged)
                    # Revalidar el 100% justo antes de publicar cada carátula.
                    engine.index(m['source'])
                    if not engine.audit(rid): raise ValueError('Documentos cambiaron: publicación bloqueada')
                    if output.exists():
                        if pdf_check(output)!=sha: raise ValueError('Carátula existente distinta; use destino limpio')
                    else:
                        with open(output,'xb') as out, open(merged,'rb') as inp:
                            try:
                                shutil.copyfileobj(inp,out); out.flush(); os.fsync(out.fileno())
                            except BaseException:
                                out.close(); output.unlink(missing_ok=True); raise
                    if pdf_check(output)!=sha: raise ValueError('Error de validación de carátula')
                    with engine.db:
                        engine.db.execute('INSERT OR REPLACE INTO covers VALUES(?,?,?,?,?,?)',(rid,provider,'VALIDADO','',str(output),sha))
                    log('Carátula validada: '+provider)
                except Exception as e:
                    with engine.db:
                        engine.db.execute('INSERT OR REPLACE INTO covers VALUES(?,?,?,?,?,?)',(rid,provider,'INCIDENCIA',str(e),str(output),''))
                    log('Incidencia de carátula: '+provider+' — '+str(e))
            return all(r[0]=='VALIDADO' for r in engine.db.execute('SELECT status FROM covers WHERE run=?',(rid,))) and engine.db.execute('SELECT COUNT(*) FROM covers WHERE run=?',(rid,)).fetchone()[0]==len(grouped)
    finally:
        try:
            if wb is not None: wb.Close(SaveChanges=False)
        finally:
            try:
                if excel is not None: excel.Quit()
            finally: pythoncom.CoUninitialize()
