from __future__ import annotations
import hashlib
import json
import os
import re
import shutil
import sqlite3
import tempfile
import unicodedata
import uuid
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, asdict
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook, Workbook
from pypdf import PdfReader


def norm(value):
    return ''.join(c for c in unicodedata.normalize('NFKD', str(value or '').strip()).upper() if not unicodedata.combining(c))


def token(value):
    if isinstance(value, bool) or value is None:
        raise ValueError('Tipo/folio vacío o inválido')
    if isinstance(value, float):
        if not value.is_integer():
            raise ValueError('Folio no entero')
        value = int(value)
    return str(value).strip().upper()


def file_key(path):
    m = re.match(r'^([A-Za-z]+)([0-9]+)', Path(path).stem)
    return (m[1].upper(), m[2]) if m else None


def digest(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for block in iter(lambda: f.read(1024 * 1024), b''):
            h.update(block)
    return h.hexdigest()


def safe_name(value):
    value = ' '.join(re.sub(r'[\\/:*?"<>|\x00-\x1f]', ' ', value).split()).rstrip('. ')
    if not value or value.upper().split('.')[0] in {'CON', 'PRN', 'AUX', 'NUL', *(f'COM{i}' for i in range(1,10)), *(f'LPT{i}' for i in range(1,10))}:
        raise ValueError('Nombre de carpeta inválido para Windows')
    return value


def pdf_check(path):
    """Validación estructural completa, sin omitir páginas ni aceptar cifrado."""
    with open(path, 'rb') as f:
        if f.read(5) != b'%PDF-':
            raise ValueError('No es PDF')
        f.seek(0)
        pdf = PdfReader(f, strict=True)
        if pdf.is_encrypted:
            raise ValueError('PDF protegido/cifrado')
        if len(pdf.pages) == 0:
            raise ValueError('PDF sin páginas')
        for page in pdf.pages:
            _ = page.mediabox
            contents = page.get_contents()
            if contents is not None:
                contents.get_data()
    return digest(path)


@dataclass(frozen=True)
class Document:
    sheet: str
    row: int
    provider: str
    provider_id: str
    kind: str
    folio: str

    @property
    def key(self):
        return self.kind, self.folio


def preflight_book(path):
    """Rechazar protecciones y elementos que Excel podría actualizar externamente."""
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            low=name.lower()
            if any(k in low for k in ('externallinks/', 'connections.xml', 'querytables/', 'vbaproject', 'embeddings/')):
                raise ValueError('Libro con vínculos, conexiones, macros u objetos externos: procesamiento bloqueado')
            if low.endswith('.rels'):
                tree=ET.fromstring(archive.read(name))
                if any(e.attrib.get('TargetMode','').lower()=='external' for e in tree.iter()):
                    raise ValueError('Libro con relaciones externas: procesamiento bloqueado')
            if low.startswith('xl/') and low.endswith('.xml'):
                tree=ET.fromstring(archive.read(name))
                for e in tree.iter():
                    tag=e.tag.rsplit('}',1)[-1]
                    if tag in ('sheetProtection','workbookProtection','fileSharing'):
                        if tag!='workbookProtection' or any(str(v).lower() not in ('0','false','') for v in e.attrib.values()):
                            raise ValueError('Libro/hoja protegido o con restricción de edición')
                    if tag=='f' and re.search(r'(?:WEBSERVICE|RTD|STOCKHISTORY|IMAGE|CUBE[A-Z]*|HYPERLINK)\s*\(',e.text or '',re.I):
                        raise ValueError('Fórmula con acceso externo: procesamiento bloqueado')


def inspect_book(path):
    preflight_book(path)
    # Nunca guardar con openpyxl: conserva logos y objetos al usar COM después.
    wb = load_workbook(path, read_only=True, data_only=False)
    if wb.security and wb.security.lockStructure:
        wb.close()
        raise ValueError('Libro protegido')
    result = []
    required = {'TPODCTO', 'DOCUMENTO', 'DCTO_PROV', 'PROVEEDOR', 'NOMBRE_PROVEEDOR', 'SALDO'}
    try:
        for ws in wb:
            found = None
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 100)):
                heads = [norm(c.value) for c in row]
                if required.issubset(heads):
                    if any(heads.count(k) != 1 for k in required):
                        raise ValueError(f'{ws.title}: encabezados duplicados')
                    found = {'sheet': ws.title, 'header': row[0].row, 'columns': {k:heads.index(k)+1 for k in required}}
                    break
            result.append(found or {'sheet':ws.title, 'error':'Faltan encabezados requeridos en las primeras 100 filas'})
    finally:
        wb.close()
    return result


def read_documents(path, spec, folio_column=None):
    if 'error' in spec:
        raise ValueError(spec['error'])
    wb = load_workbook(path, read_only=True, data_only=False)
    docs = []
    try:
        ws = wb[spec['sheet']]
        cols = spec['columns']
        for row in ws.iter_rows(min_row=spec['header']+1):
            def v(key): return row[cols[key]-1].value
            p = str(v('NOMBRE_PROVEEDOR') or '').strip()
            if not any(c.value is not None for c in row) or norm(p).startswith('TOTAL'):
                continue
            # No saltar filas documentales incompletas.
            if not p:
                if any(v(k) is not None for k in ('TPODCTO','DOCUMENTO','DCTO_PROV','PROVEEDOR','SALDO')):
                    raise ValueError(f'{ws.title}, fila {row[0].row}: falta proveedor')
                continue
            kind = token(v('TPODCTO'))
            fc = folio_column or cols['DOCUMENTO']
            cell = row[fc-1]
            folio = token(cell.value)
            if cell.data_type == 'f' or not re.fullmatch(r'[A-Z]+', kind) or not re.fullmatch(r'\d+', folio):
                raise ValueError(f'{ws.title}, fila {row[0].row}: tipo/folio inválido; revise mapeo Documento/Dcto_Prov')
            # Conservar ceros mostrados por formatos numéricos simples.
            if isinstance(cell.value, (int,float)) and re.fullmatch(r'0+', cell.number_format):
                folio = folio.zfill(len(cell.number_format))
            docs.append(Document(ws.title, row[0].row, p, str(v('PROVEEDOR') or '').strip(), kind, folio))
    finally:
        wb.close()
    return docs


class Engine:
    def __init__(self, database):
        self.db = sqlite3.connect(database)
        self.db.execute('PRAGMA journal_mode=WAL')
        self.db.executescript('''
        CREATE TABLE IF NOT EXISTS files(root TEXT,path TEXT,kind TEXT,folio TEXT,size INTEGER,mtime INTEGER,PRIMARY KEY(root,path));
        CREATE INDEX IF NOT EXISTS lookup ON files(root,kind,folio);
        CREATE TABLE IF NOT EXISTS events(run TEXT,created TEXT,message TEXT);
        CREATE TABLE IF NOT EXISTS runs(id TEXT PRIMARY KEY,created TEXT,manifest TEXT);
        CREATE TABLE IF NOT EXISTS results(run TEXT,provider TEXT,kind TEXT,folio TEXT,status TEXT,detail TEXT,target TEXT,sha TEXT,PRIMARY KEY(run,provider,kind,folio));
        ''')

    def close(self): self.db.close()

    def index(self, source):
        source = Path(source).resolve(strict=True)
        if not source.is_dir(): raise ValueError('Origen no es carpeta')
        root = str(source)
        pending = []
        def fail(err): raise err
        # Escaneo transaccional: un error de acceso conserva el índice anterior.
        for base, dirs, files in os.walk(source, onerror=fail, followlinks=False):
            for d in dirs:
                if Path(base,d).is_symlink() or Path(base,d).is_junction(): raise ValueError('Origen con enlaces: use un árbol de carpetas real')
            for name in files:
                p = Path(base,name)
                if p.suffix.lower() != '.pdf': continue
                if p.is_symlink(): raise ValueError('PDF enlazado no admitido')
                m = file_key(p)
                if m:
                    s=p.stat()
                    pending.append((root,str(p),m[0],m[1],s.st_size,s.st_mtime_ns))
        with self.db:
            self.db.execute('DELETE FROM files WHERE root=?',(root,))
            self.db.executemany('INSERT INTO files VALUES(?,?,?,?,?,?)',pending)
        return len(pending)

    def create_run(self, excel, specs, documents, source, dest):
        excel=Path(excel).resolve(strict=True); source=Path(source).resolve(strict=True); dest=Path(dest).resolve(strict=True)
        if not dest.is_dir() or not source.is_dir(): raise ValueError('Seleccione carpetas existentes')
        if source == dest or source in dest.parents or dest in source.parents:
            raise ValueError('Origen y destino deben ser árboles separados')
        preflight_book(excel)
        if not documents: raise ValueError('Seleccione al menos un proveedor con documentos')
        names={}
        for doc in documents:
            name=safe_name(doc.provider)
            if name.casefold() in names and names[name.casefold()] != doc.provider:
                raise ValueError('Colisión de nombres de carpetas: '+doc.provider)
            names[name.casefold()]=doc.provider
        ownership={}
        for doc in documents:
            ownership.setdefault(doc.key,set()).add((doc.provider_id,doc.provider))
        if any(len(v)>1 for v in ownership.values()):
            raise ValueError('Un tipo+folio pertenece a proveedores diferentes; revise Excel')
        rid=uuid.uuid4().hex
        manifest={'excel':str(excel),'excel_sha':digest(excel),'source':str(source),'dest':str(dest),'specs':specs,'docs':[asdict(d) for d in documents]}
        with self.db:
            self.db.execute('INSERT INTO runs VALUES(?,?,?)',(rid,datetime.now().isoformat(),json.dumps(manifest)))
            self.db.executemany('INSERT OR IGNORE INTO results VALUES(?,?,?,?,?,?,?,?)',[(rid,d.provider,d.kind,d.folio,'PENDIENTE','','','') for d in documents])
        return rid

    def event(self,rid,message):
        with self.db:
            self.db.execute('INSERT INTO events VALUES(?,?,?)',(rid,datetime.now().isoformat(),message))

    def manifest(self,rid):
        row=self.db.execute('SELECT manifest FROM runs WHERE id=?',(rid,)).fetchone()
        if not row: raise ValueError('Ejecución inexistente')
        return json.loads(row[0])

    def results(self,rid):
        return self.db.execute('SELECT provider,kind,folio,status,detail,target,sha FROM results WHERE run=? ORDER BY provider,kind,folio',(rid,)).fetchall()

    def process(self,rid,retry=False,log=lambda _:None):
        m=self.manifest(rid)
        if digest(m['excel']) != m['excel_sha']: raise ValueError('El Excel cambió: cree una ejecución nueva')
        self.index(m['source'])
        for provider,kind,folio,status,detail,target,sha in self.results(rid):
            if retry and status == 'VALIDADO': continue
            target_path=Path(m['dest'],safe_name(provider),f'{kind}{folio}.pdf')
            status='INCIDENCIA'; detail=''
            try:
                matches=self.db.execute('SELECT path FROM files WHERE root=? AND kind=? AND folio=?',(m['source'],kind,folio)).fetchall()
                if not matches: raise ValueError('PDF exacto no encontrado')
                hashes={}
                for (p,) in matches:
                    h=pdf_check(p)
                    hashes.setdefault(h,[]).append(p)
                if len(hashes)!=1: raise ValueError('Duplicados con contenido diferente')
                sha, paths=next(iter(hashes.items()))
                folder=target_path.parent
                folder.mkdir(exist_ok=True)
                if folder.is_symlink() or folder.resolve().parent != Path(m['dest']).resolve(): raise ValueError('Destino inseguro/enlazado')
                # Detectar otras variantes del mismo tipo/folio ya presentes.
                for p in folder.iterdir():
                    if p.suffix.lower()=='.pdf' and file_key(p)==(kind,folio) and p != target_path:
                        raise ValueError('Otro PDF con la misma combinación en destino')
                if target_path.exists():
                    if target_path.is_symlink() or pdf_check(target_path)!=sha:
                        raise ValueError('Destino existente distinto: no se sobrescribe')
                else:
                    fd,tmp=tempfile.mkstemp(prefix='.archive-',suffix='.tmp',dir=folder); os.close(fd)
                    try:
                        shutil.copyfile(paths[0],tmp)
                        if pdf_check(tmp)!=sha: raise ValueError('Copia no coincide con origen')
                        # No sobrescribir si apareció otro archivo mientras se copiaba.
                        with open(target_path,'xb') as out, open(tmp,'rb') as inp:
                            try:
                                shutil.copyfileobj(inp,out); out.flush(); os.fsync(out.fileno())
                            except BaseException:
                                out.close(); target_path.unlink(missing_ok=True); raise
                    finally: Path(tmp).unlink(missing_ok=True)
                if pdf_check(target_path)!=sha: raise ValueError('Falló validación final')
                status='VALIDADO'; detail=f'{len(paths)} copia(s) idéntica(s) en origen; SHA-256 verificado'
            except Exception as e:
                detail=str(e); sha=''
            with self.db:
                self.db.execute('UPDATE results SET status=?,detail=?,target=?,sha=? WHERE run=? AND provider=? AND kind=? AND folio=?',(status,detail,str(target_path),sha,rid,provider,kind,folio))
            log(f'{kind}{folio}: {status} — {detail}')
        return self.audit(rid)

    def audit(self,rid):
        """Revalidar 100% incluso al reprocesar solo incidencias."""
        m=self.manifest(rid)
        if digest(m['excel'])!=m['excel_sha']: raise ValueError('Excel modificado')
        rows=self.results(rid)
        for provider,kind,folio,status,detail,target,sha in rows:
            if status!='VALIDADO': continue
            try:
                sources=self.db.execute('SELECT path FROM files WHERE root=? AND kind=? AND folio=?',(m['source'],kind,folio)).fetchall()
                if not sources: raise ValueError('Documento ya no existe en origen')
                for (source_path,) in sources:
                    if pdf_check(source_path)!=sha: raise ValueError('Origen cambiado o duplicado distinto')
                if pdf_check(target)!=sha: raise ValueError('PDF destino alterado')
                folder=Path(target).parent
                same=[p for p in folder.iterdir() if p.suffix.lower()=='.pdf' and file_key(p)==(kind,folio)]
                if len(same)!=1: raise ValueError('Duplicidad en destino')
            except Exception as e:
                with self.db:
                    self.db.execute('UPDATE results SET status=?,detail=? WHERE run=? AND provider=? AND kind=? AND folio=?',('INCIDENCIA',str(e),rid,provider,kind,folio))
        rows=self.results(rid)
        return bool(rows) and all(r[3]=='VALIDADO' for r in rows)

    def report(self,rid,path):
        if Path(path).suffix.lower()!='.xlsx': raise ValueError('Reporte debe ser .xlsx')
        if Path(path).exists(): raise ValueError('El reporte ya existe; elija otro nombre')
        wb=Workbook(); ws=wb.active; ws.title='Ejecución'
        ws.append(['Proveedor','Tipo','Folio','Estado','Detalle','Destino','SHA-256'])
        for row in self.results(rid):
            ws.append(row)
            for c in ws[ws.max_row]:
                if isinstance(c.value,str): c.data_type='s' # prevenir fórmulas desde nombres externos
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        summary=wb.create_sheet('Control')
        summary.append(['Ejecución',rid]); summary.append(['Documentos requeridos',len(self.results(rid))])
        summary.append(['Documentos validados',sum(r[3]=='VALIDADO' for r in self.results(rid))])
        summary.append(['Validación','Existencia, unicidad, estructura PDF completa y SHA-256 de cada copia'])
        if self.db.execute("SELECT name FROM sqlite_master WHERE name='covers'").fetchone():
            cv=wb.create_sheet('Carátulas'); cv.append(['Proveedor','Estado','Detalle','Ruta','SHA-256'])
            for r in self.db.execute('SELECT provider,status,detail,path,sha FROM covers WHERE run=?',(rid,)):
                cv.append(r)
                for c in cv[cv.max_row]:
                    if isinstance(c.value,str):c.data_type='s'
        events=wb.create_sheet('Incidencias técnicas');events.append(['Fecha','Detalle'])
        for event in self.db.execute('SELECT created,message FROM events WHERE run=? ORDER BY created',(rid,)):
            events.append(event)
            for c in events[events.max_row]:c.data_type='s'
        wb.save(path)
