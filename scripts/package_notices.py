"""Copiar avisos de dependencias redistribuidas; sin datos del usuario."""
from pathlib import Path
from importlib.metadata import distribution
import sys

out=Path('release')/'LICENCIAS';out.mkdir(parents=True,exist_ok=True)
for name in ['openpyxl','et_xmlfile','pypdf','pywin32','pyinstaller','pyinstaller-hooks-contrib']:
    dist=distribution(name)
    notices=[]
    for f in dist.files or []:
        if any(word in f.name.lower() for word in ['license','licence','copying','notice']):
            p=Path(dist.locate_file(f))
            if p.is_file():
                notices.append((str(f),p.read_text(encoding='utf-8',errors='replace')))
    # METADATA conserva también las declaraciones de licencia del paquete.
    text=dist.read_text('METADATA') or ''
    for filename,content in notices:text+='\n\n--- '+filename+' ---\n'+content
    (out/(name+'.txt')).write_text(text,encoding='utf-8')
license_path=Path(sys.base_prefix)/'LICENSE.txt'
if not license_path.exists():raise RuntimeError('No se encontró licencia de Python en el runner')
(out/'Python.txt').write_text(license_path.read_text(encoding='utf-8'),encoding='utf-8')
