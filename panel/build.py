# Genera panel/Codigo.gs (el archivo que se pega en Apps Script) desde panel/src/
import json, pathlib
here = pathlib.Path(__file__).parent
base = (here / 'src' / 'codigo_base.gs').read_text(encoding='utf-8')
html = (here / 'src' / 'panel.html').read_text(encoding='utf-8')
import re
idx = (here.parent / 'index.html').read_text(encoding='utf-8')
cat = re.search(r'(?:const|let) CATALOGO=(\[.*?\]);\n', idx).group(1)
(here / 'Codigo.gs').write_text(base.rstrip() + '\n\n// Lista inicial para crear la hoja Productos (solo se usa la primera vez)\nvar CATALOGO_INICIAL = ' + cat + ';\n\nvar PANEL_HTML = ' + json.dumps(html, ensure_ascii=False) + ';\n', encoding='utf-8')
print('ok')
