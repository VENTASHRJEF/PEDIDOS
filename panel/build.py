# Genera panel/Codigo.gs (el archivo que se pega en Apps Script) desde panel/src/
import json, pathlib
here = pathlib.Path(__file__).parent
base = (here / 'src' / 'codigo_base.gs').read_text(encoding='utf-8')
html = (here / 'src' / 'panel.html').read_text(encoding='utf-8')
(here / 'Codigo.gs').write_text(base.rstrip() + '\n\nvar PANEL_HTML = ' + json.dumps(html, ensure_ascii=False) + ';\n', encoding='utf-8')
print('ok')
