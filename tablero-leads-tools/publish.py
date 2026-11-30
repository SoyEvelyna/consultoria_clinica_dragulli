"""Publica una actualización semanal del tablero de leads.
Uso: python3 -I publish.py SALIDA_DE_BUILD CORTE(YYYY-MM-DD) CARPETA_TABLERO
- SALIDA_DE_BUILD: carpeta generada por build.py (leads.json, turnos.json, xlsx sin datos personales).
- CARPETA_TABLERO: la carpeta tablero-leads del repositorio (index.html, data/, descargas/).
Actualiza el corte en index.html, copia los datos y el Excel, y escribe SALIDA_DE_BUILD/page.json
con la página para el tablero de Claude (archivo files/index.html del dashboard)."""
import sys, os, re, json, gzip, shutil

OUT, CORTE, SITE = sys.argv[1], sys.argv[2], sys.argv[3]
assert re.fullmatch(r'\d{4}-\d{2}-\d{2}', CORTE), CORTE

idx = os.path.join(SITE, 'index.html')
html = open(idx, encoding='utf-8').read()
html, n = re.subn(r"D1 = '\d{4}-\d{2}-\d{2}'", f"D1 = '{CORTE}'", html)
assert n == 3, f'se esperaban 3 cortes en la página y hay {n}'
open(idx, 'w', encoding='utf-8').write(html)

os.makedirs(os.path.join(SITE, 'data'), exist_ok=True)
with open(os.path.join(OUT, 'leads.json'), 'rb') as f:
    open(os.path.join(SITE, 'data', 'leads.bin'), 'wb').write(gzip.compress(f.read(), 9, mtime=0))
turnos = json.load(open(os.path.join(OUT, 'turnos.json'), encoding='utf-8'))
json.dump(turnos, open(os.path.join(SITE, 'data', 'turnos.json'), 'w', encoding='utf-8'), separators=(',', ':'), ensure_ascii=False)

desc = os.path.join(SITE, 'descargas')
os.makedirs(desc, exist_ok=True)
for f in os.listdir(desc):
    os.remove(os.path.join(desc, f))
shutil.copy(os.path.join(OUT, 'leads_dra_gulli_sin_datos_personales.xlsx'),
            os.path.join(desc, 'leads_dra_gulli_sin_datos_personales.xlsx'))

a = html.index('<div id="dash-root">\n') + len('<div id="dash-root">\n')
b = html.rindex('\n</div></body></html>')
json.dump({'text': html[a:b]}, open(os.path.join(OUT, 'page.json'), 'w', encoding='utf-8'), ensure_ascii=False)

leads = json.load(open(os.path.join(OUT, 'leads.json'), encoding='utf-8'))
L = [r for r in leads if r['tipo'] == 'lead']
print('publicado corte', CORTE, '| consultas', len(L), '| turnos', sum(r['estado'] == 'Turno' for r in L))
