"""Arma scripts/privado/premios/data.json (en el repo va SOLO cifrado con la clave personal) leyendo:
  - el Excel del esquema de premios (montos y escalas: aca no se escribe ningun monto, el repo es publico)
  - "Objetivos <Mes> <Anio>.xlsx" (hojas Vend x prov): objetivo por vendedor y empresa de cada mes.
Uso, cada mes que se cargan objetivos:
  python scripts/cargar-premios.py <esquema.xlsx> <AAAA-MM> <Objetivos.xlsx>
  scripts/protect-tableros.ps1 -Modo Cifrar -DocsDir scripts/privado -Tableros premios
Si ya existe data.json (descifrado) conserva los otros meses."""
import sys, json, os
import openpyxl
esq, mes, objx = sys.argv[1:4]
dst = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'privado', 'premios', 'data.json')
old = json.load(open(dst, encoding='utf-8')) if os.path.exists(dst) else {}
if not old and os.path.exists(dst.replace('data.json', 'data.enc.json')):
    sys.exit('Primero descifrar premios (protect-tableros.ps1 -Modo Descifrar -DocsDir scripts/privado -Tableros premios): si no, se pierden los otros meses.')
ws = openpyxl.load_workbook(esq, data_only=True).worksheets[0]
v = lambda a: ws[a].value
def ancho(cols, ft, fm, base):           # escala horizontal (Softys / Ayudin)
    b = v(base); return [[v(f'{c}{ft}'), round(v(f'{c}{fm}') / b, 6)] for c in cols]
def alto(ct, cm, f0, f1, base):          # escala vertical
    b = v(base); return [[v(f'{ct}{i}'), round(v(f'{cm}{i}') / b, 6)] for i in range(f0, f1 + 1)]
def pares(ct, cm, f0, f1): return [[v(f'{ct}{i}'), v(f'{cm}{i}')] for i in range(f0, f1 + 1)]
def rol(A, B, C, cols, sup):
    n = 1 if sup else 0
    lk = 0.60 if sup else 0.65           # C3/O3, B15/N15, C22/O22, B34/N34 del Excel
    e = {
     'softys':   dict(base=v(f'{B}11'), pasos=ancho(cols, 6, 11, f'{B}11'), llaveCob=lk, llaveVol=lk, pnp=pares(A, B, 17, 19 + n)),
     'ayudin':   dict(base=v(f'{B}30'), pasos=ancho(cols, 24, 30, f'{B}30'), llaveCob=lk, llaveVol=lk, pnp=pares(A, B, 36, 38 + n)),
     'ilolay':   dict(base=v(f'{C}46'), pasos=alto(B, C, 44, 48, f'{C}46'), llaveCob=.30, llaveVol=.30, pnp=pares(A, B, 53, 55)),
     'georgalos':dict(base=v(f'{C}63'), pasos=alto(B, C, 61, 65, f'{C}63'), llaveCob=.30, llaveVol=.30, pnp=pares(A, B, 70, 72)),
     'cepas':    dict(base=v(f'{C}79'), pasos=alto(B, C, 77, 81, f'{C}79')),
     'riosma':   dict(base=v(f'{C}88'), pasos=alto(B, C, 86, 90, f'{C}88')),
     'otm':      dict(base=v(f'{C}97'), pasos=alto(B, C, 95, 99, f'{C}97')),
    }
    return e
vend = dict(empresas=rol('A', 'B', 'C', 'CDEFGH', False), polinomica=v('B109'), rechazos=v('B117'), total=v('B118'))
sup = dict(empresas=rol('M', 'N', 'O', 'OPQRST', True), polinomica=v('N109'), rechazos=v('N117'), total=v('N119'), cobranzas=v('N118'))
sin = json.loads(json.dumps(vend))       # vendedores que no venden Ilolay ni Riosma (E105:G119)
for k in ('ilolay', 'riosma'): del sin['empresas'][k]
for k, c in (('softys', 'G105'), ('ayudin', 'G107'), ('georgalos', 'G112'), ('cepas', 'G114'), ('otm', 'G116')): sin['empresas'][k]['base'] = v(c)
sin.update(polinomica=v('G109'), rechazos=v('G117'), total=v('G118'))
# controles contra el resumen "Al 100%" del propio Excel
suma = lambda r: sum(e['base'] + (e['pnp'][0][1] if e.get('pnp') else 0) for e in r['empresas'].values()) + r['polinomica'] + r['rechazos'] + r['total'] + r.get('cobranzas', 0)
assert suma(vend) == v('B119'), (suma(vend), v('B119'))
assert suma(sin) == v('G119'), (suma(sin), v('G119'))
dif_sup = sum(sup['empresas'][k]['pnp'][1][1] - sup['empresas'][k]['pnp'][0][1] for k in ('softys', 'ayudin'))  # el resumen toma el 2do escalon
assert suma(sup) + dif_sup == v('N120'), (suma(sup), dif_sup, v('N120'))
wb = openpyxl.load_workbook(objx, data_only=True)
COL = {'softys': ['Softys'], 'ayudin': ['Grupo Ayudin'], 'ilolay': ['Ilolay'], 'georgalos': ['Georgalos'], 'cepas': ['Cepas'], 'riosma': ['Riosma'], 'otm': ['Ledesma', 'Ecovita', 'Otros']}
def hoja(pref):
    ws = wb[next(s for s in wb.sheetnames if s.startswith(pref))]; h = [c.value for c in ws[4]]; out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        if len(r) < 3 or r[2] != 'Preventa': continue
        d = dict(zip(h, r)); cod = str(r[0]).split()[0].lstrip('0')
        o = {k: round(sum(d[c] or 0 for c in cs)) for k, cs in COL.items()}
        o['total'] = round(d['Objetivo total']); out[cod] = o
        assert abs(sum(o[k] for k in COL) - o['total']) < 20, (cod, o)
    return out
meses = old.get('meses', {})
corr = 'Vend x prov correcto' if any(s.startswith('Vend x prov correcto') for s in wb.sheetnames) else 'Vend x prov equilibrio'
meses[mes] = {'correcto': hoja(corr), 'ideal': hoja('Vend x prov ideal')}
json.dump({'esquema': {'vendedor': vend, 'sinIlolay': sin, 'supervisor': sup}, 'supervisores': [{'nombre': 'Bruno Centurion', 'cobranzas': True}, {'nombre': 'Johana Vigil', 'cobranzas': False}], 'meses': meses}, open(dst, 'w', encoding='utf-8'), ensure_ascii=False)
print('OK', mes, len(meses[mes]['ideal']), 'vendedores | meses:', list(meses))
