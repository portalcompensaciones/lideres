"""Genera lideres.js: el equipo de cada líder, cifrado con el DNI del líder.
Uso: python scripts/build_lideres.py ruta/al/excel.xlsx lideres.js

Quién es líder:
- Si el Excel tiene una hoja LIDERES (columnas LIDER y DNI), SOLO entran los líderes de esa
  lista (para quitarle el acceso a alguien, borra su fila).
  LIDER = el nombre tal como aparece en la columna LIDER de DETALLE (ej. JUAN CASTILLO).
- Si no la tiene, se busca a cada líder en DETALLE por nombre (todas las palabras del
  nombre corto deben estar en su nombre completo) y se usa ese DNI si hay una sola
  coincidencia con cargo de jefatura/gerencia.
Un líder ve a quienes lo tienen como líder directo y, si es "jefe en copia" (CC/),
también a los equipos de esos líderes."""
import openpyxl, json, os, sys, re, hashlib, base64, datetime as dt, collections, unicodedata
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ITER = 60000
SEV = {'VENCIDAS': 0, 'PROX A VENCER': 1, 'NO': 2}
norm = lambda s: unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper().strip()
clean = lambda s: re.sub(r'\s+', ' ', norm(s))

def split_lider(v):
    if not v or v == 0: return None, None
    s = clean(v).replace('CC/ ', 'CC/')
    if ' CC/' in s:
        a, b = s.split(' CC/', 1); return a.strip(), b.strip()
    return s, None

def main(src, out):
    wb = openpyxl.load_workbook(src, data_only=True)
    d = wb['DETALLE']
    hrow = next(r for r in range(1, 30) if any(str(c.value).strip().upper() == 'DNI' for c in d[r] if c.value))
    hdr = [str(c.value).strip().upper() if c.value else '' for c in d[hrow]]
    def col(p):
        for i, h in enumerate(hdr):
            if h.startswith(p): return i
        raise SystemExit(f'No se encontró la columna "{p}" en DETALLE')
    C = {k: col(k) for k in ['CODIGO', 'APELLIDOS Y NOMBRES', 'DNI', 'CARGO', 'LIDER', 'TIPO DE TRABAJADOR', 'AREA',
                             'PROGRAMAR DIAS PENDIENTES', 'RIESGO A VENCER', 'DIAS CRITICOS', 'DIAS PNDTS', 'DIAS TRUNCOS', 'SALDO EN DIAS AL']}
    corte = None
    for r in range(1, hrow):
        for c in d[r]:
            if isinstance(c.value, dt.datetime): corte = c.value
    goz = collections.Counter(); gy = None
    for r in wb['Gozadas'].iter_rows(min_row=3, values_only=True):
        if r[0] and isinstance(r[2], dt.datetime):
            goz[str(r[0]).strip()] += r[4] or 0; gy = max(gy or 0, r[2].year)
    def dni_of(v):
        return str(int(v)).zfill(8) if isinstance(v, (int, float)) else str(v).strip().upper()
    people = []
    for r in d.iter_rows(min_row=hrow + 1, values_only=True):
        if not r[C['CODIGO']]: continue
        g = lambda k: r[C[k]] or 0
        dl, cc = split_lider(r[C['LIDER']])
        pe = round(g('DIAS CRITICOS') + g('DIAS PNDTS')); tr = round(g('DIAS TRUNCOS'))
        people.append(dict(n=str(r[C['APELLIDOS Y NOMBRES']]).strip(), c=str(r[C['CARGO']] or '').strip(),
            a=str(r[C['AREA']] or '').strip(), t=str(r[C['TIPO DE TRABAJADOR']] or '').strip(),
            rg=(r[C['RIESGO A VENCER']] or 'NO').strip(), pr=str(r[C['PROGRAMAR DIAS PENDIENTES']] or '').strip(),
            pe=pe, tr=tr, gz=int(round(goz.get(str(r[C['CODIGO']]).strip(), 0))),
            dl=dl, cc=cc, dni=dni_of(r[C['DNI']]) if r[C['DNI']] else ''))
    lideres = sorted({p['dl'] for p in people if p['dl']} | {p['cc'] for p in people if p['cc']})
    # DNI de cada líder
    mapa = {}
    if 'LIDERES' in wb.sheetnames:
        ws = wb['LIDERES']
        h = [clean(c.value) if c.value else '' for c in ws[1]]
        il, idn = h.index('LIDER'), h.index('DNI')
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[il] and r[idn]: mapa[clean(r[il])] = dni_of(r[idn])
    sin = []
    con_hoja = 'LIDERES' in wb.sheetnames
    for L in lideres:
        if L in mapa or con_hoja: continue  # con hoja LIDERES, solo entran los que están en ella
        toks = L.split()
        m = [p for p in people if all(t in clean(p['n']).split() for t in toks)]
        jef = [p for p in m if re.search(r'JEFE|GERENTE|GRTE|SECRETARIA|SUPERV|COORD', clean(p['c']))]
        cand = jef if len(jef) == 1 else (m if len(m) == 1 else [])
        if cand: mapa[L] = cand[0]['dni']
        else: sin.append(L)
    # equipos
    plain = {}
    for L in lideres:
        dni = mapa.get(L)
        if not dni: continue
        team = [p for p in people if p['dl'] == L or p['cc'] == L]
        if not team: continue
        me = next((p for p in people if p['dni'] == dni), None)
        rec = dict(l=me['n'] if me else L.title(), lc=me['c'] if me else '',
                   e=[{k: p[k] for k in ('n', 'c', 'a', 't', 'rg', 'pr', 'pe', 'tr', 'gz', 'dl')} for p in
                      sorted(team, key=lambda p: (SEV.get(p['rg'], 3), -(p['pe'] + p['tr']), p['n']))])
        if dni in plain:  # mismo DNI con dos nombres de líder (ej. CARLA y CARLA SAWADA): unir equipos
            seen = {x['n'] for x in plain[dni]['e']}; plain[dni]['e'] += [x for x in rec['e'] if x['n'] not in seen]
        else: plain[dni] = rec
    meta = dict(iter=ITER, n=len(plain), corte=corte.strftime('%d/%m/%Y') if corte else '', gy=gy or '')
    huella = hashlib.sha256(json.dumps([meta, plain], sort_keys=True, ensure_ascii=False).encode()).hexdigest()
    vfile = os.path.join(os.path.dirname(os.path.abspath(out)), 'lideres.version')
    if sin: print('AVISO: líderes sin DNI (agrégalos en la hoja LIDERES):', ', '.join(sin))
    if os.path.exists(out) and os.path.exists(vfile) and open(vfile).read().strip() == huella:
        print('Sin cambios en lideres.js'); return
    salt = os.urandom(16); recs = {}
    for dni, rec in plain.items():
        key = hashlib.pbkdf2_hmac('sha256', dni.encode(), salt, ITER)
        iv = os.urandom(12)
        recs[hashlib.sha256(key).hexdigest()[:24]] = base64.b64encode(iv + AESGCM(key).encrypt(iv, json.dumps(rec, ensure_ascii=False).encode(), None)).decode()
    meta['salt'] = base64.b64encode(salt).decode()
    with open(out, 'w', encoding='utf-8') as f:
        f.write('const LMETA=' + json.dumps(meta) + ';\nconst LDATA=' + json.dumps(recs, separators=(',', ':')) + ';\n')
    open(vfile, 'w').write(huella + '\n')
    print(f'lideres.js generado: {len(recs)} líderes')
    for dni, rec in sorted(plain.items(), key=lambda x: -len(x[1]['e'])):
        print(f"  {rec['l']} ({rec['lc']}): {len(rec['e'])} personas")

if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
