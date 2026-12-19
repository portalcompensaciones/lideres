"""Genera lideres.js: el equipo de cada líder, cifrado con el DNI del líder.
Uso: python scripts/build_lideres.py ruta/al/excel.xlsx lideres.js

Quién es líder:
- Si el Excel tiene una hoja LIDERES (columnas LIDER y DNI), SOLO entran los líderes de esa
  lista (para quitarle el acceso a alguien, borra su fila).
  LIDER = el nombre tal como aparece en la columna LIDER de DETALLE (ej. JUAN CASTILLO).
- Si no la tiene, se busca a cada líder en DETALLE por nombre (todas las palabras del
  nombre corto deben estar en su nombre completo) y se usa ese DNI si hay una sola
  coincidencia con cargo de jefatura/gerencia.
Un líder ve a quienes lo tienen como líder directo o en copia (CC/) y, en cascada,
a los equipos de esas personas cuando también son líderes. Nadie se ve a sí mismo."""
import openpyxl, json, os, sys, re, hashlib, base64, datetime as dt, collections, unicodedata
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ITER = 60000
SEV = {'VENCIDAS': 0, 'PROX A VENCER': 1, 'NO': 2}
norm = lambda s: unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper().strip()
clean = lambda s: re.sub(r'\s+', ' ', norm(s))


ERRORES_FORMULA = []
def num(v, col='', cod=''):
    """Valor numérico de una celda (también si viene de una fórmula). Si la fórmula dio error (#N/A, #¡DIV/0!...)
    o texto, se anota para detener la actualización con un mensaje claro (no se publica un 0 falso)."""
    if v is None or v == '': return 0
    if isinstance(v, bool): return int(v)
    if isinstance(v, (int, float)): return v
    try: return float(str(v).replace(',', '.').strip())
    except ValueError:
        ERRORES_FORMULA.append(f'Código {cod} · columna {col} · valor {v}'); return 0

def fallar_si_errores():
    """Si alguna celda de números tiene error de fórmula o texto, se detiene SIN publicar (la página queda con los datos anteriores)."""
    if ERRORES_FORMULA:
        sys.exit(f'ERROR: {len(ERRORES_FORMULA)} celda(s) del Excel tienen error de fórmula o texto donde debería haber un número. '
                 'Corrígelas y vuelve a ejecutar. No se publicó nada; la página sigue con los datos anteriores.\n  '
                 + '\n  '.join(ERRORES_FORMULA[:40]) + ('\n  ...' if len(ERRORES_FORMULA) > 40 else ''))

def split_lider(v):
    """'A CC/ B CC/ C' -> ('A', ['B', 'C']): A es el líder directo; B y C también ven a esa persona."""
    if not v or v == 0: return None, []
    parts = [x.strip() for x in re.split(r'\s*CC/\s*', clean(v)) if x.strip()]
    return (parts[0], parts[1:]) if parts else (None, [])

TIPOS = {'LLAMADO': 'LLA', 'AMONEST': 'AMO', 'SUSPENS': 'SUS'}

def na(v):
    v = str(v or '').strip()
    return '' if v.upper() in ('#N/A', 'N/A', 'NONE', '-') else v

def _fecha(v, mes, anio):
    """Fecha de la medida. Corrige fechas con día y mes invertidos usando la columna Mes."""
    if isinstance(v, dt.datetime):
        if mes and v.month != mes and v.day == mes and v.month <= 12:
            try: v = v.replace(month=v.day, day=v.month)
            except ValueError: pass
        return v
    m = re.match(r'\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})', str(v or ''))
    if m:
        try: return dt.datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError: return None
    return None

def leer_medidas(path, wb=None):
    """Lee las medidas disciplinarias: hoja 'Medidas Disciplinarias' o 'Base_Medidas'
    (del mismo Excel de vacaciones o de un Excel aparte)."""
    if path and os.path.exists(path): wb = openpyxl.load_workbook(path, data_only=True)
    if wb is None: return []
    hoja = next((n for n in wb.sheetnames if clean(n) in ('MEDIDAS DISCIPLINARIAS', 'BASE_MEDIDAS')), None)
    if not hoja: return []
    ws = wb[hoja]
    h = [clean(c.value) if c.value else '' for c in ws[1]]
    ig = h.index('GERENCIA') if 'GERENCIA' in h else None
    ix = {k: h.index(k) for k in ['ID_MEDIDA', 'COD TRABAJADOR', 'COLABORADOR', 'PLANILLA', 'AREA', 'TIPO_MEDIDA',
                                  'CATEGORIA', 'MOTIVO', 'FECHA_MEDIDA', 'MES', 'ANO', 'ESTADO', 'DETALLE_MOTIVO']}
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r[ix['ID_MEDIDA']]: continue
        tm = clean(r[ix['TIPO_MEDIDA']] or '')
        t = next((v for k, v in TIPOS.items() if k in tm), None)
        if not t: continue
        try: mes = int(r[ix['MES']] or 0)
        except (TypeError, ValueError): mes = 0
        f = _fecha(r[ix['FECHA_MEDIDA']], mes, r[ix['ANO']])
        det = str(r[ix['DETALLE_MOTIVO']] or '').strip()
        cod = r[ix['COD TRABAJADOR']]
        cod = str(int(cod)) if isinstance(cod, (int, float)) else str(cod or '').strip()
        try: y = int(r[ix['ANO']] or (f.year if f else 0))
        except (TypeError, ValueError): y = f.year if f else 0
        out.append(dict(id=str(r[ix['ID_MEDIDA']]), cod=cod,
            n=str(r[ix['COLABORADOR']] or '').strip(), pl=na(r[ix['PLANILLA']]),
            a=na(r[ix['AREA']]) or 'SIN AREA', t=t, c=str(r[ix['CATEGORIA']] or '').strip(),
            m=str(r[ix['MOTIVO']] or '').strip(), d='' if det in ('-', 'None') else det,
            g=clean(r[ig] or '') if ig is not None else '',
            f=f.strftime('%d/%m/%Y') if f else '', y=y, e=str(r[ix['ESTADO']] or '').strip()))
    return out

def main(src, out, medidas_path=None):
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
        g = lambda k: num(r[C[k]], k, r[C['CODIGO']])
        dl, cc = split_lider(r[C['LIDER']])
        pe = round(g('DIAS CRITICOS') + g('DIAS PNDTS')); tr = round(g('DIAS TRUNCOS'))
        people.append(dict(n=str(r[C['APELLIDOS Y NOMBRES']]).strip(), c=str(r[C['CARGO']] or '').strip(),
            a=str(r[C['AREA']] or '').strip(), t=str(r[C['TIPO DE TRABAJADOR']] or '').strip(),
            rg=(r[C['RIESGO A VENCER']] or 'NO').strip(), pr=str(r[C['PROGRAMAR DIAS PENDIENTES']] or '').strip(),
            pe=pe, tr=tr, gz=int(round(goz.get(str(r[C['CODIGO']]).strip(), 0))),
            dl=dl, cc=cc, dni=dni_of(r[C['DNI']]) if r[C['DNI']] else '', cod=str(r[C['CODIGO']]).strip()))
    # ---- Hoja "Líderes" (CODIGO, GERENTE, LIDER): solo tienen acceso quienes figuran como LIDER o GERENTE.
    hoja_l = next((n for n in wb.sheetnames if clean(n) == 'LIDERES'), None)
    modo_jerarquia = False
    gerencias_gte = {}
    mapa = {}
    sin = []
    if hoja_l:
        wsl = wb[hoja_l]
        hl = [clean(c.value) if c.value else '' for c in wsl[1]]
        if 'GERENTE' in hl and 'LIDER' in hl and 'CODIGO' in hl:
            modo_jerarquia = True
            icod, il, ig = hl.index('CODIGO'), hl.index('LIDER'), hl.index('GERENTE')
            igc = hl.index('GERENCIA') if 'GERENCIA' in hl else None
            gerencia_de = {}
            por_nombre = {clean(p['n']): p for p in people}
            def quien(nombre):
                nombre = clean(nombre)
                if not nombre or nombre == '0': return None
                if nombre in por_nombre: return nombre
                toks = nombre.split()
                m = [k for k in por_nombre if all(t in k.split() for t in toks)]
                return m[0] if len(m) == 1 else None
            jer = {}
            for r in wsl.iter_rows(min_row=2, values_only=True):
                if not r[icod]: continue
                cod = str(int(r[icod])) if isinstance(r[icod], (int, float)) else str(r[icod]).strip()
                lids = [x for x in re.split(r'\s*CC/\s*', clean(r[il] or '')) if x]
                ks = []
                for x in lids + [clean(r[ig] or '')]:
                    k = quien(x)
                    if k: ks.append(k)
                    elif x and x != '0': sin.append(x)
                jer[cod] = ks
                if igc is not None: gerencia_de[cod] = clean(r[igc] or '')
            # cada GERENTE ve TODA la gerencia a la que pertenece (columna GERENCIA de su propia fila)
            cod_de = {clean(p['n']): p['cod'] for p in people}
            for k in {clean(r[ig] or '') for r in wsl.iter_rows(min_row=2, values_only=True) if r[icod]}:
                k = quien(k)
                if not k: continue
                g = gerencia_de.get(cod_de.get(k))
                if not g: continue
                gerencias_gte[k] = g
                for cod, gg in gerencia_de.items():
                    if gg == g and cod != cod_de.get(k) and k not in jer.setdefault(cod, []):
                        jer[cod].append(k)
            for p in people:
                ks = jer.get(p['cod'], [])
                p['dl'], p['cc'] = (ks[0], ks[1:]) if ks else (None, [])
            for k in {k for ks in jer.values() for k in ks}:
                if por_nombre[k]['dni']: mapa[k] = por_nombre[k]['dni']
    fallar_si_errores()
    if not modo_jerarquia:
        sys.exit('ERROR: no encontré la hoja "Líderes" con las columnas CODIGO, GERENTE y LIDER en el Excel. '
                 'Revisa que la hoja exista en el Excel compartido y que esas columnas estén en la fila 1.')
    lideres = sorted({p['dl'] for p in people if p['dl']} | {c for p in people for c in p['cc']})
    # DNI de cada líder
    if not modo_jerarquia and 'LIDERES' in wb.sheetnames:
        ws = wb['LIDERES']
        h = [clean(c.value) if c.value else '' for c in ws[1]]
        il, idn = h.index('LIDER'), h.index('DNI')
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[il] and r[idn]: mapa[clean(r[il])] = dni_of(r[idn])
    con_hoja = modo_jerarquia or 'LIDERES' in wb.sheetnames
    for L in lideres:
        if L in mapa or con_hoja: continue  # con hoja LIDERES, solo entran los que están en ella
        toks = L.split()
        m = [p for p in people if all(t in clean(p['n']).split() for t in toks)]
        jef = [p for p in m if re.search(r'JEFE|GERENTE|GRTE|SECRETARIA|SUPERV|COORD', clean(p['c']))]
        cand = jef if len(jef) == 1 else (m if len(m) == 1 else [])
        if cand: mapa[L] = cand[0]['dni']
        else: sin.append(L)
    # equipos: cada líder ve a quienes lo tienen como líder directo o en copia (CC/)
    # y, en cascada, a los equipos de esas personas si también son líderes.
    claves_por_dni = collections.defaultdict(set)
    for L, d_ in mapa.items(): claves_por_dni[d_].add(L)
    directos = collections.defaultdict(list)
    for p in people:
        for L in [p['dl']] + p['cc']:
            if L: directos[L].append(p)
    def equipo(dni):
        vistos, res, pila = {dni}, {}, [dni]
        while pila:
            dd = pila.pop()
            for L in claves_por_dni.get(dd, ()):
                for p in directos.get(L, []):
                    if p['dni'] in vistos: continue
                    vistos.add(p['dni']); res[p['dni']] = p
                    if p['dni'] in claves_por_dni: pila.append(p['dni'])
        return list(res.values())
    medidas = leer_medidas(medidas_path, wb)
    try:
        pr = wb.properties
        mod = pr.modified - dt.timedelta(hours=5) if pr.modified else None
        print(f"Excel guardado por última vez: {mod.strftime('%d/%m/%Y %H:%M') + ' (hora de Lima)' if mod else 'sin dato'}"
              f" por {pr.lastModifiedBy or 'sin dato'}")
    except Exception: pass
    if medidas:
        ce = collections.Counter(m['e'].upper() for m in medidas)
        print(f"Medidas leídas: {len(medidas)} · " + ' · '.join(f'{k.lower()}: {v}' for k, v in sorted(ce.items())))
    if not medidas:
        sys.exit('ERROR: no encontré medidas en la hoja "Medidas Disciplinarias" del Excel. '
                 'Revisa que la hoja exista y que sus encabezados (ID_Medida, Cod Trabajador, Tipo_Medida, Fecha_Medida, Mes, Año, Estado...) estén en la fila 1.')
    cods_actuales = {p['cod'] for p in people}
    por_area = collections.Counter(p['a'] for p in people)
    plain = {}
    for dni in claves_por_dni:
        team = equipo(dni)
        if not team: continue
        cods = {p['cod'] for p in team}
        # áreas que el líder ve completas: ahí también ve medidas de personas que ya no están en planilla
        tarea = collections.Counter(p['a'] for p in team)
        completas = {a for a, n in tarea.items() if n >= por_area[a] - (1 if any(p['dni'] == dni and p['a'] == a for p in people) else 0)}
        todo = len(team) >= len(people) - 1
        # gerencias completas que ve (la suya y las de gerentes bajo su cargo): ve todas sus medidas
        gers = {g for k, g in gerencias_gte.items() if mapa.get(k) == dni or any(p['dni'] == mapa.get(k) for p in team)}
        md = [{k: m[k] for k in ('n', 'pl', 'a', 't', 'c', 'm', 'd', 'f', 'y', 'e')} for m in medidas
              if m['cod'] in cods or (m.get('g') and m['g'] in gers)
              or (m['cod'] not in cods_actuales and (m['a'] in completas or todo))]
        me = next((p for p in people if p['dni'] == dni), None)
        plain[dni] = dict(l=me['n'] if me else sorted(claves_por_dni[dni])[0].title(), lc=me['c'] if me else '',
                   e=[{k: p[k] for k in ('n', 'c', 'a', 't', 'rg', 'pr', 'pe', 'tr', 'gz', 'dl')} for p in
                      sorted(team, key=lambda p: (SEV.get(p['rg'], 3), -(p['pe'] + p['tr']), p['n']))],
                   md=sorted(md, key=lambda m: (m['f'][6:], m['f'][3:5], m['f'][:2]), reverse=True))
    if len(plain) < 5:
        sys.exit(f'ERROR: solo se generaron {len(plain)} líderes; parece que el Excel está incompleto. No se publica para no dejar sin acceso a nadie.')
    meta = dict(iter=ITER, n=len(plain), corte=corte.strftime('%d/%m/%Y') if corte else '', gy=gy or '')
    huella = hashlib.sha256(json.dumps([meta, plain], sort_keys=True, ensure_ascii=False).encode()).hexdigest()
    vfile = os.path.join(os.path.dirname(os.path.abspath(out)), 'lideres.version')
    if sin: print('AVISO: estos nombres de las columnas LIDER/GERENTE no coinciden con ningún nombre de la hoja DETALLE (no tendrán acceso):', ', '.join(sorted(set(sin))))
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
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
