"""Descarga el Excel de vacaciones desde un vínculo de SharePoint
"Cualquier persona con el vínculo puede ver" (secreto SP_LINK en GitHub).
Uso: python scripts/descargar_sharepoint.py salida.xlsx"""
import os, re, sys, requests
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode, quote

link = os.environ.get('SP_LINK', '').strip().strip('"').strip("'")
if not link:
    sys.exit('Falta configurar el secreto SP_LINK en GitHub (Settings → Secrets and variables → Actions)')
p = urlsplit(link)
if not p.scheme.startswith('http'):
    sys.exit('El secreto SP_LINK no es un enlace (debe empezar con https://). Vuelve a copiarlo desde SharePoint.')

def con_download(u):
    s = urlsplit(u)
    q = [(k, v) for k, v in parse_qsl(s.query) if k.lower() != 'download'] + [('download', '1')]
    return urlunsplit((s.scheme, s.netloc, s.path, urlencode(q), ''))

intentos = [con_download(link)]
# Vínculo de uso compartido típico: https://empresa.sharepoint.com/:x:/s/Sitio/TOKEN?e=abc
m = re.match(r'^/:[a-z]:/[a-z]/([^/]+)/([^/?]+)', p.path)
if m:
    intentos.append(f'{p.scheme}://{p.netloc}/sites/{m.group(1)}/_layouts/15/download.aspx?share={m.group(2)}')
m = re.match(r'^/:[a-z]:/[a-z]/(personal/[^/]+)/([^/?]+)', p.path)  # OneDrive
if m:
    intentos.append(f'{p.scheme}://{p.netloc}/{m.group(1)}/_layouts/15/download.aspx?share={m.group(2)}')

s = requests.Session()
s.headers['User-Agent'] = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
pidio_login = False
for u in intentos:
    try:
        r = s.get(u, timeout=120, allow_redirects=True)
    except requests.RequestException as e:
        print('Intento fallido:', type(e).__name__); continue
    if r.status_code == 200 and r.content.startswith(b'PK'):
        open(sys.argv[1], 'wb').write(r.content)
        print(f'Excel descargado ({len(r.content):,} bytes)'); sys.exit(0)
    host = urlsplit(r.url).netloc
    if 'login.microsoftonline.com' in host or 'login.live.com' in host or '/_forms/' in r.url or 'AccessDenied' in r.url:
        pidio_login = True
    print(f'Intento sin éxito: código {r.status_code}, respuesta {r.headers.get("Content-Type","?").split(";")[0]}, destino {host}')

if 'Doc.aspx' in link or 'sourcedoc=' in link or '/Forms/AllItems' in link:
    sys.exit('El SP_LINK parece copiado de la barra de direcciones del navegador. Ese enlace pide iniciar sesión. '
             'En SharePoint usa Compartir → "Cualquier persona con el vínculo" → Copiar vínculo, y reemplaza el secreto.')
if pidio_login:
    sys.exit('SharePoint pidió iniciar sesión: el vínculo NO es de tipo "Cualquier persona con el vínculo" '
             '(probablemente es "Personas de la organización" o "Personas específicas"), o la empresa bloquea ese tipo de vínculo.')
sys.exit('No se pudo descargar el Excel. Revisa que el vínculo de SharePoint siga activo, no haya vencido, '
         'no tenga contraseña y sea de tipo "Cualquier persona con el vínculo".')
