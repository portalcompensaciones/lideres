"""Descarga el Excel de vacaciones desde un vínculo de SharePoint
"Cualquier persona con el vínculo puede ver".
El vínculo se guarda en GitHub como secreto SP_LINK (nunca en el código).
Uso: python scripts/descargar_sharepoint.py salida.xlsx"""
import os, sys, requests
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode

link = os.environ.get('SP_LINK', '').strip()
if not link:
    sys.exit('Falta configurar el secreto SP_LINK en GitHub (Settings → Secrets and variables → Actions)')
p = urlsplit(link)
q = [(k, v) for k, v in parse_qsl(p.query) if k.lower() != 'download'] + [('download', '1')]
url = urlunsplit((p.scheme, p.netloc, p.path, urlencode(q), ''))
r = requests.get(url, timeout=120, allow_redirects=True, headers={'User-Agent': 'Mozilla/5.0'})
data = r.content
if r.status_code != 200 or not data.startswith(b'PK'):
    # No es un .xlsx: el vínculo venció, se eliminó, pide iniciar sesión o no es de "Cualquier persona"
    sys.exit(f'No se pudo descargar el Excel (código {r.status_code}). Revisa que el vínculo de SharePoint '
             'siga activo, no haya vencido y sea de tipo "Cualquier persona con el vínculo".')
open(sys.argv[1], 'wb').write(data)
print(f'Excel descargado ({len(data):,} bytes)')
