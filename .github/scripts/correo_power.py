#!/usr/bin/env python3
"""Lector de correo para POWER (ING Estructural).

Entra por IMAP a los buzones configurados (claves en GitHub Secrets), busca números HES, WE, HAS y OC/ODC
en el asunto, el cuerpo y los PDF adjuntos de los correos recientes, y deja propuestas en la Bandeja de POWER
(además reconoce las facturas y boletas emitidas en el SII con los RUT configurados: PDF en la colección sii_pdf, ver leer_dte)
(documento config/bandeja en Supabase). No modifica proyectos: el usuario revisa y presiona «Aplicar cambios».

Repositorio público: los registros (logs) solo muestran conteos, nunca asuntos, remitentes ni números.

Secrets:  POWER_EMAIL, POWER_PASSWORD            (usuario de POWER: escribe con sus propios permisos)
          IMAP_ING_HOST, IMAP_ING_USER, IMAP_ING_PASS, IMAP_ING_PORT (opcional, 993)
          IMAP_VTR_HOST, IMAP_VTR_USER, IMAP_VTR_PASS, IMAP_VTR_PORT (opcional, 993)
Con puerto 110 o 995 (o IMAP_*_PROTO=pop) se lee por POP3: solo Bandeja de entrada.
Si la cuenta está como POP en Outlook: dejar activado «Dejar una copia de los mensajes en el servidor», si no el lector no los ve.
Configuración editable en POWER (Parámetros → Lectura de correo): config/correo
Estado de la última revisión (lo muestra la Bandeja): config/correo_estado
"""
import datetime as dt
import base64
import email
import email.header
import email.utils
import hashlib
import html
import imaplib
import poplib
import io
import json
import os
import re
import ssl
import sys
import urllib.request
from zoneinfo import ZoneInfo

CL = ZoneInfo('America/Santiago')
SB_URL = os.environ.get('SB_URL', '').rstrip('/')
SB_KEY = os.environ.get('SB_KEY', '')
CUENTAS = {'ing': 'jgaguilera@ingestructural.cl', 'vtr': 'jgaguilera@vtr.net'}
DEF_CFG = {
    'dias': 30,                 # días hacia atrás en cada revisión
    'cuentas': {k: {'activa': True, 'carpetas': ['INBOX']} for k in CUENTAS},
    'remitentes': [],           # dominios o direcciones; vacío = todos
    'excluir': [],              # dominios o direcciones que nunca se leen
}
MAX_POR_CARPETA = 2000          # correos por carpeta y revisión (los más recientes); los ya leídos se saltan
MAX_PDF_BYTES = 3_000_000      # PDF guardados para la vista previa
MAX_PDF = 4                     # PDF leídos por correo
MAX_VISTOS = 5000

# ------------------------------------------------------------------ Supabase (REST con la sesión del usuario)
def http(method, url, body=None, headers=None):
    h = {'apikey': SB_KEY, 'Content-Type': 'application/json'}
    h.update(headers or {})
    req = urllib.request.Request(url, method=method, headers=h, data=json.dumps(body).encode() if body is not None else None)
    with urllib.request.urlopen(req, timeout=60) as r:
        t = r.read().decode()
        return json.loads(t) if t else None

class Power:
    def __init__(self, mail, pw):
        j = http('POST', f'{SB_URL}/auth/v1/token?grant_type=password', {'email': mail, 'password': pw})
        self.tok, self.uid = j['access_token'], j['user']['id']
    def _h(self, extra=None):
        h = {'Authorization': 'Bearer ' + self.tok}; h.update(extra or {}); return h
    def get(self, col, id_=None):
        q = f'{SB_URL}/rest/v1/docs?select=id,data&col=eq.{col}' + (f'&id=eq.{id_}' if id_ else '')
        rows = http('GET', q, headers=self._h())
        return {r['id']: r['data'] for r in rows}
    def put(self, col, id_, data):
        http('POST', f'{SB_URL}/rest/v1/docs?on_conflict=owner,col,id',
             [{'owner': self.uid, 'col': col, 'id': id_, 'data': data, 'updated_at': dt.datetime.utcnow().isoformat() + 'Z'}],
             headers=self._h({'Prefer': 'resolution=merge-duplicates,return=minimal'}))

# ------------------------------------------------------------------ lectura de correos
def txt(b, cs):
    """Decodifica bytes con el juego de caracteres del correo; si es desconocido (p. ej. «cp-850»), prueba variantes y latin-1."""
    for c in (cs, (cs or '').replace('-', ''), 'utf-8'):
        if not c: continue
        try: return b.decode(c, 'replace')
        except LookupError: pass
    return b.decode('latin-1', 'replace')

def dec(s):
    if not s: return ''
    out = []
    for t, cs in email.header.decode_header(s):
        out.append(txt(t, cs) if isinstance(t, bytes) else t)
    return ''.join(out).strip()

def texto_html(h):
    h = re.sub(r'(?is)<(script|style).*?</\1>', ' ', h)
    h = re.sub(r'(?i)<br\s*/?>|</(p|div|tr|li|h\d)>', '\n', h)
    h = re.sub(r'(?i)</t[dh]>', ' \t ', h)
    return html.unescape(re.sub(r'<[^>]+>', ' ', h))

def pdf_texto(data):
    try:
        from pypdf import PdfReader
        r = PdfReader(io.BytesIO(data))
        if r.is_encrypted:   # boletas del SII: cifradas (RC4) con clave de usuario vacía y sin permiso de copia; se leen igual
            try: r.decrypt('')
            except Exception: pass
        return '\n'.join((p.extract_text() or '') for p in r.pages[:6])
    except Exception:
        return ''

# ING 2026-12-14: solo cuentan los PDF que son el documento oficial (OC, OS, HES, WE, HAS…); nunca especificaciones
# técnicas, memorias de cálculo, planos, bases o informes, aunque traigan el número de la OC
PDF_NO = re.compile(r'(?i)especificaci|\bEETT\b|\bET[-_ ]|memoria|c[aá]lculo|bases?\s+t[eé]cnic|t[eé]rminos\s+de\s+referencia|\bTDR\b|plano|informe|minuta|cotizaci|presupuesto|cubicaci|procedimiento|anexo\s+t[eé]cnico|ficha\s+t[eé]cnica|cronograma|carta\s+gantt')
PDF_SI = re.compile(r'(?i)orden\s+de\s+(compra|servicio|trabajo)|purchase\s+order|\bO\.?C\.?\b|\bODC\b|\bO\.?S\.?\b|\bpedido\b|hoja\s+de\s+(entrada|aceptaci)|\bHES\b|\bHAS\b|\bWE\b|entrada\s+de\s+mercanc|recepci[oó]n\s+de\s+servicio')

def pdf_oficial(fn, texto):
    """True si el PDF es una OC/OS/HES/WE/HAS (por su nombre o el encabezado de su primera página)."""
    cab = (texto or '')[:1500]
    if PDF_NO.search(fn) or PDF_NO.search(cab[:600]): return False
    return bool(PDF_SI.search(fn) or PDF_SI.search(cab))

def partes(msg):
    cuerpo, adj, pdfs, dtes = [], [], [], []
    for p in msg.walk():
        if p.is_multipart(): continue
        ct = p.get_content_type(); fn = dec(p.get_filename() or '')
        if fn:
            adj.append(fn)
            if (ct == 'application/pdf' or fn.lower().endswith('.pdf')) and len(pdfs) < MAX_PDF:
                data = p.get_payload(decode=True) or b''
                if len(data) < 8_000_000:
                    t = pdf_texto(data)
                    if dte_tipo(t): dtes.append((fn, t, data))   # factura o boleta del SII: se revisa aparte (leer_dte)
                    elif pdf_oficial(fn, t): pdfs.append((fn, t, data))
            continue
        if ct in ('text/plain', 'text/html'):
            raw = p.get_payload(decode=True) or b''
            t = txt(raw, p.get_content_charset())
            cuerpo.append(texto_html(t) if ct == 'text/html' else t)
    return '\n'.join(cuerpo), adj, pdfs, dtes

# ------------------------------------------------------------------ facturas y boletas emitidas en el SII (ING 2027-01-02)
# Lo que llega de Impuestos Internos son facturas (RUT de ING Estructural, emisor) y boletas de honorarios (RUT personal de ING).
# Se reconocen por el título impreso del documento y solo se toman si el RUT EMISOR es uno de los configurados en POWER
# (Bandeja → Configurar: config/correo.rutFactura / rutBoleta). Así no se confunden con facturas de proveedores, donde ING es el receptor.
# Los RUT no van en el código: el repositorio es público.
DTE_TIT = {'F': re.compile(r'(?i)FACTURA\s+(?:NO\s+AFECTA\s+O\s+)?(?:EXENTA\s+)?ELECTR[OÓ]NICA'),
           'B': re.compile(r'(?i)BOLETA\s+(?:DE\s+)?HONORARIOS[\s\S]{0,120}?ELECTR[OÓ]NICA')}   # en la boleta real «ELECTRONICA» queda en otra línea, tras el nombre del emisor
DTE_NO = re.compile(r'(?i)NOTA\s+DE\s+(?:CR[EÉ]DITO|D[EÉ]BITO)\s+ELECTR|GU[IÍ]A\s+DE\s+DESPACHO')
RUT_RE = re.compile(r'(?<![\d.])(\d{1,2}\.?\d{3}\.?\d{3})\s*-\s*([\dkK])(?![\dA-Za-z])')
REC_RE = re.compile(r'(?i)SE[ÑN]OR(?:\s*\(\s*ES\s*\)|ES)?|RECEPTOR|RAZ[OÓ]N\s+SOCIAL\s+RECEPTOR')

def rut_norm(s):
    s = re.sub(r'[^\dkK]', '', str(s or '')).upper()
    return s.lstrip('0')

def ruts_cfg(v):
    return {rut_norm(x) for x in re.split(r'[\s,;/]+', v) if rut_norm(x)} if isinstance(v, str) else {rut_norm(x) for x in (v or []) if rut_norm(x)}

GUIONES = str.maketrans({'\u2212': '-', '\u2013': '-', '\u2010': '-', '\u2011': '-'})   # la boleta del SII usa «−» (U+2212) en el RUT

def dte_tipo(t):
    """'F' (factura electrónica), 'B' (boleta de honorarios electrónica) o '' según el título del documento (primera parte del PDF)."""
    cab = (t or '')[:2000].translate(GUIONES)   # el título va arriba; más abajo una OC puede citar «factura electrónica» en sus condiciones
    if not cab or DTE_NO.search(cab): return ''
    for k, rx in DTE_TIT.items():
        if rx.search(cab): return k
    return ''

def pesos(s):
    try: return int(re.sub(r'\D', '', s))
    except ValueError: return None

def leer_dte(t, cfg):
    """Datos de una factura o boleta emitida por ING: {'dte': 'F'|'B', 'numero', 'fecha', 'rutEmisor', 'rutReceptor', 'neto'/'bruto', 'total', 'oc', 'glosa'}.
    None si no es un documento emitido con los RUT configurados (p. ej. factura de un proveedor)."""
    t = (t or '').translate(GUIONES)
    k = dte_tipo(t)
    if not k: return None
    propios = ruts_cfg(cfg.get('rutFactura' if k == 'F' else 'rutBoleta'))
    if not propios: return {'_sinRut': k}
    ruts = [(m.start(), rut_norm(m.group(1) + m.group(2))) for m in RUT_RE.finditer(t)]
    # receptor = el primer RUT escrito después de «Señor(es)» / «Receptor»
    rec = ''
    for m in REC_RE.finditer(t):
        r = next((x for p0, x in ruts if m.end() <= p0 <= m.end() + 400), '')
        if r: rec = r; break
    emis = next((x for _, x in ruts if x != rec), '')
    if emis not in propios: return None   # no lo emitió ING (o ING es el receptor: compra)
    out = {'dte': k, 'rutEmisor': emis, 'rutReceptor': rec}
    tit = DTE_TIT[k].search(t)
    # folio: «N° 123» / «Nº 123» junto al título (antes o después, según cómo se extrae el texto del PDF)
    best = None
    for m in re.finditer(r'(?i)\bN\s*[°ºo]\.?\s*:?\s*(\d{1,10})\b', t):
        d = abs(m.start() - tit.start())
        if d <= 300 and (best is None or d < best[0]): best = (d, m.group(1))
    if best: out['numero'] = str(int(best[1]))
    f = fecha_rotulada(t) or (fecha_en(t) or ('',))[0]
    if f: out['fecha'] = f
    if k == 'F':
        m = re.search(r'(?i)MONTO\s+NETO\s*:?\s*\$?\s*([\d.]{1,15})', t)
        if m: out['neto'] = pesos(m.group(1))
        tot = [m for m in re.finditer(r'(?i)(?<![A-Za-z])TOTAL\s*:?\s*\$?\s*([\d.]{1,15})', t) if not re.search(r'(?i)(SUB|NETO)\s*$', t[max(0, m.start() - 6):m.start()])]
        if tot: out['total'] = pesos(tot[-1].group(1))
    else:
        m = re.search(r'(?i)TOTAL\s+HONORARIOS\s*:?\s*\$?\s*:?\s*([\d.]{1,15})', t)
        if m: out['bruto'] = pesos(m.group(1))
        m = re.search(r'(?i)Impto\.?\s+Retenido\s*:?\s*\$?\s*:?\s*([\d.]{1,15})', t)
        if m: out['retencion'] = pesos(m.group(1))
        m = re.search(r'(?im)^\s*Total\s*:\s*\$?\s*:?\s*([\d.]{1,15})', t)
        if m: out['liquido'] = pesos(m.group(1))
        g = re.search(r'(?i)Por\s+atenci[oó]n\s+profesional\s*:?\s*(.{4,200})', t)
        if g: out['glosa'] = re.sub(r'\s+', ' ', re.sub(r'(\s+[\d.,]+)+\s*$', '', g.group(1))).strip(' .:-')
    # Referencias de la factura del SII: «Orden Compra N° …», «TipoDoc.HES N° …» (puede haber varias HES), «HAS N° …»
    m = re.search(r'(?i)Orden\s+(?:de\s+)?(?:Compra|Servicios?)\s*N\s*[°ºo]?\.?\s*:?\s*(\d{6,12})', t) \
        or re.search(r'(?i)(?<!\d)(\d{8,12})\s*-\s*(?:WE|HES|HAS)\b', t)   # boleta: «<N° OC>-WE <N° WE>» en la línea de la glosa
    if m: out['oc'] = m.group(1)
    else:
        oc = extraer(t).get('oc')
        if oc: out['oc'] = oc[0]
    for k in ('hes', 'has', 'we'):
        L = list(dict.fromkeys(re.findall(r'(?i)\b' + k + r'\b\s*(?:N\s*[°ºo]?\.?)?\s*:?\s*(\d{6,12})', t)))
        if L: out[k] = L
    if out['dte'] == 'F' and not out.get('glosa'):   # líneas de detalle entre «Codigo / Descripcion …» y «Referencias» / «MONTO NETO»
        L, dentro = [], False
        for ln in t.split('\n'):
            if re.search(r'(?i)descripci[oó]n', ln) and re.search(r'(?i)cantidad|precio|valor|c[oó]digo', ln): dentro = True; continue
            if dentro and re.search(r'(?i)^\s*(referencias|forma\s+de\s+pago|monto\s+neto|total|timbre)', ln): break
            if dentro:
                x = re.sub(r'(\s+[\d.,]+)+\s*$', '', ln).strip(' -\t')
                if re.search(r'(?i)%|\badic\.|^\s*valor\s*$|^[\d\s.,]+$', x): continue   # resto del encabezado de la tabla o solo números
                if len(x) >= 3: L.append(re.sub(r'\s+', ' ', x))
        if L: out['glosa'] = ' · '.join(L[:3])[:200]
    if not out.get('glosa'):
        d = descripciones([t])
        if d: out['glosa'] = d[0]
    return out

# ------------------------------------------------------------------ extracción de números
SEP = r'[\s:#.\-–/]*(?i:N[°ºo.]?|NRO\.?|N[ÚU]MERO|NUM\.?)?[\s:#.\-–]*'
NUM = r'(\d{6,12})'
PATRONES = {
    'hes': [r'\bHES\b' + SEP + NUM, r'(?i:hoja\s+de\s+entrada(?:\s+de\s+servicios?)?)' + SEP + NUM],
    'we':  [r'\bWE\b' + SEP + NUM],
    'has': [r'\bHAS\b' + SEP + NUM],
    'oc':  [r'\b(?:OC|ODC|O\.C\.|OS|PO)\b' + SEP + NUM, r'(?i:orden\s+de\s+(?:compra|servicios?))' + SEP + NUM, r'(?i:purchase\s+order)' + SEP + NUM],
}
FECHA = re.compile(r'(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})')
MESES = {m: i + 1 for i, m in enumerate('enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split())}
FECHA_TXT = re.compile(r'(?i)(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|sept?iembre|octubre|noviembre|diciembre)\s+(?:de\s+|del\s+)?(\d{4})')
FECHA_ISO = re.compile(r'(\d{4})-(\d{2})-(\d{2})')

def iso(d, m, y):
    """dd, mm, aaaa → 'aaaa-mm-dd' si es una fecha válida entre 2015 y el año próximo; si no, ''."""
    try:
        f = dt.date(int(y), int(m), int(d))
        return f.isoformat() if 2015 <= f.year <= dt.date.today().year + 1 else ''
    except Exception: return ''

def fecha_en(t):
    """Primera fecha del texto (dd/mm/aaaa, dd.mm.aaaa, aaaa-mm-dd o «24 de diciembre de 2026»), con su posición."""
    best = None
    for rx, f in ((FECHA, lambda m: iso(m.group(1), m.group(2), m.group(3))), (FECHA_ISO, lambda m: iso(m.group(3), m.group(2), m.group(1))),
                  (FECHA_TXT, lambda m: iso(m.group(1), MESES.get(m.group(2).lower().replace('setiembre', 'septiembre'), 0), m.group(3)))):
        for m in rx.finditer(t or ''):
            v = f(m)
            if v:
                if not best or m.start() < best[1]: best = (v, m.start())
                break
    return best

F_ROT = r'(?i)fecha(?:\s+(?:de\s+)?(?:emisi[oó]n|documento|creaci[oó]n|pedido|orden|contabilizaci[oó]n|aceptaci[oó]n|HES|HAS|WE|OC))?\.?\s*:?'

def fecha_rotulada(t):
    """Fecha que sigue a la palabra «Fecha …» (la del documento)."""
    for m in re.finditer(F_ROT, t or ''):
        f = fecha_en(t[m.end():m.end() + 60])
        if f and f[1] < 40: return f[0]
    return ''

def es_has(t):
    """HAS de CMPC: campo «Fech.HAS :» o título «HOJA ACEPTACION DE SERVICIOS» (en mayúsculas, no la mención en una OC)."""
    return bool(re.search(r'(?i)Fech\.?\s*HAS\s*:', t or '') or re.search(r'HOJA\s+(?:DE\s+)?ACEPTACI[OÓ]N\s+DE\s+SERVICIO', t or ''))

def leer_doc(t):
    """Números y FECHAS de un PDF oficial según su formato (mismo criterio que bjLeerNums de POWER, index.html).
    HES SAP (Arauco/Camanchaca), HAS CMPC y orden de compra/servicio. Devuelve p. ej. {'hes': …, 'hesFecha': 'aaaa-mm-dd', 'oc': …, 'ocFecha': …}."""
    out, t = {}, t or ''
    if re.search(r'(?i)hoja\s+de\s+entrada\s+de\s+servicio', t):
        h = re.search(r'(?i)N[uú]mero\s*/\s*Fecha(?:\s*/\s*Pago\s+Final)?\D{0,120}?(\d{8,12})\s*/\s*(\d{1,2})[./-](\d{1,2})[./-](\d{4})', t)
        if h: out['hes'] = h.group(1); out['hesFecha'] = iso(h.group(2), h.group(3), h.group(4))
        o = re.search(r'(?i)Posici[oó]n\s+(?:de\s+)?pedido\s*/\s*Fecha\D{0,120}?(\d{8,12})\s*/\s*(\d{1,5})\s*/\s*(\d{1,2})[./-](\d{1,2})[./-](\d{4})', t)
        if o: out['oc'] = o.group(1); out['ocFecha'] = iso(o.group(3), o.group(4), o.group(5))
        c = re.search(r'(?i)Fecha\s+Contabilizaci[oó]n\s*:?\s*(\d{1,2})[./-](\d{1,2})[./-](\d{4})', t)
        if c: out['weFecha'] = iso(c.group(1), c.group(2), c.group(3))
        out['_tipo'] = 'hes'
    # ING 2026-12-29: es HAS solo con el campo «Fech.HAS» o el título en mayúsculas; la OC de CMPC («Orden Compra de Servicios»)
    # menciona la «Hoja de Aceptación de Servicios» en sus condiciones generales y antes se leía como HAS
    elif es_has(t):
        h = re.search(r'(?i)N[uú]mero\s*:\s*(\d{8,12})', t)
        if h: out['has'] = h.group(1)
        f = re.search(r'(?i)Fech\.?\s*HAS\s*:\s*(\d{1,2})[./-](\d{1,2})[./-](\d{4})', t)
        if f: out['hasFecha'] = iso(f.group(1), f.group(2), f.group(3))
        o = re.search(r'(?i)Orden\s+de\s+servicio\s*:\s*(\d{8,12})', t)
        if o: out['oc'] = o.group(1)
        fp = re.search(r'(?i)Fecha\s+Pedido\s*:\s*(\d{1,2})[./-](\d{1,2})[./-](\d{4})', t)
        if fp: out['ocFecha'] = iso(fp.group(1), fp.group(2), fp.group(3))
        out['_tipo'] = 'has'
    elif re.search(r'(?i)entrada\s+de\s+mercanc|documento\s+de\s+material', t[:800]):
        out['_tipo'] = 'we'
    elif re.search(r'(?i)orden\s+(?:de\s+)?(?:compra|servicios?|trabajo)|purchase\s+order|pedido\s+de\s+compra', t[:1500]):
        out['_tipo'] = 'oc'
        if re.search(r'(?i)Orden\s+Compra\s+de\s+Servicios', t):   # OC CMPC: «Número: 49XXXXXXXX · Fecha: 21/DIC/2026»
            o = re.search(r'(?i)N[uú]mero\s*:\s*(\d{8,12})', t)
            if o: out['oc'] = o.group(1)
            MES = {'ENE': 1, 'FEB': 2, 'MAR': 3, 'ABR': 4, 'MAY': 5, 'JUN': 6, 'JUL': 7, 'AGO': 8, 'SEP': 9, 'SET': 9, 'OCT': 10, 'NOV': 11, 'DIC': 12}
            f = re.search(r'(?i)Fecha\s*:\s*(\d{1,2})\s*[/.-]\s*([A-Za-z]{3})[A-Za-z]*\s*[/.-]\s*(\d{4})', t)
            if f and f.group(2).upper() in MES: out['ocFecha'] = iso(f.group(1), MES[f.group(2).upper()], f.group(3))
        u = re.search(r'(?i)(?:total|valor\s+neto|neto)[^\n]{0,40}?\bUF\b\s*:?\s*(\d{1,3}(?:\.\d{3})*,\d{1,4}|\d+,\d{1,4}|\d+(?:\.\d{1,4})?)(?![\d,])', t)
        if u:
            try:
                v = float(u.group(1).replace('.', '').replace(',', '.')) if ',' in u.group(1) else float(u.group(1))
                if 0 < v < 100000: out['ocUF'] = round(v, 2)
            except ValueError: pass
    f = fecha_rotulada(t)   # fecha general del documento
    if f and out.get('_tipo') and not out.get(out['_tipo'] + 'Fecha'): out[out['_tipo'] + 'Fecha'] = f
    return out

def extraer(texto):
    """Primer número encontrado por tipo, con el trozo de texto donde aparece.
    HES/WE/HAS/OC se buscan en mayúsculas (evita «we», «has» del inglés)."""
    out = {}
    for k, pats in PATRONES.items():
        for pat in pats:
            m = re.search(pat, texto)
            if m:
                a, b = max(0, m.start() - 70), min(len(texto), m.end() + 70)
                ctx = re.sub(r'\s+', ' ', texto[a:b]).strip()
                # lo escrito antes del número en la misma línea (p. ej. «EGB: Estructura protección salida RECCO WE: 500…»)
                ini = texto.rfind('\n', 0, m.start()) + 1
                antes = re.sub(r'\s+', ' ', texto[ini:m.start()]).strip(' :-–_.|')
                out[k] = (m.group(1), ('…' if a else '') + ctx + ('…' if b < len(texto) else ''), antes if len(antes) >= 8 else '')
                break
    return out

DESC = re.compile(r'(?im)^[ \t]*(?:descripci[oó]n(?:\s+del?\s+(?:servicio|trabajo|proyecto))?|texto\s+breve|glosa|servicio|proyecto|obra|referencia|ref\.?|asunto\s+del\s+servicio)[ \t]*[:.\-][ \t]*(.{6,160})$')

# HES SAP de Arauco (ING 2026-12-16): N° de posición de la OC y monto neto en UF de esa posición
POS_RE = re.compile(r'(?i)Posici[oó]n\s+(?:de\s+)?pedido\s*/\s*Fecha\D{0,120}?(\d{8,12})\s*/\s*(\d{1,5})\s*/')
MONTO_RE = re.compile(r'(?i)Total\s+Valor\s+Neto\s*:?\s*(\d{1,3}(?:\.\d{3})*(?:,\d{1,4})?|\d+(?:,\d{1,4})?)(?![\d.,])([^\n]*)')

HAS_POS_RE = re.compile(r'(?i)Orden\s+de\s+servicio\s*:\s*\d{8,12}\s*/\s*(\d{1,5})')
HAS_UF_RE = re.compile(r'(?i)Valor\s+Neto\s+Total\s+UF\s*:?\s*(\d{1,3}(?:\.\d{3})*(?:,\d{1,4})?)')

def hes_posicion(texto):
    """(N° de posición, monto neto UF) de una «Hoja de entrada de servicios» SAP o de una HAS de CMPC; None si no se encuentra."""
    if es_has(texto):
        # HAS CMPC (ING 2026-12-29): «Orden de servicio : 49XXXXXXXX/2» y «Valor Neto Total UF 12,3450»
        m = HAS_POS_RE.search(texto); u = HAS_UF_RE.search(texto)
        uf = round(float(u.group(1).replace('.', '').replace(',', '.')) + 1e-9, 2) if u else None   # 12,3450 → 12,35 (igual que POWER)
        return (m.group(1) if m else None), (uf if uf and uf > 0 else None)
    if not re.search(r'(?i)hoja\s+de\s+entrada\s+de\s+servicio', texto or ''): return None, None
    m = POS_RE.search(texto); pos = m.group(2) if m else None
    uf = None
    if re.search(r'(?i)valor\s+neto\s+UF|precio\s+unitario\s+UF', texto):
        for m in MONTO_RE.finditer(texto):
            if re.search(r'(?i)CLP|\$', m.group(2)): continue
            v = float(m.group(1).replace('.', '').replace(',', '.'))
            if v > 0: uf = round(v, 2); break
    if uf is None and re.search(r'(?i)valor\s+total\s+sin\s+IVA\s+UF', texto):
        # HES SAP Camanchaca: «10 3000056 1 UN ASESORIAS AMBIENTALES 61,50000 61,50000 61,50000» → último número de cada línea
        L = texto.split('\n'); i = next(k for k, x in enumerate(L) if re.search(r'(?i)valor\s+total\s+sin\s+IVA\s+UF', x)); tot = 0.0
        for x in L[i + 1:]:
            m = re.match(r'^\s*\d{1,3}\s+\d+\s.*\s(\d+,\d{1,5})\s*$', x)
            if m: tot += float(m.group(1).replace(',', '.'))
            elif tot: break
        if tot > 0: uf = round(tot, 2)
    return pos, uf

def descripciones(textos):
    """Líneas tipo «Descripción: …», «Servicio: …», «Proyecto: …» del PDF o del correo: ayudan a reconocer el proyecto."""
    out = []
    for t in textos:
        for m in DESC.finditer(t or ''):
            d = re.sub(r'\s+', ' ', m.group(1)).strip(' .:-')
            if len(d) >= 6 and d not in out: out.append(d)
            if len(out) >= 4: return out
    return out

def codigos_proyecto(texto, codigos):
    up = texto.upper()
    return [c for c in codigos if c and len(c) >= 6 and c.upper() in up]

def coincide(direccion, lista):
    d = (direccion or '').lower()
    return any(x and (d == x.lower() or d.endswith('@' + x.lower().lstrip('@')) or d.endswith('.' + x.lower().lstrip('@'))) for x in lista)

# ------------------------------------------------------------------ revisión de una cuenta
def carpetas_de(M):
    out = []
    typ, data = M.list()
    for raw in data or []:
        s = raw.decode(errors='replace') if isinstance(raw, bytes) else str(raw)
        if '\\Noselect' in s: continue
        m = re.search(r'"([^"]*)"\s*$|(\S+)\s*$', s)
        if m: out.append((m.group(1) or m.group(2)))
    return out

def pasa_cabecera(hdr, cfg, d0=None):
    """Filtro rápido con solo la cabecera (sin bajar el correo ni sus PDF, ING 2026-12-28): fecha, publicidad y remitentes.
    Mismas reglas que procesar(); si dice False el correo no interesa."""
    try: msg = email.message_from_bytes(hdr)
    except Exception: return True
    if d0:
        try:
            if email.utils.parsedate_to_datetime(msg.get('Date')) < d0: return False
        except Exception: pass
    if cfg.get('sinPublicidad', True) and (msg.get('List-Unsubscribe') or str(msg.get('Precedence') or '').lower() in ('bulk', 'list', 'junk')): return False
    _, de_dir = email.utils.parseaddr(dec(msg.get('From')))
    if not de_dir: return True
    if coincide(de_dir, cfg.get('excluir') or []): return False
    if cfg.get('remitentes') and not coincide(de_dir, cfg['remitentes'] + remitentes_sii(cfg)): return False
    return True

def remitentes_sii(cfg):
    """Remitentes de las facturas y boletas del SII: se leen aunque no estén en «Solo de estos remitentes» (config/correo.remitentesSII)."""
    r = cfg.get('remitentesSII')
    return list(r) if isinstance(r, list) and r else ['sii.cl']

def procesar(raw, carpeta, vid, cfg, proyectos, ahora, est, items, d0=None):
    msg = email.message_from_bytes(raw)
    if d0:   # POP no filtra por fecha: se descartan aquí los correos más antiguos que el período
        try:
            if email.utils.parsedate_to_datetime(msg.get('Date')) < d0: return
        except Exception: pass
    est['revisados'] += 1
    # publicidad y boletines: los correos masivos traen List-Unsubscribe o Precedence bulk/list
    if cfg.get('sinPublicidad', True) and (msg.get('List-Unsubscribe') or str(msg.get('Precedence') or '').lower() in ('bulk', 'list', 'junk')):
        est['publicidad'] = est.get('publicidad', 0) + 1; return
    de_nom, de_dir = email.utils.parseaddr(dec(msg.get('From')))
    if coincide(de_dir, cfg.get('excluir') or []): return
    if cfg.get('remitentes') and not coincide(de_dir, cfg['remitentes'] + remitentes_sii(cfg)): return
    asunto = dec(msg.get('Subject'))
    cuerpo, adj, pdfs, dtes = partes(msg)
    # el asunto y los PDF mandan; en el cuerpo se ignora el texto citado de correos anteriores
    cuerpo_nuevo = re.split(r'(?im)^(?:-{2,}\s*(?:original|mensaje)|de:\s.*\n\s*enviado|from:\s.*\n\s*sent|el .{5,80} escribió:)', cuerpo)[0]
    try: rec = email.utils.parsedate_to_datetime(msg.get('Date')).astimezone(CL).strftime('%Y-%m-%d')   # fecha del correo, hora de Chile
    except Exception: rec = ahora.astimezone(CL).strftime('%Y-%m-%d')
    mid = (msg.get('Message-ID') or vid).strip()
    # facturas y boletas emitidas por ING: una tarjeta por documento (id fijo por tipo y N°: el mismo documento en dos buzones es una sola)
    for fn, t, data in dtes:
        d = leer_dte(t, cfg)
        if not d:   # no la emitió ING: si es una OC/HES que solo menciona «factura electrónica», se lee como siempre
            if pdf_oficial(fn, t): pdfs.append((fn, t, data))
            continue
        if d.get('_sinRut'): est['dteSinRut'] = est.get('dteSinRut', 0) + 1; continue
        if not d.get('numero'): est['dteSinNumero'] = est.get('dteSinNumero', 0) + 1; continue
        pid = d['dte'] + '-' + d['numero']
        di = {'id': 'dte-' + pid, 'tipo': 'dte', 'origen': 'correo', 'cuenta': est['cuenta'], 'carpeta': carpeta, 'recibido': rec,
              'de': (de_nom + ' <' + de_dir + '>') if de_nom else de_dir, 'asunto': asunto, **d}
        cd = codigos_proyecto('\n'.join([asunto, t]), proyectos)
        if cd: di['codigo'] = cd[0]
        di['pdfs'] = []; di['_pdfdata'] = []
        if len(data) <= MAX_PDF_BYTES:
            di['pdfs'].append({'id': pid, 'col': 'sii_pdf', 'nombre': fn, 'kb': round(len(data) / 1024)})
            di['_pdfdata'].append((pid, {'b64': base64.b64encode(data).decode(), 'nombre': fn, 'kb': round(len(data) / 1024), 'origen': 'correo',
                                         'correo': {'id': 'm' + hashlib.sha1(mid.encode()).hexdigest()[:14], 'recibido': rec, 'cuenta': est['cuenta']},
                                         'guardado': ahora.isoformat(), **{k: v for k, v in d.items() if not k.startswith('_')}}, 'sii_pdf'))
        items.append(di); est['documentos'] = est.get('documentos', 0) + 1
    nums, fuentes, lineas = {}, {}, []
    origenes = [('el asunto', asunto)] + [(f'el PDF adjunto «{n}»', t) for n, t, _ in pdfs] + [('el texto del correo', cuerpo_nuevo), ('el nombre de un adjunto', ' · '.join(n for n, _, _ in pdfs))]
    for donde, t in origenes:
        for k, (v, ctx, antes) in extraer(t).items():
            if k not in nums: nums[k] = v; fuentes[k] = {'donde': donde, 'texto': ctx}
            if antes and donde not in ('el asunto', 'el nombre de un adjunto') and antes not in lineas: lineas.append(antes)
    pdf = '\n'.join(t for _, t, _ in pdfs)
    if not any(k in nums for k in ('hes', 'we', 'has', 'oc')): return
    if dtes and not pdfs: return   # el N° de OC citado en una factura no es una OC nueva
    cods = codigos_proyecto('\n'.join([asunto, cuerpo_nuevo, pdf]), proyectos)
    it = {'id': 'm' + hashlib.sha1(mid.encode()).hexdigest()[:14], 'tipo': 'actualizar', 'origen': 'correo',
          'cuenta': est['cuenta'], 'carpeta': carpeta, 'recibido': rec,
          'de': (de_nom + ' <' + de_dir + '>') if de_nom else de_dir, 'asunto': asunto,
          'resumen': re.sub(r'\s+', ' ', cuerpo_nuevo).strip()[:400], 'adjuntos': adj[:10]}
    it.update(nums); it['fuentes'] = fuentes
    desc = descripciones([t for _, t, _ in pdfs] + [cuerpo_nuevo])
    desc += [l for l in lineas if l not in desc][:3]   # línea que acompaña al número en el PDF o el correo
    if desc: it['descripcion'] = desc
    # FECHAS (ING 2026-12-28): cada OC, HES, WE y HAS con la fecha impresa en su documento; si no se encuentra,
    # la del correo, marcada en 'fechaCorreo' para revisarla en POWER
    docs = [leer_doc(t) for _, t, _ in pdfs]
    for d in docs:
        for k in ('oc', 'hes', 'we', 'has'):
            if d.get(k) and not it.get(k): it[k] = d[k]   # p. ej. HES SAP que no dice «HES» junto al número
            propio = d.get(k) == it.get(k) if d.get(k) else (d.get('_tipo') == k or (k == 'we' and d.get('_tipo') == 'hes'))
            if it.get(k) and d.get(k + 'Fecha') and propio and k + 'Fecha' not in it: it[k + 'Fecha'] = d[k + 'Fecha']
        if d.get('ocUF') and 'ocUF' not in it: it['ocUF'] = d['ocUF']
    sin = []
    for k in ('oc', 'hes', 'we', 'has'):
        if not it.get(k) or it.get(k + 'Fecha'): continue
        # fecha escrita junto al número (hasta 160 caracteres después) en el texto donde apareció
        for donde, t in origenes:
            i = (t or '').find(it[k])
            if i < 0 or donde == 'el nombre de un adjunto': continue
            f = fecha_en(t[i:i + len(it[k]) + 160])
            if f: it[k + 'Fecha'] = f[0]; break
        if not it.get(k + 'Fecha') and not (k == 'oc' and (it.get('hes') or it.get('we') or it.get('has'))):
            it[k + 'Fecha'] = rec; sin.append(k)   # la OC citada en una HES/WE no necesita fecha: la trae su propia OC
    if sin: it['fechaCorreo'] = sin
    if cods: it['codigo'] = cods[0]
    for _, t, _ in pdfs:   # posición de la OC y su monto (HES SAP o HAS CMPC)
        pos, uf = hes_posicion(t)
        if pos and 'pos' not in it: it['pos'] = pos
        if uf and 'posUF' not in it: it['posUF'] = uf
    # PDF adjuntos para la vista previa en POWER (colección correo_pdf, se carga solo al abrirla)
    it['pdfs'] = []; it['_pdfdata'] = []
    for n, (fn, _, data) in enumerate(pdfs):
        if len(data) <= MAX_PDF_BYTES:
            pid = f"{it['id']}-{n}"; it['pdfs'].append({'id': pid, 'nombre': fn, 'kb': round(len(data) / 1024)})
            it['_pdfdata'].append((pid, {'nombre': fn, 'b64': base64.b64encode(data).decode()}))
    items.append(it); est['nuevos'] += 1


def revisar_pop(clave, host, port, user, pw, cfg, vistos, proyectos, ahora, est):
    """POP3 (p. ej. mail.vtr.net:110): solo Bandeja de entrada. Requiere «Dejar una copia de los mensajes en el servidor» en Outlook."""
    items = []
    try:
        P = poplib.POP3_SSL(host, port, context=ssl.create_default_context(), timeout=60) if port == 995 else poplib.POP3(host, port, timeout=60)
        if port != 995:
            try: P.stls(context=ssl.create_default_context())
            except Exception: pass   # el servidor no ofrece cifrado
        P.user(user); P.pass_(pw)
    except Exception as e:
        est['error'] = 'No se pudo entrar al buzón (POP): ' + type(e).__name__; return items
    try:
        est['carpetas'] = ['INBOX']
        d0 = ahora - dt.timedelta(days=int(cfg.get('dias') or 30))
        lst = [l.decode(errors='replace').split() for l in P.uidl()[1]]
        for num, uid in reversed(lst[-MAX_POR_CARPETA:]):
            vid = f'{clave}:INBOX:{uid}'
            if vid in vistos: continue
            vistos[vid] = ahora.strftime('%Y-%m-%d')
            try:   # TOP n 0 = solo la cabecera: los correos que no interesan no se bajan completos
                if not pasa_cabecera(b'\r\n'.join(P.top(int(num), 0)[1]), cfg, d0): est['revisados'] += 1; continue
            except poplib.error_proto: pass
            raw = b'\r\n'.join(P.retr(int(num))[1])   # RETR no borra: el borrado solo ocurre con DELE
            try: procesar(raw, 'INBOX', vid, cfg, proyectos, ahora, est, items, d0)
            except Exception as e: est['omitidos'] = est.get('omitidos', 0) + 1; print('correo omitido:', type(e).__name__)
    finally:
        try: P.quit()
        except Exception: pass
    return items

def revisar(clave, cfg, vistos, proyectos, ahora):
    host = os.environ.get(f'IMAP_{clave.upper()}_HOST'); user = os.environ.get(f'IMAP_{clave.upper()}_USER'); pw = os.environ.get(f'IMAP_{clave.upper()}_PASS')
    est = {'cuenta': user or CUENTAS[clave], 'revisados': 0, 'nuevos': 0, 'carpetas': [], 'error': ''}
    if not (host and user and pw):
        est['error'] = 'Faltan las claves de esta cuenta en GitHub (Secrets).'; return [], est
    port = int(os.environ.get(f'IMAP_{clave.upper()}_PORT') or 993)
    if port in (110, 995) or (os.environ.get(f'IMAP_{clave.upper()}_PROTO') or '').lower() == 'pop':
        return revisar_pop(clave, host, port, user, pw, cfg, vistos, proyectos, ahora, est), est
    items = []
    try:
        M = imaplib.IMAP4_SSL(host, port, ssl_context=ssl.create_default_context(), timeout=60) if port == 993 else imaplib.IMAP4(host, port, timeout=60)
        if port != 993:
            try: M.starttls(ssl_context=ssl.create_default_context())
            except Exception: pass
        M.login(user, pw)
    except Exception as e:
        est['error'] = 'No se pudo entrar al buzón: ' + type(e).__name__ + (' (usuario o clave)' if 'auth' in str(e).lower() or 'login' in str(e).lower() else '')
        return [], est
    try:
        est['carpetas'] = carpetas_de(M)
        d0 = ahora - dt.timedelta(days=int(cfg.get('dias') or 30))
        desde = f"{d0.day:02d}-{'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()[d0.month - 1]}-{d0.year}"   # formato IMAP, sin depender del idioma
        cc = (cfg.get('cuentas') or {}).get(clave) or {}
        for carpeta in (cc.get('carpetas') or ['INBOX']):
            nom = '"' + carpeta.replace('"', '\\"') + '"'
            typ, _ = M.select(nom, readonly=True)          # solo lectura: no marca los correos como leídos
            if typ != 'OK': est['error'] = (est['error'] + ' ' if est['error'] else '') + f'Carpeta no encontrada: {carpeta}.'; continue
            typ, data = M.uid('SEARCH', None, 'SINCE', desde)
            uids = (data[0] or b'').split()[-MAX_POR_CARPETA:]
            nuevos_u = [u for u in uids if f'{clave}:{carpeta}:{u.decode()}' not in vistos]
            utiles = set(nuevos_u)
            for i in range(0, len(nuevos_u), 200):   # cabeceras en lotes: solo se bajan completos los correos de los remitentes de interés
                lote = nuevos_u[i:i + 200]
                try:
                    typ, hd = M.uid('FETCH', b','.join(lote), '(BODY.PEEK[HEADER.FIELDS (FROM DATE LIST-UNSUBSCRIBE PRECEDENCE)])')
                    for x in hd or []:
                        if not isinstance(x, tuple): continue
                        m = re.search(rb'UID (\d+)', x[0])
                        if m and not pasa_cabecera(x[1], cfg):
                            utiles.discard(m.group(1)); vistos[f'{clave}:{carpeta}:{m.group(1).decode()}'] = ahora.strftime('%Y-%m-%d'); est['revisados'] += 1
                except Exception: pass   # si el servidor no responde la consulta por lotes, se revisa como antes
            for u in reversed(uids):
                vid = f'{clave}:{carpeta}:{u.decode()}'
                if vid in vistos or u not in utiles: continue
                typ, md = M.uid('FETCH', u, '(BODY.PEEK[])')
                raw = next((x[1] for x in md if isinstance(x, tuple)), None)
                vistos[vid] = ahora.strftime('%Y-%m-%d')
                if not raw: continue
                try: procesar(raw, carpeta, vid, cfg, proyectos, ahora, est, items)
                except Exception as e: est['omitidos'] = est.get('omitidos', 0) + 1; print('correo omitido:', type(e).__name__)
    finally:
        try: M.logout()
        except Exception: pass
    return items, est

def main():
    ahora = dt.datetime.now(dt.timezone.utc)
    if not (os.environ.get('POWER_EMAIL') and os.environ.get('POWER_PASSWORD')):
        sys.exit('Faltan los secretos POWER_EMAIL y POWER_PASSWORD (Settings → Secrets and variables → Actions).')
    try: pw = Power(os.environ['POWER_EMAIL'], os.environ['POWER_PASSWORD'])
    except Exception as e: sys.exit('No se pudo entrar a POWER con POWER_EMAIL / POWER_PASSWORD: ' + type(e).__name__)
    conf = pw.get('config')
    cfg = {**DEF_CFG, **(conf.get('correo') or {})}
    estado_prev = conf.get('correo_estado') or {}
    # corre cada 5 min, pero solo revisa si toca la revisión de cada hora o si en POWER se pidió revisar ahora
    if os.environ.get('GITHUB_EVENT_NAME', 'schedule') == 'schedule':
        def _t(x):
            try: return dt.datetime.fromisoformat(x)
            except Exception: return None
        previa = _t(estado_prev.get('inicio') or estado_prev.get('ultima') or '')
        pedido = (cfg.get('_reiniciar') != estado_prev.get('reinicio')) or (cfg.get('_pedido') and cfg.get('_pedido') != estado_prev.get('pedido'))
        if not pedido and previa and (ahora - previa) < dt.timedelta(minutes=55):
            print('sin pedido de revisión: nada que hacer'); return
    # aviso «revisando…» en POWER mientras corre (se borra al terminar; si la revisión se corta, POWER lo ignora pasados 30 min)
    try: pw.put('config', 'correo_estado', {**estado_prev, 'enCurso': ahora.isoformat()})
    except Exception: pass
    vistos = dict(estado_prev.get('vistos') or {})
    if cfg.get('_reiniciar') != estado_prev.get('reinicio'): vistos = {}   # «Volver a revisar todo» desde POWER
    proyectos = [p.get('codigo') for p in pw.get('proyectos').values() if isinstance(p, dict)]
    nuevos, estados = [], {}
    for clave in CUENTAS:
        if not ((cfg.get('cuentas') or {}).get(clave) or {}).get('activa', True): estados[clave] = {'cuenta': CUENTAS[clave], 'inactiva': True}; continue
        its, est = revisar(clave, cfg, vistos, proyectos, ahora)
        nuevos += its; estados[clave] = est
        print(f'[{clave}] revisados={est["revisados"]} con_numeros={est["nuevos"]} facturas_boletas={est.get("documentos", 0)} error={"sí" if est["error"] else "no"}')
    agregados = actualizadas = 0
    if nuevos:
        band = conf.get('bandeja') or {}
        items = list(band.get('items') or [])
        ids = {x.get('id') for x in items}
        for it in nuevos:
            datos = it.pop('_pdfdata', [])
            for pid, d, *col in datos:
                try: pw.put(col[0] if col else 'correo_pdf', pid, d)
                except Exception as e: print('PDF no guardado:', type(e).__name__); it['pdfs'] = [x for x in it['pdfs'] if x['id'] != pid]
            if not it['pdfs']: it.pop('pdfs')
            if it['id'] not in ids: items.append(it); ids.add(it['id']); agregados += 1
            else:   # tarjeta creada antes de guardar el origen de cada número: se completa
                for x in items:
                    if x.get('id') == it['id'] and x.get('origen') == 'correo' and it.get('descripcion') and x.get('descripcion') != it['descripcion']: x['descripcion'] = it['descripcion']; actualizadas += 1
                    if x.get('id') == it['id'] and x.get('origen') == 'correo' and it.get('pdfs') and not x.get('pdfs'): x['pdfs'] = it['pdfs']; actualizadas += 1
                    if x.get('id') == it['id'] and x.get('origen') == 'correo':   # tarjetas leídas antes de tomar las fechas (ING 2026-12-28)
                        for k in ('oc', 'hes', 'we', 'has', 'ocFecha', 'hesFecha', 'weFecha', 'hasFecha', 'ocUF', 'pos', 'posUF'):
                            if it.get(k) and not x.get(k): x[k] = it[k]; actualizadas += 1
                        fc = [k for k in (it.get('fechaCorreo') or []) if x.get(k + 'Fecha') == it.get(k + 'Fecha')]
                        if fc and not x.get('fechaCorreo'): x['fechaCorreo'] = fc
                    if x.get('id') == it['id'] and x.get('origen') == 'correo' and not x.get('fuentes') and it.get('fuentes'):   # las tarjetas de factura/boleta (tipo 'dte') no tienen «fuentes»
                        x['fuentes'] = it['fuentes']; actualizadas += 1
                        if it.get('descripcion'): x['descripcion'] = it['descripcion']
        if agregados or actualizadas: pw.put('config', 'bandeja', {**band, 'items': items, 'actualizado': ahora.isoformat()})
    if len(vistos) > MAX_VISTOS:
        vistos = dict(sorted(vistos.items(), key=lambda kv: kv[1])[-MAX_VISTOS:])
    pw.put('config', 'correo_estado', {'ultima': dt.datetime.now(dt.timezone.utc).isoformat(), 'inicio': ahora.isoformat(), 'agregados': agregados, 'cuentas': estados,
                                        'vistos': vistos, 'reinicio': cfg.get('_reiniciar'), 'pedido': cfg.get('_pedido')})
    print(f'agregados a la bandeja: {agregados}')
    if all(e.get('error') for e in estados.values() if not e.get('inactiva')) and estados: sys.exit(1)

if __name__ == '__main__':
    main()
