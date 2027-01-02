#!/usr/bin/env python3
"""Verificación de solo lectura de los RUT emisores configurados en POWER (config/correo.rutFactura / rutBoleta).
Repositorio público: el registro NO muestra los RUT, solo si están guardados y si su formato y dígito verificador son válidos."""
import os, re, sys
sys.path.insert(0, os.path.dirname(__file__))
import correo_power as cp

def dv_ok(r):
    r = re.sub(r'[^\dkK]', '', r or '').upper()
    if len(r) < 2 or not r[:-1].isdigit(): return None
    cuerpo, dv = r[:-1], r[-1]
    s, m = 0, 2
    for d in reversed(cuerpo): s += int(d) * m; m = 2 if m == 7 else m + 1
    esp = 11 - s % 11; esp = '0' if esp == 11 else 'K' if esp == 10 else str(esp)
    return dv == esp, int(cuerpo)

pw = cp.Power(os.environ['POWER_EMAIL'], os.environ['POWER_PASSWORD'])
cfg = (pw.get('config').get('correo') or {})
for k, nom in (('rutFactura', 'facturas (empresa)'), ('rutBoleta', 'boletas (personal)')):
    v = cfg.get(k)
    vals = [x for x in re.split(r'[\s,;/]+', v) if x] if isinstance(v, str) else list(v or [])
    if not vals: print(f'{nom}: NO GUARDADO'); continue
    for i, x in enumerate(vals, 1):
        r = dv_ok(x)
        if r is None: print(f'{nom} #{i}: formato inválido'); continue
        ok, n = r
        rango = 'rango de empresa (50 millones o más)' if n >= 50_000_000 else 'rango de persona natural (menos de 50 millones)'
        print(f'{nom} #{i}: guardado · dígito verificador {"correcto" if ok else "INCORRECTO"} · {rango}')
print('remitentesSII:', 'configurado' if cfg.get('remitentesSII') else 'por defecto (sii.cl)')
print('iguales:', 'SÍ (revisar)' if cfg.get('rutFactura') and cp.ruts_cfg(cfg.get('rutFactura')) == cp.ruts_cfg(cfg.get('rutBoleta')) else 'no')
