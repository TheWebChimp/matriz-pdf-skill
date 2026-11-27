#!/usr/bin/env python3
# Guía de prueba de una matriz de requerimientos: HTML + PDF + matriz de respuesta.
#
#   python guia.py leer MATRIZ.xlsx [--prefijo VEN-] [--hojas dentro]
#   python guia.py esqueleto MATRIZ.xlsx -o spec.json [--prefijo VEN-] [--hojas dentro]
#   python guia.py generar spec.json [--sin-pdf] [--sin-respuesta]
#
# Requiere openpyxl. El PDF se imprime con Chrome, Edge o Chromium en modo headless.
import argparse
import html
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
from copy import copy

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

AQUI = os.path.dirname(os.path.abspath(__file__))
CSS_BASE = os.path.join(AQUI, '..', 'assets', 'estilo.css')

ESTADO = {
	'C': 'Ya validado',
	'F': 'Funciona',
	'P': 'Parcial',
	'N': 'No funciona',
	'B': 'Bloqueado por insumo',
	'L': 'Listo antes de la sesión',
	'X': 'No aplica en esta etapa',
	'E': 'Segunda entrega',
}

ID_GENERICO = re.compile(r'^[A-Za-z]+[A-Za-z0-9]*-\d')


# --- Matriz -----------------------------------------------------------------

def _cabecera(ws):
	"""Fila de encabezado: la que tiene «ID» y una celda que empieza con «Requerimiento»."""
	for r in range(1, min(ws.max_row, 60) + 1):
		vals = [str(c.value).strip() if c.value is not None else '' for c in ws[r]]
		if 'ID' in vals and any(v.startswith('Requerimiento') for v in vals):
			col = {v: i for i, v in enumerate(vals) if v}
			req = next(i for i, v in enumerate(vals) if v.startswith('Requerimiento'))
			mod = next((i for i, v in enumerate(vals) if v.startswith('Módulo') or v.startswith('Modulo')), None)
			if mod is None and col['ID'] > 0:
				mod = col['ID'] - 1
			return r, mod, col['ID'], req
	return None


def _hojas(wb, filtro):
	for ws in wb.worksheets:
		if filtro and not ws.title.lower().startswith(filtro.lower()):
			continue
		cab = _cabecera(ws)
		if cab:
			yield ws, cab


def _es_id(valor, prefijo):
	if not valor:
		return False
	v = str(valor).strip()
	return v.startswith(prefijo) if prefijo else bool(ID_GENERICO.match(v))


def leer_matriz(ruta, prefijo=None, hojas=None):
	wb = openpyxl.load_workbook(ruta)
	out = {}
	for ws, (fila, mod, idc, req) in _hojas(wb, hojas):
		for r in ws.iter_rows(min_row=fila + 1, values_only=True):
			if idc < len(r) and _es_id(r[idc], prefijo):
				out[str(r[idc]).strip()] = {
					'modulo': (r[mod] if mod is not None and mod < len(r) else '') or '',
					'req': (r[req] if req < len(r) else '') or '',
					'hoja': ws.title,
				}
	if not out:
		sys.exit(f'No encontré requerimientos en {ruta} (prefijo={prefijo!r}, hojas={hojas!r}). '
			'La hoja necesita una fila de encabezado con «ID» y «Requerimiento…».')
	return out


def orden_id(i):
	cola = i.split('-', 1)[1] if '-' in i else i
	return [(0, int(p)) if p.isdigit() else (1, p) for p in re.findall(r'\d+|[A-Za-z]+', cola)]


# --- Texto ------------------------------------------------------------------

def _rico(s, cfg):
	"""HTML permitido. `texto` = mensaje para copiar tal cual; {{panel}} = URL del panel."""
	if not s:
		return ''
	s = str(s).replace('{{panel}}', cfg.get('panel', ''))
	return re.sub(r'`([^`]+)`', lambda m: f'<span class="msg">{html.escape(m.group(1))}</span>', s)


def _paso(p, cfg):
	if isinstance(p, str):
		return _rico(p, cfg)
	if 'escribir' in p:
		return f'{p.get("verbo", "Escriba")}: <span class="msg">{html.escape(p["escribir"])}</span>'
	if 'abrir' in p:
		url = p['abrir'] if p['abrir'].startswith('http') else cfg.get('panel', '') + p['abrir']
		return f'Abra <a href="{html.escape(url)}">{html.escape(p.get("texto", url))}</a>{_rico(p.get("extra", ""), cfg)}.'
	raise ValueError(f'Paso no reconocido: {p!r}')


# --- HTML -------------------------------------------------------------------

def marca(cfg):
	casillas = cfg.get('casillas', ['Cumple', 'No cumple', 'Pendiente', 'Bloqueado por insumo'])
	return '<div class="marca">' + ''.join(f'<span>☐ {html.escape(c)}</span>' for c in casillas) + '<span class="linea">Notas:</span></div>'


def tarjeta(i, spec, m, cfg):
	e = spec['estado']
	partes = [f'<div class="fila {e}">',
		f'<div class="cab"><span class="id">{html.escape(i)}</span><span class="badge {e}">{cfg["estados"][e]}</span><span class="mod">{html.escape(str(m["modulo"]))}</span>'
		+ (f'<span class="quien">{html.escape(spec["quien"])}</span>' if spec.get('quien') else '') + '</div>',
		f'<p class="req">{html.escape(str(m["req"]))}</p>']
	if spec.get('datos'):
		partes.append(f'<p class="datos">{_rico(spec["datos"], cfg)}</p>')
	if spec.get('pasos') or spec.get('lead'):
		lead = f'<p class="lead">{_rico(spec["lead"], cfg)}</p>' if spec.get('lead') else ''
		pasos = ''.join(f'<li>{_paso(p, cfg)}</li>' for p in spec.get('pasos', []))
		partes.append('<p class="sub">Cómo probar</p>' + lead + (f'<ol>{pasos}</ol>' if pasos else ''))
	if spec.get('espera'):
		partes.append(f'<p class="sub">Qué debe pasar</p><p class="espera">{_rico(spec["espera"], cfg)}</p>')
	if spec.get('valida'):
		partes.append(f'<p class="valida"><b>Dónde se valida:</b> {_rico(spec["valida"], cfg)}</p>')
	if spec.get('hoy'):
		etiqueta = 'Antes de la sesión:' if e == 'L' else 'Hoy:'
		partes.append(f'<p class="hoy"><b>{etiqueta}</b> {_rico(spec["hoy"], cfg)}</p>')
	if spec.get('nota'):
		partes.append(f'<p class="nota">{_rico(spec["nota"], cfg)}</p>')
	partes.append(marca(cfg))
	partes.append('</div>')
	return '\n'.join(partes)


def seccion(titulo, intro, bloque, m, cfg):
	ids = sorted(bloque, key=orden_id)
	cuerpo = '\n'.join(tarjeta(i, bloque[i], m[i], cfg) for i in ids)
	return f'<h2>{html.escape(titulo)} <small>({len(ids)})</small></h2>\n<p class="bloque-intro">{_rico(intro, cfg)}</p>\n{cuerpo}'


def _tabla(n, titulo, intro, columnas, filas, nowrap=(0,)):
	cab = ''.join(f'<th>{c}</th>' for c in columnas)
	td = lambda k, v: f'<td class="nowrap">{v}</td>' if k in nowrap else f'<td>{v}</td>'
	cuerpo = ''.join('<tr>' + ''.join(td(k, v) for k, v in enumerate(f)) + '</tr>' for f in filas)
	return (f'<h2>{n}. {titulo} <small>({len(filas)})</small></h2>'
		f'<p class="bloque-intro">{intro}</p>'
		f'<table class="pend"><thead><tr>{cab}</tr></thead><tbody>{cuerpo}</tbody></table>')


def _req(m, i):
	return f'<b>{html.escape(i)}</b>', html.escape(str(m[i]['req']))


TEXTOS = {
	'entrega': ('Listos antes de la sesión', 'Los estamos terminando. Antes de la sesión les enviamos esta guía actualizada con los pasos para probarlos.'),
	'segunda': ('Segunda entrega', 'Se entregan {cuando}, sobre los datos que se generen en las pruebas.'),
	'insumo': ('Esperan un dato o una decisión', 'No es desarrollo pendiente: cada uno espera un archivo, un dato o una decisión. En cuanto llegue, se resuelve en horas o pocos días. En la matriz se marcan como <b>Bloqueado por insumo</b>.'),
	'validados': ('Ya validados', 'Ya se marcaron como <b>Cumple</b> en la matriz. No hace falta repetirlos.'),
}


def firmas(aprobadores):
	filas = ''.join(f'<tr><td>{html.escape(n)}</td><td>{html.escape(r)}</td><td></td><td></td></tr>' for n, r in aprobadores)
	return '<h2>Aprobaciones</h2><table class="tel firmas"><tr><th>Nombre</th><th>Rol</th><th>Firma</th><th>Fecha</th></tr>' + filas + '</table>'


def intro_default(cfg):
	items = [
		'<b>Qué es:</b> cada requerimiento de la matriz con los pasos exactos para probarlo, lo que debe pasar y casillas para marcar el resultado, igual que en la matriz.',
		'<b>Estado de hoy:</b> cada requerimiento dice si ya <b>funciona</b>, si funciona en <b>parte</b> (y qué le falta), si espera un <b>dato o decisión</b> o si queda <b>listo antes de la sesión</b>.',
		'Los textos en <span class="msg">verde</span> se escriben tal cual.',
	]
	if cfg.get('panel'):
		items.append(f'<b>Panel:</b> <a href="{html.escape(cfg["panel"])}">{html.escape(cfg["panel"])}</a>, con su usuario. Si una pantalla no le aparece, pídanos el acceso.')
	return items


def _todas(cfg):
	"""ID → spec, con los bloques de tabla convertidos a su estado."""
	t = {}
	for s in cfg['secciones']:
		for i, spec in s['requerimientos'].items():
			if i in t:
				sys.exit(f'{i} aparece en más de una sección.')
			if spec.get('estado') not in cfg['estados']:
				sys.exit(f'{i}: estado {spec.get("estado")!r} no válido (usa {", ".join(cfg["estados"])}).')
			t[i] = spec
	for i in cfg.get('validados', []):
		t[i] = {'estado': 'C'}
	for i, txt in cfg.get('entrega', {}).items():
		t[i] = {'estado': 'L', 'hoy': txt}
	for i, txt in cfg.get('segunda', {}).items():
		t[i] = {'estado': 'E', 'hoy': txt}
	for i, (txt, quien) in cfg.get('insumo', {}).items():
		t[i] = {'estado': 'B', 'hoy': txt, 'depende': quien}
	return t


def documento(cfg, m, t):
	estados = cfg['estados']
	cuenta = {k: sum(1 for s in t.values() if s['estado'] == k) for k in estados}
	resumen = ' · '.join(f'<span class="badge {k}">{estados[k]}</span> {cuenta[k]}' for k in estados if cuenta[k])
	cuerpo = [seccion(f'{k + 1}. {s["titulo"]}', s.get('intro', ''), s['requerimientos'], m, cfg) for k, s in enumerate(cfg['secciones'])]
	n = len(cfg['secciones'])
	for clave in ('entrega', 'segunda', 'insumo', 'validados'):
		datos = cfg.get(clave)
		if not datos:
			continue
		n += 1
		titulo, intro = TEXTOS[clave]
		titulo = cfg.get(f'{clave}_titulo', titulo)
		intro = cfg.get(f'{clave}_intro', intro).replace('{cuando}', cfg.get('segunda_cuando', 'en la segunda entrega'))
		ids = sorted(datos, key=orden_id)
		nowrap = (0, 3) if clave == 'insumo' else (0,)
		if clave == 'validados':
			filas = [_req(m, i) for i in ids]
			cols = ['ID', 'Requerimiento']
		elif clave == 'insumo':
			filas = [(*_req(m, i), _rico(datos[i][0], cfg), html.escape(datos[i][1])) for i in ids]
			cols = ['ID', 'Requerimiento', 'Qué necesitamos', 'Quién']
		else:
			filas = [(*_req(m, i), _rico(datos[i], cfg)) for i in ids]
			cols = ['ID', 'Requerimiento', 'Qué se entrega']
		cuerpo.append(_tabla(n, titulo, intro, cols, filas, nowrap))

	css = open(CSS_BASE, encoding='utf-8').read()
	if cfg.get('papel'):
		css += f'\n@page {{ size: {cfg["papel"]}; }}\n'
	css += cfg.get('css_extra', '')
	intro = cfg.get('intro') or intro_default(cfg)
	intro = ''.join(f'<li>{_rico(x, cfg)}</li>' for x in intro + cfg.get('intro_extra', []))
	sub = ' · '.join(x for x in (cfg.get('proyecto'), cfg.get('emisor'), cfg['fecha'], f'{len(t)} requerimientos') if x)
	return (f'<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>{html.escape(cfg["titulo"])}</title>\n<style>{css}</style></head><body>'
		f'<h1>{html.escape(cfg["titulo"])}</h1>'
		f'<p class="subt">{html.escape(sub)}</p>'
		f'<p class="resumen">Estado de hoy: {resumen}</p>'
		f'<h3>Cómo usar esta guía</h3><ul class="intro">{intro}</ul>'
		+ _rico(cfg.get('intro_html', ''), cfg) + '\n'.join(cuerpo)
		+ (firmas(cfg['aprobadores']) if cfg.get('aprobadores') else '') + '</body></html>')


# --- PDF --------------------------------------------------------------------

def navegador():
	if os.environ.get('CHROME_PATH'):
		return os.environ['CHROME_PATH']
	sistema = platform.system()
	if sistema == 'Windows':
		bases = [os.environ.get(v, '') for v in ('PROGRAMFILES', 'PROGRAMFILES(X86)', 'LOCALAPPDATA')]
		rutas = [os.path.join(b, r) for b in bases if b for r in (
			r'Google\Chrome\Application\chrome.exe', r'Microsoft\Edge\Application\msedge.exe', r'Chromium\Application\chrome.exe')]
	elif sistema == 'Darwin':
		rutas = ['/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
			'/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
			'/Applications/Chromium.app/Contents/MacOS/Chromium']
	else:
		rutas = [shutil.which(n) for n in ('google-chrome', 'google-chrome-stable', 'chromium', 'chromium-browser', 'microsoft-edge')]
	return next((r for r in rutas if r and os.path.exists(r)), None)


def a_pdf(doc, destino):
	exe = navegador()
	if not exe:
		print('AVISO: no encontré Chrome, Edge ni Chromium; solo quedó el HTML. Define CHROME_PATH para imprimir el PDF.', file=sys.stderr)
		return None
	with tempfile.TemporaryDirectory() as tmp:
		archivo = os.path.join(tmp, 'guia.html')
		open(archivo, 'w', encoding='utf-8').write(doc)
		args = [exe, '--headless=new', '--disable-gpu', '--no-first-run', '--no-pdf-header-footer',
			f'--user-data-dir={os.path.join(tmp, "perfil")}', f'--print-to-pdf={os.path.abspath(destino)}',
			'file:///' + archivo.replace('\\', '/').lstrip('/')]
		if platform.system() == 'Linux' and hasattr(os, 'geteuid') and os.geteuid() == 0:
			args.insert(1, '--no-sandbox')
		subprocess.run(args, check=True, capture_output=True, timeout=180)
	return destino


# --- Matriz con respuesta ---------------------------------------------------

def _limpio(s):
	return html.unescape(re.sub(r'<[^>]+>', '', str(s or ''))).replace('`', '')


def _texto_respuesta(i, spec, donde):
	e = spec['estado']
	if e == 'C':
		return 'Validado.'
	if e == 'X':
		return ('No aplica en esta etapa. ' + _limpio(spec.get('hoy', ''))).strip()
	if e == 'L':
		return 'Se entrega antes de la sesión: ' + _limpio(spec['hoy'])
	if e == 'E':
		return 'Segunda entrega: ' + _limpio(spec['hoy'])
	if e == 'B' and spec.get('depende'):
		return f'Necesitamos: {_limpio(spec["hoy"])} Quién: {spec["depende"]}.'
	t = f'Se prueba en: {donde.get(i, "ver guía")} (ver guía). '
	if spec.get('hoy'):
		t += 'Hoy: ' + _limpio(spec['hoy'])
	return t.strip()


def matriz_respuesta(cfg, t, destino):
	donde = {}
	for s in cfg['secciones']:
		for i, spec in s['requerimientos'].items():
			donde[i] = s['titulo'] + (f' — {spec["quien"]}' if spec.get('quien') else '')
	fecha_corta = cfg.get('fecha_corta') or '/'.join(reversed(cfg['fecha_iso'].split('-')[1:]))
	quien = cfg.get('emisor') or 'proveedor'
	wb = openpyxl.load_workbook(cfg['matriz'])
	for ws, (fila, _, idc, _) in _hojas(wb, cfg.get('hojas')):
		ultima = max((c.column for row in ws.iter_rows(min_row=fila) for c in row if c.value is not None), default=1)
		c1, c2 = ultima + 1, ultima + 2
		modelo = ws.cell(fila, idc + 1)
		for col, titulo, ancho in ((c1, f'Estado {quien} ({fecha_corta})', 22), (c2, f'Cómo se prueba / qué falta ({fecha_corta})', 80)):
			c = ws.cell(fila, col)
			c.value = titulo
			c.font, c.fill, c.border, c.alignment = copy(modelo.font), copy(modelo.fill), copy(modelo.border), copy(modelo.alignment)
			ws.column_dimensions[get_column_letter(col)].width = ancho
		for r in range(fila + 1, ws.max_row + 1):
			base = ws.cell(r, idc + 1)
			i = str(base.value).strip() if base.value else ''
			if i not in t:
				continue
			spec = t[i]
			for col, valor in ((c1, cfg['estados'][spec['estado']]), (c2, _texto_respuesta(i, spec, donde))):
				c = ws.cell(r, col)
				c.value = valor
				c.font, c.border = copy(base.font), copy(base.border)
				c.alignment = Alignment(wrap_text=True, vertical='top')
	wb.save(destino)
	return destino


# --- Comandos ---------------------------------------------------------------

def cargar_spec(ruta):
	cfg = json.load(open(ruta, encoding='utf-8'))
	base = os.path.dirname(os.path.abspath(ruta))
	for k in ('matriz', 'salida'):
		if cfg.get(k) and not os.path.isabs(cfg[k]):
			cfg[k] = os.path.join(base, cfg[k])
	for k in ('proyecto', 'area', 'fecha', 'fecha_iso', 'matriz', 'secciones'):
		if not cfg.get(k):
			sys.exit(f'Falta «{k}» en {ruta}.')
	cfg['estados'] = {**ESTADO, **cfg.get('estados', {})}
	cfg.setdefault('titulo', f'Guía de prueba · Matriz {cfg["proyecto"]} {cfg["area"]}')
	cfg.setdefault('salida', base)
	return cfg


def cmd_generar(a):
	cfg = cargar_spec(a.spec)
	m = leer_matriz(cfg['matriz'], cfg.get('prefijo'), cfg.get('hojas'))
	t = _todas(cfg)
	faltan = sorted(set(m) - set(t), key=orden_id)
	sobran = sorted(set(t) - set(m), key=orden_id)
	if faltan or sobran:
		sys.exit(f'La spec no cuadra con la matriz.\n  Faltan en la spec: {", ".join(faltan) or "—"}\n  No existen en la matriz: {", ".join(sobran) or "—"}')
	doc = documento(cfg, m, t)
	os.makedirs(cfg['salida'], exist_ok=True)
	nombre = f'{cfg["proyecto"]} {cfg["area"]}'
	slug = re.sub(r'[^a-z0-9]+', '-', nombre.lower()).strip('-')
	dest_html = os.path.join(cfg['salida'], f'guia-prueba-matriz-{slug}-{cfg["fecha_iso"]}.html')
	open(dest_html, 'w', encoding='utf-8', newline='\n').write(doc)
	print('HTML ', dest_html)
	if not a.sin_pdf:
		pdf = a_pdf(doc, os.path.join(cfg['salida'], f'Guia de prueba - Matriz {nombre} - {cfg["fecha_iso"]}.pdf'))
		if pdf:
			print('PDF  ', pdf)
	if not a.sin_respuesta:
		quien = cfg.get('emisor') or 'proveedor'
		xlsx = matriz_respuesta(cfg, t, os.path.join(cfg['salida'], f'Matriz de Gestión de Requerimientos - {nombre} - respuesta {quien} {cfg["fecha_iso"]}.xlsx'))
		print('XLSX ', xlsx)
	cuenta = {cfg['estados'][k]: sum(1 for s in t.values() if s['estado'] == k) for k in cfg['estados']}
	print(len(t), 'requerimientos ·', ' · '.join(f'{k} {v}' for k, v in cuenta.items() if v))


def cmd_leer(a):
	for i, r in sorted(leer_matriz(a.matriz, a.prefijo, a.hojas).items(), key=lambda x: orden_id(x[0])):
		print(f'{i}\t{r["modulo"]}\t{r["req"]}'.replace('\n', ' '))


def cmd_esqueleto(a):
	m = leer_matriz(a.matriz, a.prefijo, a.hojas)
	if os.path.exists(a.o) and not a.forzar:
		sys.exit(f'{a.o} ya existe; usa --forzar para sobrescribirlo.')
	try:
		ruta_matriz = os.path.relpath(os.path.abspath(a.matriz), os.path.dirname(os.path.abspath(a.o)))
	except ValueError:  # otra unidad en Windows
		ruta_matriz = os.path.abspath(a.matriz)
	reqs = {i: {'_modulo': str(r['modulo']), '_req': str(r['req']), 'estado': 'P', 'quien': '', 'pasos': [], 'espera': '', 'valida': '', 'hoy': '', 'nota': ''}
		for i, r in sorted(m.items(), key=lambda x: orden_id(x[0]))}
	spec = {
		'proyecto': '', 'area': '', 'emisor': '', 'fecha': '', 'fecha_iso': '',
		'matriz': ruta_matriz.replace('\\', '/'),
		'prefijo': a.prefijo or '', 'hojas': a.hojas or '', 'panel': '', 'salida': 'salida',
		'secciones': [{'titulo': 'Por clasificar', 'intro': '', 'requerimientos': reqs}],
		'entrega': {}, 'insumo': {}, 'validados': [], 'aprobadores': [],
	}
	json.dump(spec, open(a.o, 'w', encoding='utf-8', newline='\n'), ensure_ascii=False, indent='\t')
	print(f'{a.o}: {len(reqs)} requerimientos para clasificar.')


def main():
	for flujo in (sys.stdout, sys.stderr):
		if hasattr(flujo, 'reconfigure'):
			flujo.reconfigure(encoding='utf-8')
	p = argparse.ArgumentParser(description='Guía de prueba de una matriz de requerimientos.')
	sub = p.add_subparsers(dest='cmd', required=True)
	for nombre in ('leer', 'esqueleto'):
		s = sub.add_parser(nombre)
		s.add_argument('matriz')
		s.add_argument('--prefijo', help='Solo IDs que empiezan así (ej. VEN-).')
		s.add_argument('--hojas', help='Solo hojas cuyo nombre empieza así (ej. dentro).')
		if nombre == 'esqueleto':
			s.add_argument('-o', default='spec.json')
			s.add_argument('--forzar', action='store_true')
	g = sub.add_parser('generar')
	g.add_argument('spec')
	g.add_argument('--sin-pdf', action='store_true')
	g.add_argument('--sin-respuesta', action='store_true')
	a = p.parse_args()
	{'leer': cmd_leer, 'esqueleto': cmd_esqueleto, 'generar': cmd_generar}[a.cmd](a)


if __name__ == '__main__':
	main()
