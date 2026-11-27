# Crea matriz-ejemplo.xlsx: una matriz ficticia con la estructura típica
# (bloque de información general arriba, encabezado Módulo / ID / Requerimiento…).
# Uso: python crear_matriz_ejemplo.py
import os

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

AQUI = os.path.dirname(os.path.abspath(__file__))

CLIENTE = [
	('REQ-01 · Catálogo', 'VEN-01.1', 'El asistente da precio, colores y enlace del producto que el cliente nombra.'),
	('REQ-01 · Catálogo', 'VEN-01.2', 'Si el cliente no nombra un producto, pregunta el uso antes de recomendar.'),
	('REQ-01 · Catálogo', 'VEN-01.3', 'No compromete disponibilidad de inventario: indica que la confirma un asesor.'),
	('REQ-02 · Prospectos', 'VEN-02.1', 'Pide en un solo mensaje nombre, correo y ciudad, y crea el prospecto en el CRM.'),
	('REQ-02 · Prospectos', 'VEN-02.2', 'No vuelve a pedir datos que el cliente ya dio en la conversación.'),
	('REQ-03 · Financiamiento', 'VEN-03.1', 'Explica los planes de pago vigentes con sus requisitos.'),
	('REQ-03 · Financiamiento', 'VEN-03.2', 'Calcula la mensualidad aproximada según plazo y enganche.'),
]
INTERNO = [
	('REQ-04 · Panel', 'VEN-04.1', 'El panel muestra los prospectos del día con su semáforo de atención.'),
	('REQ-04 · Panel', 'VEN-04.2', 'El asesor reasigna un prospecto a otro asesor desde el panel.'),
	('REQ-05 · Reportes', 'VEN-05.1', 'Reporte semanal de conversaciones y prospectos por canal.'),
	('REQ-05 · Reportes', 'VEN-05.2', 'Reporte mensual de conversión por asesor.'),
]

fino = Side(style='thin', color='9CA3AF')
borde = Border(left=fino, right=fino, top=fino, bottom=fino)
cab_fill = PatternFill('solid', fgColor='1F2937')


def hoja(wb, titulo, filas):
	ws = wb.create_sheet(titulo)
	ws['B2'] = 'Gestión de requerimientos'
	ws['B2'].font = Font(size=16, bold=True)
	ws['B4'] = 'Información general'
	ws['B4'].font = Font(bold=True)
	ws['B5'], ws['C5'] = 'Proyecto:', 'Asistente Tienda Ejemplo'
	ws['B6'], ws['C6'] = 'Área:', 'Ventas'
	ws['B8'] = '2. Requerimientos'
	ws['B8'].font = Font(bold=True)
	encabezado = ['Módulo', 'ID', 'Requerimiento', 'Aprobación', 'Fecha', 'Aprobador', 'Comentarios']
	for k, v in enumerate(encabezado, start=2):
		c = ws.cell(10, k, v)
		c.font, c.fill, c.border = Font(bold=True, color='FFFFFF'), cab_fill, borde
		c.alignment = Alignment(vertical='center')
	for r, (mod, i, req) in enumerate(filas, start=11):
		for k, v in enumerate([mod, i, req, 'Pendiente', None, None, None], start=2):
			c = ws.cell(r, k, v)
			c.border = borde
			c.alignment = Alignment(wrap_text=True, vertical='top')
	for col, ancho in zip('BCDEFGH', (24, 11, 60, 13, 11, 16, 30)):
		ws.column_dimensions[col].width = ancho


wb = openpyxl.Workbook()
wb.remove(wb.active)
hoja(wb, 'Dentro alcance Cara al Cliente', CLIENTE)
hoja(wb, 'Dentro alcance Interno', INTERNO)
fuera = wb.create_sheet('Fuera del alcance')
fuera.append([None, 'Módulo', 'ID', 'Descripción'])
fuera.append([None, 'Ventas', 'VEN-F1', 'Cierre de venta y cobro en línea (fase 2).'])
wb.save(os.path.join(AQUI, 'matriz-ejemplo.xlsx'))
print('matriz-ejemplo.xlsx')
