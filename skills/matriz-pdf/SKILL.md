---
name: matriz-pdf
description: Genera la guía de prueba en PDF de una matriz de requerimientos (.xlsx) — una tarjeta por requerimiento con estado de hoy, pasos para probarlo, qué debe pasar, dónde se valida y casillas Cumple / No cumple — más la matriz de respuesta con dos columnas nuevas. Use when the user asks for a "guía de prueba", "PDF de la matriz", "matriz de requerimientos", "respuesta a la matriz", sesión de validación/UAT con el cliente, or shares a requirements matrix .xlsx to turn into a test guide.
---

# Guía de prueba de una matriz (PDF)

Convierte una matriz de requerimientos `.xlsx` en tres entregables:

1. **PDF** `Guia de prueba - Matriz <Proyecto> <Área> - <fecha>.pdf`: lo que se manda al cliente.
2. **HTML** con el mismo contenido, para corregir rápido.
3. **XLSX de respuesta**: la matriz original con las columnas «Estado <emisor>» y «Cómo se prueba / qué falta».

Script: `scripts/guia.py` (Python 3 + `openpyxl`; el PDF se imprime con Chrome/Edge/Chromium headless).

## Flujo

Copia esta lista y ve marcando:

```
- [ ] 1. Datos generales
- [ ] 2. Leer la matriz
- [ ] 3. Esqueleto de la spec
- [ ] 4. Clasificar y redactar cada requerimiento
- [ ] 5. Generar y corregir hasta que cuadre
- [ ] 6. Revisar el PDF y entregar
```

**1. Datos generales.** Pide lo que falte: matriz `.xlsx`, proyecto, área, emisor (quien responde la matriz), fecha de la guía, URL del panel (si hay) y aprobadores (nombre y rol). No inventes nombres.

**2. Leer la matriz.**
```bash
python scripts/guia.py leer MATRIZ.xlsx --hojas dentro --prefijo VEN-
```
Detecta la fila de encabezado con «ID» y «Requerimiento…». `--hojas` filtra por el inicio del nombre de la hoja (por ejemplo, para dejar fuera «Fuera del alcance»). `--prefijo` filtra los IDs.

**3. Esqueleto.**
```bash
python scripts/guia.py esqueleto MATRIZ.xlsx -o spec.json --hojas dentro --prefijo VEN-
```
Crea `spec.json` con todos los IDs en una sección «Por clasificar». Las claves `_modulo` y `_req` son solo de referencia: el generador las ignora.

**4. Clasificar y redactar.** Para cada ID:
- **Estado real**, a partir de lo que el usuario diga, del código o de pruebas hechas. Si no lo sabes, pregunta: nunca marques «Funciona» sin evidencia.
- Agrupa en **secciones** por canal o por quién prueba (WhatsApp como cliente, panel, correo…), en el orden en que conviene probar.
- Los que no llevan tarjeta van a las tablas del final: `entrega` (L), `segunda` (E), `insumo` (B) y `validados` (C).
- Redacta siguiendo [REDACCION.md](REDACCION.md). Todos los campos y estados están en [REFERENCE.md](REFERENCE.md).

**5. Generar.**
```bash
python scripts/guia.py generar spec.json
```
Si falta o sobra algún ID respecto a la matriz, el script se detiene y lista cuáles: corrige y vuelve a correr. `--sin-pdf` sirve para iterar más rápido sobre el HTML.

**6. Revisar y entregar.** Lee el PDF y revisa que no haya tarjetas vacías, que los pasos se puedan copiar y que los conteos del encabezado tengan sentido. Entrega el PDF y el XLSX de respuesta. Si no hay navegador (por ejemplo, en un sandbox), entrega el HTML: se abre en Chrome y se imprime con Ctrl+P → Guardar como PDF, tamaño Carta y sin encabezados.

## Ejemplo mínimo de tarjeta

```json
"VEN-02.1": {
	"estado": "F",
	"quien": "Luis",
	"pasos": [{"escribir": "/reset"}, {"escribir": "Quiero comprar la Urbana 300"}],
	"espera": "Pide nombre, correo y ciudad en un solo mensaje y crea el prospecto.",
	"valida": "<a href=\"{{panel}}/prospectos\">Ventas → Prospectos</a>: aparece «Luis Prueba»."
}
```

El ejemplo completo está en `ejemplo/spec-ejemplo.json`, en la raíz del repo.

## Versiones

Cada entrega lleva su fecha en `fecha_iso`, que va en el nombre del archivo. Para una versión nueva, copia la spec anterior, actualiza estados y fecha, y vuelve a generar. Las versiones anteriores no se sobrescriben.
