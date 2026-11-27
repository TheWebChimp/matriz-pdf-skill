# matriz-pdf · skill de Claude

Convierte una **matriz de requerimientos** (`.xlsx`) en una **guía de prueba en PDF** lista para mandar al cliente. La guía lleva una tarjeta por requerimiento con:

- estado de hoy (Funciona, Parcial, Bloqueado por insumo, Listo antes de la sesión…),
- pasos exactos para probarlo, con los textos para copiar tal cual,
- qué debe pasar y dónde se valida,
- casillas **Cumple / No cumple / Pendiente / Bloqueado por insumo** y espacio para notas.

Al final van las tablas de lo que llega antes de la sesión, lo que queda para una segunda entrega, lo que espera un insumo y lo ya validado, más la tabla de aprobaciones. También genera la **matriz de respuesta**: el mismo `.xlsx` con dos columnas nuevas, «Estado» y «Cómo se prueba / qué falta».

Vista previa: [`ejemplo/salida/`](ejemplo/salida/).

## Instalación

### Claude Code (plugin)

```
/plugin marketplace add TheWebChimp/matriz-pdf-skill
/plugin install matriz-pdf@matriz-pdf-skill
```

O copia la carpeta `skills/matriz-pdf` a `~/.claude/skills/matriz-pdf`.

### Claude.ai / Claude Desktop

1. Descarga `matriz-pdf.zip` de la [última versión](https://github.com/TheWebChimp/matriz-pdf-skill/releases/latest).
2. Ve a **Settings → Capabilities → Skills → Upload skill** y sube el zip.

En el sandbox de claude.ai a veces no hay navegador para imprimir el PDF. En ese caso el skill entrega el HTML, que se abre en Chrome y se imprime con Ctrl+P → Guardar como PDF (tamaño Carta, sin encabezados).

## Uso

Pídeselo a Claude con la matriz adjunta:

> Hazme la guía de prueba en PDF de esta matriz de Ventas para la sesión del jueves. Lo de WhatsApp lo prueba Ana y el panel, Supervisión.

Claude lee la matriz, arma el esqueleto, te pregunta el estado real de cada requerimiento si no lo tiene claro, redacta las tarjetas y genera el PDF y la matriz de respuesta.

### Sin IA (línea de comandos)

Requiere Python 3.9+, `pip install openpyxl` y Chrome, Edge o Chromium instalado (o la variable `CHROME_PATH`).

```bash
cd skills/matriz-pdf
python scripts/guia.py leer MATRIZ.xlsx --hojas dentro                 # lista ID · módulo · requerimiento
python scripts/guia.py esqueleto MATRIZ.xlsx -o spec.json --hojas dentro
# … completa spec.json …
python scripts/guia.py generar spec.json                                # HTML + PDF + XLSX de respuesta
```

Para correr el ejemplo:

```bash
python skills/matriz-pdf/scripts/guia.py generar ejemplo/spec-ejemplo.json
```

## Matriz esperada

En cada hoja que se procesa, una fila de encabezado con una celda **`ID`** y otra que empiece con **`Requerimiento`** (y opcionalmente **`Módulo`**). Los requerimientos van debajo. Las hojas sin ese encabezado se ignoran, y con `--hojas` / `"hojas"` se filtran por nombre.

## Documentación

- [`skills/matriz-pdf/SKILL.md`](skills/matriz-pdf/SKILL.md): el flujo que sigue Claude.
- [`skills/matriz-pdf/REFERENCE.md`](skills/matriz-pdf/REFERENCE.md): todos los campos de la spec.
- [`skills/matriz-pdf/REDACCION.md`](skills/matriz-pdf/REDACCION.md): cómo redactar las tarjetas.

## Licencia

MIT
