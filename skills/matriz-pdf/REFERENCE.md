# Formato de la spec (`spec.json`)

Las rutas relativas (`matriz`, `salida`) se resuelven desde la carpeta de la spec.

## Campos generales

| Campo | Obligatorio | Qué es |
|---|---|---|
| `proyecto` | sí | Nombre del producto o proyecto. Va en el título y en el nombre de los archivos. |
| `area` | sí | Área de la matriz (Ventas, Taller…). |
| `fecha` | sí | Fecha legible: «10 de noviembre de 2026». |
| `fecha_iso` | sí | `2026-11-10`. Va en el nombre de los archivos. |
| `matriz` | sí | Ruta al `.xlsx`. |
| `secciones` | sí | Lista de secciones con tarjetas (ver abajo). |
| `emisor` | no | Quién responde (tu empresa). Va en el subtítulo y en la columna «Estado <emisor>». |
| `prefijo` | no | Solo IDs que empiezan así (`VEN-`). Si se omite, toma cualquier ID con forma `ABC-1…`. |
| `hojas` | no | Solo hojas cuyo nombre empieza así (`dentro`). |
| `panel` | no | URL base del panel. Disponible como `{{panel}}` y en pasos `abrir`. |
| `salida` | no | Carpeta de salida. Default: la carpeta de la spec. |
| `titulo` | no | Default: `Guía de prueba · Matriz <proyecto> <area>`. |
| `intro` | no | Lista de viñetas de «Cómo usar esta guía». Reemplaza las de default. |
| `intro_extra` | no | Viñetas que se agregan después de las de default. |
| `intro_html` | no | HTML libre después de «Cómo usar» (avisos, tabla de teléfonos de prueba…). Clase útil: `<div class="leyenda">`. |
| `entrega` | no | `{ID: "qué se entrega"}`: estado L, tabla «Listos antes de la sesión». |
| `segunda` | no | `{ID: "qué se entrega"}`: estado E, tabla «Segunda entrega». Ajusta `segunda_cuando`. |
| `insumo` | no | `{ID: ["qué necesitamos", "quién"]}`: estado B, tabla «Esperan un dato o una decisión». |
| `validados` | no | `[ID, …]`: estado C, tabla «Ya validados». |
| `aprobadores` | no | `[["Nombre", "Rol"], …]`: tabla de firmas al final. |
| `casillas` | no | Default: `["Cumple", "No cumple", "Pendiente", "Bloqueado por insumo"]`. |
| `estados` | no | Para renombrar estados: `{"C": "Ya validado por el cliente"}`. |
| `papel` | no | `A4` o `Letter` (default: Letter). |
| `css_extra` | no | CSS adicional (color de marca, logo…). |
| `<tabla>_titulo` / `<tabla>_intro` | no | Cambian el título o la intro de `entrega`, `segunda`, `insumo` o `validados`. |

## Estados

| Código | Etiqueta | Dónde va |
|---|---|---|
| `F` | Funciona | tarjeta |
| `P` | Parcial: `hoy` dice qué falta | tarjeta |
| `N` | No funciona: `hoy` dice qué pasa y cuándo se corrige | tarjeta |
| `X` | No aplica en esta etapa: `hoy` dice por qué | tarjeta |
| `L` | Listo antes de la sesión | `entrega` (o tarjeta, con `hoy` = qué se entrega) |
| `E` | Segunda entrega | `segunda` |
| `B` | Bloqueado por insumo | `insumo` |
| `C` | Ya validado | `validados` |

## Sección

```json
{"titulo": "Por WhatsApp, como cliente", "intro": "Desde su celular…", "requerimientos": {"VEN-01.1": {…}}}
```

## Tarjeta (requerimiento)

| Campo | Qué es |
|---|---|
| `estado` | Código de la tabla de arriba. Obligatorio. |
| `quien` | Quién lo prueba (etiqueta a la derecha). |
| `datos` | Datos de prueba en una caja gris, antes de los pasos. |
| `lead` | Línea antes de los pasos: «Desde el celular de **Ana**, por WhatsApp:». |
| `pasos` | Lista. Cada paso puede ser texto (HTML permitido), `{"escribir": "texto"}` → «Escriba: `texto`» (cambia el verbo con `"verbo": "Diga"`) o `{"abrir": "/ruta", "texto": "Menú → Pantalla", "extra": " y filtre por hoy"}` → enlace al panel. |
| `espera` | Qué debe pasar. |
| `valida` | Dónde se comprueba el efecto (panel, CRM, correo). |
| `hoy` | Estado actual: qué falta (P/N) o qué se entrega (L). |
| `nota` | Advertencia en cursiva (datos que no se liberan, orden de pruebas…). |

En cualquier texto: `` `texto` `` se convierte en mensaje para copiar (caja verde) y `{{panel}}` en la URL del panel. Las claves que empiezan con `_` se ignoran.
