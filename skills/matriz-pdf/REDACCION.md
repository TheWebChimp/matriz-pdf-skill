# Cómo redactar la guía

La guía la lee el cliente que va a validar, no un desarrollador. Debe poder seguirla sola, con el celular en una mano y la guía en la otra.

## Tono

- Habla de **usted**, en el español del cliente (respeta su variante regional y sus términos).
- Sin jerga técnica: nada de «API», «endpoint», «prompt», «webhook», «deploy». Di lo que ve la persona: «el panel», «Ventas → Prospectos», «le llega un correo».
- Frases cortas. Un paso es una sola acción.

## Requerimiento

- El texto del requerimiento sale de la matriz tal cual: no lo edites en la spec (el script lo toma del `.xlsx`).

## Cómo probar

- Pasos numerados, concretos y en orden. Lo que se escribe va en `{"escribir": …}` o entre backticks, para copiarlo tal cual.
- Si hace falta empezar de cero (`/reset` o equivalente), es el primer paso.
- **Datos de prueba ficticios y distintos en cada prueba**: correos `nombre+1@…`, `nombre+2@…`, identificaciones inventadas. Nunca datos de clientes reales.
- Si una prueba sigue la conversación de otra, dilo: «En la conversación de VEN-02.1.» Ordena las secciones para que esto fluya.
- `quien` dice quién la hace (persona o rol), sobre todo cuando cada quien tiene un celular o usuario distinto.

## Qué debe pasar

- Algo observable y verificable: qué responde, qué aparece, qué se crea. Con valores concretos cuando se pueda («Precio $4,500 al 9/11»).
- Si el valor cambia con el tiempo (precios, inventario), di contra qué se compara en `valida`.

## Dónde se valida

- Solo cuando hay un efecto fuera de la conversación: una tarjeta en el panel, un registro en el CRM, un correo. Di la pantalla exacta y qué buscar.

## Hoy (estado actual)

- **Funciona (F)**: sin `hoy`. Solo se marca así si se probó.
- **Parcial (P)**: qué sí hace y qué le falta, en una o dos frases. Sin excusas ni promesas vagas.
- **No funciona (N)**: qué pasa y cuándo queda corregido.
- **Bloqueado (B)**: no es desarrollo pendiente. Di exactamente qué dato, archivo o decisión falta y quién lo tiene que dar.
- **Listo antes de la sesión (L)**: qué se entrega. Cuando ya esté, pásalo a tarjeta con sus pasos en la siguiente versión.

## Secciones

- Por canal o por quién prueba: «Por WhatsApp, como cliente», «En el panel, como supervisor», «Por correo».
- La intro de cada sección dice desde dónde se prueba y con qué usuario.
- Al final, las tablas: listos antes de la sesión, segunda entrega, esperan un insumo y ya validados.

## Antes de entregar

- Todos los IDs de la matriz están en la guía, sin que sobre ni falte ninguno (el script lo valida).
- Los conteos del encabezado cuadran con lo que se le dijo al cliente.
- Ninguna tarjeta tiene «Cómo probar» vacío, salvo las que remiten a otra prueba.
- Sin nombres, teléfonos ni datos reales que no deban salir del equipo.
