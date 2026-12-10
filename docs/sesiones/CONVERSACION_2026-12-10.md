# Conversación 2026-12-10 — Ojo para ocultar los valores en Resultado por Asesor

## Qué se pidió

Juan: en el dashboard, pestaña **Resultado por Asesor**, un botón al lado de cada fila para ocultar y mostrar
los saldos. Por defecto todos los datos numéricos ocultos, y él elige cuáles ver.

## Decisiones (Juan, en esta sesión)

- Fila tapada: se oculta **todo lo numérico** (# Arr., # Vtas., puntas, ingreso, comisión, utilidad,
  bonificaciones, resultado y margen). Solo queda el nombre.
- La fila **TOTAL** y las 4 cajas de arriba quedan **siempre visibles**.
- El clic en la fila **sigue abriendo** el panel lateral de P&G aunque la fila esté tapada.
- Botón general **Mostrar todos / Ocultar todos**. Lo destapado se recuerda durante la sesión (al cambiar mes,
  año o filtros) y vuelve a quedar todo oculto al recargar la página.

## Cambios

`asesor.html` (no se tocó `apps_script.js`)

- Estado en memoria: `_dashAsesoresVisibles` (ids destapados) y `_dashAsesoresEnTabla` (ids de la tabla pintada,
  para el botón general). No se usa localStorage, igual que el resto del dashboard.
- `_dashRenderAsesores`: columna nueva a la izquierda con el ojo (`data-ojo-asesor`), botón general encima de la
  tabla (`data-ojo-todos`) y `celdas(f, oculto)`. En una fila tapada los valores **no se escriben en el HTML**:
  se pinta `••••`.
- Listener delegado de `#dashContent`: el ojo y el botón general se atienden antes que `[data-asesor]`, así no
  abren el panel de P&G. Repintan con `cargarDashboard(false)` (datos en caché, sin ir al servidor).
- Estilos `.rpa-ojo`, `.rpa-todos` y `.rpa-oculto`.

## Verificación

- Sintaxis del script de `asesor.html`: sin errores. `npm test`: 28 de 28.
- **No se probó en el navegador.**

## Estado al cerrar (para retomar)

- **Sin desplegar:** falta pegar `asesor.html` en el proyecto de producción de Apps Script.
- Siguen pendientes los puntos del cierre del 2026-12-08 (`aplicarLimpiezaHojas()`, fusión de VNT-085, giro de
  $83.985 a Julio Rubio, VNT-059 / VNT-033 / VNT-043).

## Quedó fuera

- Al pulsar un ojo se repinta la pestaña completa y puede verse un parpadeo de "Cargando…". Si molesta, cambiar
  a actualizar solo la fila.
- Con el TOTAL visible, si se destapan todos menos uno, ese valor se puede deducir por resta (aceptado por Juan).
- El ojo solo aplica a Resultado por Asesor: Top Asesores, Ofi & Ori y el panel de P&G siguen mostrando valores.
