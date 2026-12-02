# Conversación 2026-12-01 — "Ver bonificaciones" no liquida; liquidado vs cobrado

## Qué se reportó

Elisa (directora) entró a Gestión → "Bonificaciones por asesor" → "Ver bonificaciones" de noviembre y el
mes apareció como **LIQUIDADO**. Se pensó que ese botón había liquidado a todo el equipo. Además, varios
asesores ya no podían enviar su cuenta de cobro de noviembre.

## Qué pasaba en realidad (hoja `BonificacionesMes` de producción)

| Mes 2026 | Filas | Cobradas | Origen |
|---|---|---|---|
| May, Jun, Jul | 59 / 61 / 65 | 0 | Liquidación del gerente |
| Ago, Sep, Oct | 6 / 3 / 13 | todas | Botón "Cobrar" de cada asesor |
| Nov | 5 | 5 | Botón "Cobrar" el 30-nov (BNM-224 a BNM-228) |

- "Ver bonificaciones" **solo consulta**; nunca escribió nada. Noviembre nunca se liquidó.
- El servidor respondía `liquidado: liqRowsBA.length > 0`: bastaba que UN asesor cobrara para que el mes
  saliera "LIQUIDADO".
- Los 5 que cobraron el 30-nov recibían "Ya cobraste…" y el botón "Cobrar" les seguía apareciendo.
- `liquidarMes` rechazaba liquidar si alguien ya había cobrado. Como el asesor puede cobrar desde el
  último día del mes, el gerente no pudo liquidar desde agosto.
- Ver y cobrar usaban siempre el año en curso: en enero no se habría podido ver ni cobrar diciembre.
- Con el mes liquidado, el asesor veía y cobraba el recálculo en vivo, no el valor liquidado.

## Cambios

`apps_script.js`
- `esCobroDirecto_`: fila creada por "Cobrar" sin liquidación (`calculado_en` = `cobrada_en`).
- `bonificaciones_asesores`: `liquidado` solo si hay filas que no son de cobro directo; nuevo `cobradas`.
- `liquidarMes`: ya no se bloquea. Conserva las filas cobradas, sobrescribe en su sitio las no cobradas
  (`actualizarFila`), agrega las que faltan y borra las sobrantes con `borrarFilasPorColumna_`.
  Devuelve `conservadas`; el informe por correo incluye las cobradas.
- `filaLiquidada_` / `valoresDeFila_`: si hay fila guardada, `mis_bonificaciones` y `cobrar_bonificacion`
  usan esos valores. `mis_bonificaciones` devuelve `liquidado`, `cobrada`, `cobrada_en`.
- `periodoCobrable_(anio, mes, hoy)` y `cobrar_bonificacion` con `año` (sin año = año en curso).

`asesor.html`
- Gestión: "LIQUIDADO" solo si liquidó el gerente; si no, "PRELIMINAR" + cuántos ya enviaron cuenta.
- Mi bonificación: selector de año, etiqueta PRELIMINAR / LIQUIDADA POR GERENCIA / CUENTA DE COBRO
  ENVIADA, y aviso en vez del botón cuando ya se cobró.

Permisos sin cambio: liquidar es solo del gerente (`esGerente_`); gerente y directora ven todo (`esGestor_`).

## Datos

Se borraron de `BonificacionesMes` las filas 209-213 (BNM-224 a BNM-228, noviembre 2026) para que esos
5 asesores vuelvan a enviar su cuenta de cobro. Verificado: noviembre 0 filas, octubre 13. Las 5 cuentas
de cobro en PDF del 30-nov quedan sin respaldo y deben ignorarse.

## Pruebas

Prueba local en Node con hojas simuladas: 42/42 (cobro directo no liquida, permisos de liquidar,
liquidación que conserva lo cobrado, re-liquidación sin duplicar, cobro del valor liquidado, cruce de año).
La página no se probó en navegador: solo sintaxis.

## Cierre

- Deploy hecho por el usuario el mismo 1-dic-2026; confirmó que noviembre ya sale como PRELIMINAR.
- Decisión del usuario: "Cobrar" **se queda** abriéndose desde el último día del mes (no pasa al día 1
  del mes siguiente). Si un asesor cobra temprano y necesita reenviar, se borra su fila del mes.

## Pendiente

- `AJUSTE_CONTINUIDAD_2026_07` sigue sin eliminar.
