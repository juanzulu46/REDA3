# Conversación de trabajo — 26 noviembre 2026

Registro de la sesión con Claude Code: pedido, diagnóstico, corrección, verificación y resultado en producción.
Solo cambia `apps_script.js`: se agregan funciones que se ejecutan a mano desde el editor.
**No hace falta publicar una implementación nueva**, porque la página no usa ese código y los cambios se hicieron directamente en la hoja.

---

## 1. Pedido

Gloria Lema tenía dos usuarios. El usuario borró a mano el duplicado y cambió el código en las hojas,
pero ella reclamó: *"el pago hecho fue de $61.776 y el correcto era de $186.730, es decir hay una
diferencia de $124.954"*. Primero se pidió revisar la base sin modificarla y después corregirla con código.

## 2. Diagnóstico (sobre una copia descargada de `data_set_final`)

- Los dos usuarios eran **ASE-011 "Gloria Lema"** (el bueno) y **ASE-068 "Gloria Cecilia Lema"** (el duplicado), con la misma cédula.
- **ASE-068 no se había borrado**: seguía en estado Activo. Además tenía la comisión de cerradora de **ARR-289**
  (noviembre, 245.000). La fila que faltaba en Asesores era ASE-036, y ninguna hoja la usa.
- La bonificación de octubre 2026 (**BNM-215**) se liquidó y cobró el 3-nov cuando ARR-284, ARR-285 y 4 acciones
  de Marketplace estaban en ASE-068. Por eso solo contó ARR-270 y 1 acción.
- `liquidarMes` no permite volver a liquidar un mes que ya tiene filas cobradas, así que esa fila nunca se actualizó.

| | Liquidado | Correcto (unificado) |
|---|---|---|
| Comisión generada | 1.560.000 (ARR-270) | 2.712.000 (ARR-270 1.560.000 + ARR-284 672.000 + ARR-285 480.000) |
| Acciones | 1 | 5 |
| Categoría | PISO 4% | PIEDRA (1/2) |
| Total | 62.400 | **186.730** = fijo medio 78.250 + 4% × 2.712.000 |

- Diferencia según el sistema: **124.330**. Ella dice que recibió 61.776, que es 62.400 menos un 1% descontado
  al pagar, por fuera del portal. El gerente decide si se aplica el mismo descuento a la diferencia.

## 3. Cambio — `corregirDuplicadoGloria_` (`verDuplicadoGloria()` / `aplicarDuplicadoGloria()`)

1. Comprueba que ASE-011 y ASE-068 tienen la misma cédula. Si no coinciden, no toca nada.
2. Cambia ASE-068 por ASE-011 en Comisiones, Acciones e Inmuebles (`id_asesor_captador`), buscando por valor.
3. Deja ASE-068 en **Inactivo** sin borrar la fila. Así `liquidarMes`, que solo toma activos, ya no lo incluye.
4. Recalcula octubre 2026 de ASE-011 con `calcularCategoriaMes` + `basesBonificacion_`, que es el mismo cálculo
   de `liquidarMes`, y sobrescribe la fila de BonificacionesMes **solo si el total da 186.730**.
   `cobrada_en` se conserva.
5. No escribe si alguna de esas hojas tiene un filtro activo. Después de escribir, vuelve a leer cada celda para
   confirmarla y limpia el caché. Si se ejecuta otra vez, no duplica nada.

## 4. Resultado en producción

- `verDuplicadoGloria()` → mostró 10 cambios pendientes, sin filtros activos.
- `aplicarDuplicadoGloria()` → **APLICADO, verificadas 10/10** (19:56).
- Revisión independiente: se descargó otra vez la hoja y se comparó celda por celda con la copia de antes.
  Cambiaron exactamente 9 celdas:
  - Asesores D68: Activo → Inactivo.
  - Comisiones A919: ASE-068 → ASE-011.
  - BonificacionesMes fila 202: 7 campos. `pct_variable` ya estaba en 0.04, por eso no cuenta como cambio.
  - Ninguna hoja cambió de número de filas. ASE-068 ya solo aparece en su propia fila de Asesores.

## 5. Pendiente

- Girar a Gloria la diferencia de octubre (124.330 bruto) por fuera del portal.
- Para futuros duplicados: **inactivar** el código duplicado en vez de borrar la fila. Si el mes ya fue cobrado,
  corregir la fila de BonificacionesMes, porque `liquidarMes` no puede volver a liquidarlo.
