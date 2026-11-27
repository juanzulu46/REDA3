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

- Al volver a correr `verDuplicadoGloria()` sale "Cambios pendientes (0)", así que la función ya no tiene nada que hacer.
  Ojo: la "diferencia a girar 0" de ese informe compara contra la fila ya corregida, **no** quiere decir que se le pagó.

## 5. Cierre: borrado de la fila ASE-068

- Inactivar no bloquea el ingreso: `login_password` no revisa `estado`. Con el correo y la clave de ASE-068 se podía
  seguir entrando y registrar negocios otra vez en el código duplicado. Las listas de los formularios, las
  liquidaciones y el tablero sí filtran por `estado = Activo`.
- Como ya ningún registro usaba ASE-068, el usuario **borró la fila 68 de Asesores**, que era la última. Dice que todo
  quedó bien; no se verificó con una descarga porque la hoja se restringió en ese momento.
- `siguienteId` usa el número más alto más uno, así que el próximo asesor nuevo recibirá ASE-068. No hay conflicto.
  Si alguien vuelve a correr `aplicarDuplicadoGloria`, la comprobación de cédula detiene la función.

## 6. Organización de la carpeta (commit `3bb6266`)

- El código se queda en la raíz (`apps_script.js`, `asesor.html`, `server.js`, `package.json`), porque `server.js` sirve
  `asesor.html` desde `__dirname`.
- Carpetas nuevas: `docs/sesiones/` (conversaciones y notas), `dashboard/` (`.pbix` y `.dax`) y `documentos/`
  (cuenta de cobro e informes 2025). Se agrega `README.md` con el mapa de la carpeta y los pasos para desplegar.
- Se borraron el archivo de bloqueo `~$data_set_final.xlsx` y las dos copias locales viejas del Excel.
  El `.pbix` está conectado a un conjunto de datos en la nube, no a esos archivos. `*.pdf` se agregó a `.gitignore`.

## 7. Acceso a la hoja

- La hoja `data_set_final` **ya no es pública**: el usuario la restringió al terminar.
  Para revisarla en otra sesión: el usuario descarga el `.xlsx` en la carpeta (está excluido de git),
  o se usa Chrome con su sesión iniciada, o el conector de Google Drive, que hoy falló al iniciar sesión.

## 8. Pendiente

- Girar a Gloria la diferencia de octubre (124.330 bruto) por fuera del portal. Ella entra con el usuario de ASE-011.
- Para futuros duplicados: pasar todo al código bueno con una función ver/aplicar y luego borrar la fila del
  duplicado, que así ya no tiene nada asociado. Si el mes ya fue cobrado, corregir la fila de BonificacionesMes,
  porque `liquidarMes` no puede volver a liquidarlo.
