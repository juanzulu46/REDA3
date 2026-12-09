# Conversación 2026-12-08 — Cormorán 606 repetido, "Eliminar" bloqueado, puntas por asesor y pruebas

## Qué se reportó

1. Elisa: "Número de puntas en el dashboard en informe general".
2. Elisa: el apto de Cormorán aparece dos veces en Gestión y al eliminar sale en rojo
   *La hoja "Ventas" tiene fórmulas en las filas del negocio o debajo; no se borró nada para no dañarlas.*
3. Juan: el sistema falla cada semana; pide validar más y preguntar antes de asumir.

## Qué pasaba en realidad (hoja `data_set_final`, revisada en solo lectura)

- **Fórmula suelta.** `Ventas!I84` tenía `=I49/2` (mitad de la comisión de VNT-051), escrita a mano dentro de
  tres filas en blanco (82-84). `borrarPorReescritura_` aborta si hay cualquier fórmula desde la fila del negocio
  hasta el final, así que ninguna venta de la fila 83 hacia arriba se podía eliminar. VNT-085 está en la 73.
- **El duplicado.** VNT-085 (sep-2026, INM-206 "Cormorán apto 606 T1 - etapa 1") tiene 3 cuotas: PAG-134 (20%) y
  PAG-135 (30%) pagadas, y PAG-136 (50%, "Escrituracion", $3.359.392) pendiente. En noviembre esa tercera cuota se
  registró como venta nueva: VNT-095, sobre un inmueble creado otra vez (INM-456 "Cormoran 606 T1"), misma
  compradora (CLI-366), una cuota PAG-189 de $3.359.393 pagada el 27-nov. El control de duplicados comparaba
  `id_inmueble` + mes y no la vio.
- **Por qué no se pudo borrar ninguna.** VNT-095 pide "cancelar" porque Julio Rubio (ASE-017) ya cobró la
  bonificación de noviembre (BNM-228). VNT-085 chocó con la fórmula. Borrar VNT-085 habría eliminado dos cuotas
  ya pagadas.
- **Diferencia de comisión.** VNT-085 tenía captación "Constructora" (sin círculo, 15%); VNT-095 se registró con
  "Círculo de Influencia" (17,5%). A Julio se le pagaron $587.894 por la cuota 3; con 15% eran $503.909.
- **Puntas.** El dashboard no tiene una pestaña "Informe general". Las puntas solo salían como marcador en Top
  Asesores y en la dispersión de Ofi & Ori, y contaban la participación vacía como 0 (el P&G la cuenta como 1).

## Decisiones (Juan, en esta sesión)

- Queda VNT-085 completa. Se elimina VNT-095 y el inmueble repetido INM-456.
- Todo VNT-085 queda con captación "Círculo de Influencia": la comisión de Julio pasa de $1.007.817,6 a
  $1.175.787,2. Las cuotas 1 y 2 ya se pagaron al 15%: **se le deben $83.985**, que gerencia gira por fuera del
  portal (el sistema guarda la marca de pagado por cuota, no el valor pagado).
- Puntas: columnas en **Resultado por Asesor**, contadas **por participación** (50/50 = 0,5 cada uno).

## Por qué falla cada semana

1. No había pruebas automáticas: cada cambio se probaba a mano en producción.
2. La hoja se edita a mano (fórmulas, filtros, filas en blanco) y el código asumía que estaba intacta.
3. Los controles de entrada dejaban crear datos malos que después aparecían como "errores".
4. `eliminar_negocio` no tenía respaldo: si fallaba a mitad dejaba el negocio a medias.

## Cambios

`apps_script.js`
- `celdasConFormula_`, `mensajeFormulas_`: el error de fórmulas dice la celda y la fórmula y cómo resolverlo.
- `eliminar_negocio`: revisa fórmulas en las cuatro hojas antes de borrar (`formulasQueBloquean_`) y borra dentro
  de `conRespaldo_`. Una venta con cuotas ya pagadas pide una confirmación aparte (`confirmar_pagados`).
- `clavesInmueble_`, `inmueblesParecidos_`, `ventaParecida_`: `registrar_venta` y `verificar_duplicado` avisan si
  el mismo comprador ya tiene una venta sobre ese inmueble (o uno de nombre parecido) o con cuotas pendientes.
  `registrar_inmueble` pide confirmación si el nombre es parecido a uno existente. Siguen siendo confirmaciones,
  no bloqueos.
- `saludSistema_` / `verSaludSistema()` y acción `salud_sistema` (solo gestores): fórmulas, filtros, filas en
  blanco, huérfanos, negocios a medias, ids repetidos, cuotas que no suman, participaciones ≠ 100%, ventas e
  inmuebles que parecen repetidos.
- `verLimpiezaHojas()` / `aplicarLimpiezaHojas()`: quita fórmulas sueltas, convierte en valor las que estén en
  filas de datos y compacta las filas en blanco (`compactarFilasVacias_`, con verificación celda a celda).
- `verFusionVNT085()` / `aplicarFusionVNT085()`: arreglo de datos de esta sesión. Comprueba que los datos sean los
  revisados hoy, corre dentro de `conRespaldo_`, verifica al final y es idempotente.

`asesor.html`
- Resultado por Asesor: columnas "Puntas capt.", "Puntas cierre", "Total puntas" y fila TOTAL.
- `_dashPartPunta`: una sola regla (participación vacía = 1) para Resultado por Asesor, Top Asesores, Ofi & Ori
  y el Top asesor de KPI. Antes Top Asesores y Ofi & Ori la contaban como 0.
- Eliminar: confirmación aparte (`BORRAR PAGADAS`) si la venta tiene cuotas pagadas.
- Venta: el aviso de posible duplicado muestra el motivo que da el servidor; al editar no cuenta la propia venta.
- Inmueble: confirmación si ya hay uno parecido.
- Gestión: aviso arriba con los hallazgos de `salud_sistema`.

`tests/` (nuevo) y `package.json`
- `gas-mock.js`: simulador en memoria de `SpreadsheetApp` y demás servicios; carga `apps_script.js` tal cual.
- `datos.js`: copia reducida del caso real (VNT-085, VNT-095, fórmula suelta, BNM-228).
- `servidor.test.js` (23 casos) y `dashboard.test.js` (5 casos). `npm test`.

## Verificación

- `npm test`: 28 de 28. Durante la sesión una prueba encontró que `_dashCalcRanking` seguía con la regla vieja.
- La fusión se probó sobre la copia del caso real: VNT-085 queda 3/3 pagada, PAG-136 en nov-2026, captador en
  $1.175.787,2, sin VNT-095 ni INM-456, `BonificacionesMes` igual; segunda ejecución no cambia nada; un fallo a
  mitad restaura todo.
- No se probó contra la hoja real ni en el navegador: falta el deploy.
- En la hoja real solo se revisaron fórmulas en Ventas, filas 73 a 90. Pagos, Comisiones, Partes e Inmuebles no se
  revisaron; `verSaludSistema()` las lista todas.

## Pendiente (lo hace el gerente)

1. Pegar `apps_script.js` y `asesor.html` y publicar nueva versión sobre la implementación en uso.
2. `verSaludSistema()` → revisar → `verLimpiezaHojas()` → `aplicarLimpiezaHojas()`.
3. `verFusionVNT085()` → revisar que el informe coincida con lo de arriba → `aplicarFusionVNT085()`.
4. Girarle a Julio Rubio los $83.985 de las cuotas 1 y 2.
5. Ctrl+F5 y confirmar: VNT-085 una sola vez y 3/3 pagada; columnas de puntas en Resultado por Asesor.

## Después del deploy: lo que encontró `verSaludSistema()` en producción

Juan desplegó y ejecutó `verSaludSistema()` (10:51 p.m.). Además de lo esperado (fórmula en I84, filas en blanco
82-83, VNT-085/VNT-095), salieron hallazgos que nadie había visto. Se revisó cada fila en la hoja real.

**Residuos de borrados viejos** (no afectan bonificaciones ni dashboard, que parten de los negocios existentes):
- Comisiones de VNT-052 (ASE-003, 2 filas), VNT-060 (ASE-017 $503.908,8 y ASE-003 $1.091.802,4: un intento
  anterior del mismo Cormorán 606) y VNT-065 (ASE-032, 2 filas). Sin venta, cuotas ni partes.
- 12 cobros de ARR-212 (COB-237 a COB-248, $130.000, jun-2026 a may-2027, COBRADO). El arriendo no existe.

**Necesitan decisión de Elisa / gerencia:**
1. **VNT-059**: no hay fila en Ventas, pero sí PAG-059 ($28.000.000, dic-2027, pendiente), partes PRT-541/542
   (CLI-348 vende, CLI-365 compra) y 3 comisiones (ASE-010 captadora 50% $807.100 y cerradora $7.000.000;
   ASE-022 captador 50% $807.100). ¿Negocio real que perdió la cabecera o eliminado a propósito?
2. **VNT-033** (Origen Apto 303 T1, comisión $16.682.400): tres cuotas. PAG-033 "Migrado desde Pipeline"
   ene-2026 $16.682.400 pagada; PAG-098 "A la promesa" ene-2026 $8.341.200 pagada; PAG-099 "A Escrituración"
   ene-2027 $8.341.200 pendiente. La migrada parece sobrar; con ella el dashboard da la venta por cobrada.
3. **VNT-043** (Vivara Apto 917, ene-2026, comisión $7.604.992,5): sin asesores ni partes. Cuotas PAG-151
   ($6.844.493, pagada) y PAG-152 ($760.499, jul-2027). Falta saber captador y cerrador.

**Menores:**
- VNT-046 (Bodega Av. 30 de Agosto): ASE-003 dos veces como Cerrador al 50% ($2.505.000 cada fila). En plata
  equivale a 100%; confirmar que el cierre no era compartido con ASE-015.
- VNT-022 (La Pupy, sep-2025) sin partes; ARR-066 (Portal de Cerritos - Terraza, jun-2025) sin asesores, partes
  ni cobros. Migrados, ya marcados pagados.
- 29 pares de inmuebles de nombre parecido: hay repetidos reales (INM-030 "Nobori 103" / INM-247 "Nobori Apto
  103") y falsos (INM-024 / INM-113 "Galicia Mall Plaza" vs "Plaza 2"). Lista para revisar, sin fusión automática.

**Decisión de Juan (cierre de sesión):** estos hallazgos se dejan como están por ahora. Commit `7330e36` subido.

## Estado al cerrar (para retomar)

- Código desplegado en producción y respaldado en GitHub.
- **Sin ejecutar todavía en la hoja:** `aplicarLimpiezaHojas()`, `verFusionVNT085()` (Juan debe pegar el informe
  para revisarlo) y `aplicarFusionVNT085()`. Hasta entonces Cormorán 606 sigue apareciendo dos veces.
- Sin girar: $83.985 a Julio Rubio.
- Sin hacer: función para borrar los residuos y arreglos de VNT-059, VNT-033 y VNT-043 (esperan respuesta).

## Quedó fuera

- Proteger las hojas contra edición manual y un correo diario con la revisión de salud.
- En Resultado por Asesor, el TOTAL de "# Arr." y "# Vtas." repite el negocio por cada asesor (el de puntas no).
- CLI-474 ("vendedor" de VNT-095) puede ser un cliente repetido de CLI-297; no se tocó.
