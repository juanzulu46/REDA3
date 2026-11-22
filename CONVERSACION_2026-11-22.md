# Conversación de trabajo — 22 noviembre 2026

Registro de la sesión con Claude Code: pedido, decisiones, cambios, verificación y resultado en producción.
Cambian `asesor.html` (cliente) y `apps_script.js` (servidor). Deploy manual: pegar ambos en el proyecto
de producción de Apps Script y publicar nueva versión.

Commit: `6922023` — Tope de 12 meses en comisión y bonificación de arriendos, pestaña Resultado por
Asesor y P&G sin pérdidas falsas.

---

## 1. Pedido

> "1) Hay un error dentro del cálculo de meses de contrato, cuando supera los 12 meses la página calcula
> sobre esa base; el tope es de 12 meses para el asesor, pero si un contrato supera esa periodicidad la
> empresa se queda con eso. O sea, para el cálculo de la comisión se debe tomar como máximo 12 meses.
> 2) En el tablero agreguemos otra slide donde podamos ver el resultado de cada uno de los asesores completa.
> 3) Veo que hay un cálculo raro, hay unos negocios que dan pérdida. Que es el ingreso menos la comisión,
> creo que estás tomando la comisión total menos un mes de arriendo. Así no hacemos el cálculo."

## 2. Decisiones (respondidas por el usuario)

| Pregunta | Decisión |
|---|---|
| ¿Qué hacer con los arriendos ya guardados de más de 12 meses? | **Corregir todos**, incluidos los marcados Pagado: "no va a haber diferencia porque el gerente es el que habilita los pagos" |
| ¿La bonificación también lleva tope de 12? | **Sí**: la comisión generada del asesor usa máximo 12 meses |
| ¿Qué trae la slide nueva? | **P&G + bonificaciones**, una fila por asesor con totales |

## 3. Cambios

### 3.1 Tope de 12 meses (arriendos de administración, % oficina ≤ 10%)
- `asesor.html`, `calcBaseNegocio`: `factorAsesorMeses = min(meses, 12) / 12` (constante
  `MESES_TOPE_ASESOR`). Cubre la previsualización y lo que se guarda. La etiqueta muestra
  "× 12/12 · tope 12 meses" cuando el contrato supera 12.
- El ingreso de la empresa **no** lleva tope: cobros proyectados, cuenta de cobro, "comisión total
  contrato" y "empresa recibe" siguen con todos los meses; el excedente queda en la empresa.
- `apps_script.js`: helper `mesesComisionablesDe_(a) = min(mesesContratoDe(a), 12)`, usado en el
  cálculo de bonificaciones y en el PDF de bonificación. Los meses ya liquidados no se recalculan.
- Corrección de lo ya guardado: `verTope12Meses()` / `aplicarTope12Meses()`
  (`corregirTope12Meses_`). `valor_comision nuevo = actual × 12 / meses`. No corre con filtro activo
  en Comisiones, verifica celda a celda y anota los arriendos corregidos en la propiedad
  `TOPE12_CORREGIDOS` para no reducirlos dos veces.

### 3.2 P&G: pérdidas falsas
- Causa: `_dashCalcPyGAsesor` usaba `parseInt(meses_contrato) || 1`. En arriendos sin meses guardados
  el ingreso salía con 1 mes mientras la comisión se había calculado con 12.
- Arreglo: helper `mesesContratoDe(a)` en el cliente (espejo del servidor: meses guardados, o 12 si
  % ≤ 10%, o 1). Usado en el P&G y en "Comisión total contrato" de Mis Negocios y Gestión.

### 3.3 Pestaña "👥 Resultado por Asesor"
- Después de "Top Asesores" (`data-page="asesores"`, `_dashRenderAsesores`).
- Una fila por asesor: # arriendos, # ventas, ingreso empresa, (−) comisión asesor, utilidad bruta,
  (−) bonificaciones, resultado empresa, margen. Cuatro cajas de totales, fila TOTAL, orden por
  resultado, negativos en rojo. Clic en la fila abre el panel P&G con el detalle por negocio.
- Usa `_dashCalcPyGAsesor` por asesor y `_dashBonifMesEnPeriodo` con nuevo parámetro `idAsesor`.
- Sigue los filtros de año, meses, mercado y línea; las bonificaciones solo año y meses, y son las de
  meses ya liquidados.

## 4. Verificación
- `node --check` de `apps_script.js` y del script embebido de `asesor.html`: OK.
- Datos simulados: arriendo sin `meses_contrato` al 10% con comisión oficina $120.000 → ingreso
  $720.000 (antes $60.000) contra comisión $180.000; la pestaña nueva pinta filas, totales y margen.
- No probado en navegador por Claude; el usuario desplegó y ejecutó las funciones en producción.

## 5. Resultado en producción (22-nov-2026, 1:19–1:21 p.m.)
Solo había un arriendo de más de 12 meses: **ARR-205** (mayo 2026, 60 meses, marcado PAGADO).

| Fila | Asesor | Punta | Antes | Después |
|---|---|---|---|---|
| 641 | ASE-010 | Captador | $350.769 | $70.154 |
| 642 | ASE-032 | Cerrador | $480.000 | $96.000 |
| | | **Total** | **$830.769** | **$166.154** |

`aplicarTope12Meses()` → "APLICADO → escritas 2". La empresa recupera $664.615 en el registro.

## 6. Pendientes
- ARR-205 sigue marcado Pagado: si los $830.769 originales ya se giraron, quedan $664.615 por cruzar
  con los asesores.
- No volver a ejecutar `aplicarTope12Meses()` para arriendos nuevos: la página ya guarda con tope y
  se reducirían otra vez.
- "Retención neta" del Resumen Financiero sigue tomando un mes de canon + administración como
  ingreso del arriendo; falta que el usuario diga si la quiere con el contrato completo.
- Si tras el despliegue sigue saliendo algún negocio en pérdida, revisar por ID.
