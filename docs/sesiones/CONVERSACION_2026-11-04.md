# Conversación de trabajo — 4 noviembre 2026

Registro de la sesión con Claude Code: pedido, decisiones, cambios y verificación.
Solo cambia `asesor.html` (cliente); `apps_script.js` no se tocó. Deploy manual: pegar `asesor.html`
en el proyecto de producción de Apps Script y publicar nueva versión.

Commit: `db2e563` — Cuotas con comision del asesor y P&G por asesor en el dashboard.

---

## 1. Pedido

> "1) En la tarjeta de detalle de los negocios no poner el valor de las cuotas sino el valor de la
> comisión del asesor.
> 2) En el dashboard, que le demos click a un asesor en las distintas secciones y saque una tarjeta al
> lado de un P&G corto, con los negocios arriendo y venta, la cantidad, cuánto se le pagó de comisión
> y la utilidad bruta, cuánto le queda a la empresa. Que funcione con los filtros y que sea dinámico."

## 2. Decisiones (respondidas por el usuario)

| Pregunta | Decisión |
|---|---|
| ¿En qué tarjeta cambian las cuotas? | **Ambas**: Gestión y Mis Negocios |
| ¿"Cuánto se le pagó de comisión"? | **Comisión causada**: arriendo completa; venta proporcional a lo cobrado por la oficina (misma regla de `_dashComisionAsesoresRecibida`) |
| ¿Cómo se atribuye el ingreso de la empresa al asesor? | **50% × participación** (misma regla de "Generado a la empresa" y de bonificaciones, `apps_script.js` ~2317 / ~2367) |

## 3. Cambios en `asesor.html`

### 3.1 Cuotas muestran la comisión del asesor
Comisión de un asesor en una cuota = `valor_comision × valor_cobrado / comision_oficina`
(`comision_oficina` es la neta, así que vale también con colegaje).

- **Mis Negocios**: la fila de cada cuota ya no muestra el valor cobrado; queda
  `Cuota i (mes año) … Mi com: $X`.
- **Gestión, panel expandible** (`negExpPanelHTML`, `opts.cuotas`): cada cuota lista la comisión de
  cada asesor participante (`Nombre $x · Nombre $y`). La línea final pasó de "Total cuotas / Pendiente"
  a "Comisión asesores en cuotas: $total".
- **Gestión, fila "En <mes>: Cuota i de n"** (`filaPeriodoVentaHTML`, filtro por mes de pago): muestra
  la comisión de asesores de esa cuota; si hay filtro por asesor, solo la de ese asesor.
- Sin cambios: el stat "Cuotas del periodo" y el modal de editar cuota (ahí se necesita el valor cobrado).

### 3.2 P&G por asesor en el Dashboard
- Estado `_dashAsesorPyG` (id del asesor abierto) y panel `<aside id="dashPyG" class="dash-pyg">` fuera
  de `#dashContent`, fijo a la derecha (pantalla completa en celular). Cierra con ✕ o Escape.
- `cargarDashboard` re-pinta el panel al final de cada render → sigue año, meses, línea de negocio,
  mercado, pestaña y refresco.
- `_dashCalcPyGAsesor(data, idAsesor, año, mesesSel)`:
  - negocios del período con `_dashIdsSeparados` (respeta todos los filtros);
  - puntas del asesor agrupadas por negocio (participación vacía = 1);
  - **Arriendo**: ingreso = `comision_oficina × meses_contrato × 0.5 × part`; comisión = `valor_comision`.
  - **Venta**: ingreso = `recibido × 0.5 × part` (`_dashRecibidoPorVenta`); comisión =
    `valor_comision × min(1, recibido / comision_oficina)`; se calcula también la comisión pendiente por cobrar.
  - Utilidad bruta = ingreso − comisión; margen = utilidad / ingreso.
- `_dashRenderPyG`: comisión asesor y "le queda a la empresa"; tabla Arriendos | Ventas | Total
  (# negocios, ingreso empresa, comisión, utilidad bruta, margen); comisión de ventas pendiente por
  cobrar; lista plegable de negocios.
- Clic (listener delegado en `#dashContent` sobre `[data-asesor]`):
  - Top Asesores: nombres del podio y barras.
  - KPI Principales: alerta "Top asesor del período" (`_dashTopAsesor` ahora devuelve `id`).
  - Ofi & Ori: burbuja de un asesor abre el P&G; en burbujas de varios, clic en el nombre del panel de detalle.

## 4. Verificación
- `node --check` del script embebido: OK.
- Cálculo probado con datos simulados: arriendo con comisión oficina $1M × 12 meses, participación 1 →
  ingreso $6M; venta con $4M cobrados de $10M, participación 0,5, comisión $2M → ingreso $1M,
  comisión causada $800K, pendiente $1,2M. El filtro de línea "Venta" deja solo la venta.
- **No probado en navegador** (requiere login). Pendiente: probar con usuario gerente.
- Ojo al cuadrar: en arriendos la comisión del P&G coincide con "Desempeño Individual" de Top Asesores;
  en ventas no, porque esas barras suman la comisión completa y el P&G solo la causada.

## 5. Interpretación de una tarjeta (VNT-087, Dominica T4 507)

- Valor $485.078.000 × 2% = **comisión oficina $9.701.560**; por punta (50%) **$4.850.780**.
- Sandra Zapata tiene las dos puntas:
  - Captación sin círculo 30% → $1.455.234
  - Cierre con círculo 65% → $3.153.007
  - Total Sandra $4.608.241; le quedan a la empresa **$5.093.319**.
  (Los % se dedujeron de los montos; el "100%" es su participación en cada punta.)
- Venta primaria con 2 hitos de 50% (punto de equilibrio jun 2027, entrega nov 2028): por hito
  $727.617 (captación) + $1.576.504 (cierre) = $2.304.121.
- **PENDIENTE** porque ambos hitos son futuros; "comisión pagada en 0 de 2" = aún no se le ha pagado.
- **"✓ Pagado" es un botón** (solo gerente) para marcar el hito como pagado; marcado pasa a "↩ Quitar".
  No es un estado.

## 6. Pendientes
- El nombre del asesor sale repetido en cada cuota cuando tiene las dos puntas (efecto del cambio 3.1).
  Opciones ofrecidas: rotular la punta ("Sandra (Capt.) $… · Sandra (Cierre) $…") o sumar por asesor
  ("Sandra $2.304.121"). Falta que el usuario elija.
- Deploy: pegar `asesor.html` en el proyecto GAS de producción y publicar nueva versión.
