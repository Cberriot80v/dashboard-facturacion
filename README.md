# Dashboard de facturación: ventas vs cobro

Cruza el **Funnel** de ventas (líneas de pedido) con la **Tabla Detalle Certificación** (facturación)
para saber si cada venta activada se está pagando.

- Clave de cruce: `Funnel.Contrato` = `Certificación.Línea Contrato`.
- Estados: Pagada · Pagada y revertida (decomisión) · Pendiente en plazo · No comisionable · **Activa sin pago** (alerta) · No activada.

## Ver el dashboard
Abre `docs/index.html` en el navegador, o publícalo con GitHub Pages
(Settings → Pages → Deploy from a branch → `main` / carpeta `/docs`).

## Actualizar con un mes nuevo
1. Pon los Excel de ventas (`Funnel_<Mes>.xlsx` o `Tabla_detalle_líneas_..._<Mes>.xlsx`) y de facturación
   (`Tabla_Detalle_Certif_..._<Mes>.xlsx`) en una o varias carpetas, por ejemplo `inbound/` y `outbound/`.
   El mes se lee del nombre del archivo; el tipo, por sus columnas; y el canal (Inbound/Outbound), por la columna Canal.
2. `pip install pandas openpyxl`
3. `python scripts/build_data.py inbound outbound --excel cruce.xlsx` → regenera `docs/data.js` y el Excel del cruce
   (hojas Resumen, No pagadas y Cruce: cada línea de venta con sus importes de facturación y la columna «¿Pagado?»).
4. Haz commit y push de `docs/data.js`.

> La web publicada usa datos generados con `--anonimo` (sin contrato, pedido ni agente).
> Para regenerarla: `python scripts/build_data.py inbound outbound --anonimo`.
> Sin `--anonimo`, `docs/data.js` contiene números de contrato, pedido y agente. Si el repositorio es público,
> GitHub Pages lo deja visible para cualquiera. Usa un repositorio privado con Pages privado
> (GitHub Enterprise) o comparte solo con quien corresponda.

## Seguimiento de activación de ventas (back office)
`docs/seguimiento.html` clasifica cada línea de venta en **Activa · En activación · A recuperar · Anulada · Cancelada · Inactiva**
(definiciones en `scripts/build_seguimiento.py` y en la propia página), con antigüedad de lo pendiente, motivos y un listado descargable.

```
python scripts/build_seguimiento.py inbound outbound --anonimo --excel Seguimiento_Activacion_BO.xlsx
# o, a partir del Excel de cruce ya generado:
python scripts/build_seguimiento.py Cruce_Funnel_Facturacion_2026.xlsx --anonimo
```
Genera `docs/seguimiento.js` y, con `--excel`, un Excel para el BO (Resumen, Motivos y una hoja por estado con contrato, pedido y agente).
`DIAS_PLAZO` (30) marca cuándo una venta en activación pasa a «A recuperar».
