# Planilla de Stock, Precios y Vencimientos en Google Sheets

Esta guía explica cómo activar las **pestañas editables** (`Productos`, `Lotes` y `Movimientos`) directamente en tu **mismo Google Sheets actual**, sin perder la sincronización (`data`), sin tocar tu clave de Gemini para leer facturas y **sin cambiar el link** en la compu ni en el celular.

---

## Cómo activarlo en 3 pasos (una sola vez)

1. Abrí tu Google Sheets actual y entrá a **Extensiones → Apps Script**.
2. Borrá todo lo que tenés en `Código.gs`, pegá el contenido completo de [`Codigo.gs`](Codigo.gs) y guardá (**Ctrl + S**).
   - *Tu propiedad `GEMINI_KEY` queda guardada; no hace falta volver a cargarla.*
3. Arriba a la derecha, tocá **Implementar → Administrar implementaciones → ✏️ (lápiz) → Versión: "Nueva versión" → Implementar**.
   - *Usar "Nueva versión" mantiene exactamente el mismo link `/exec`, así que la app en tu compu y tu celular queda conectada sola.*

### Primer llenado de las pestañas

Podés llenar `Productos` y `Lotes` de cualquiera de estas 2 formas:
- **Desde Google Sheets:** recargá la planilla (`F5`) y entrá al menú superior **🏪 Despensa → Llenar Productos y Lotes desde la copia actual (data)**.
- **Desde la app:** andá a **Productos → 📊 Planilla de Stock y Precios (Sheets)** y tocá **⬆️ Subir todo mi inventario a Sheets**.

> *(Opcional)* Si en algún momento preferís usar una segunda planilla de Google Sheets aparte para stock y precios, creá una planilla nueva, pegá el mismo `Codigo.gs`, implementalo como Aplicación web y pegá esa URL en **Productos → 📊 Planilla de Stock y Precios (Sheets) → Conexión**.

---

## Pestañas que agrega junto a `data`

### 1. Pestaña `Productos`
Columnas que podés editar libremente:
- **Código**, **Producto**, **Categoría**
- **Costo** y **Precio** (podés usar fórmulas de Sheets, por ejemplo `=D2*1.35`, y después traer los precios calculados a la app)
- **Stock** y **Stock mínimo**
- **Vencimiento** (`AAAA-MM-DD` o `DD/MM/AAAA`)
- **Usa lotes** (`Sí` / `No`) y **Por peso (kg)** (`Sí` / `No`)
- *(Las columnas `Editado en Sheets` e `ID` en gris son automáticas; no hace falta tocarlas).*

### 2. Pestaña `Lotes` (vencimiento por lote)
- Cada fila es una tanda/lote con su **Cantidad** y su **Vencimiento**.
- En `Productos`, los productos con **Usa lotes = Sí** calculan su **Stock** automáticamente con `=SUMIF(...)` sumando todos sus lotes y muestran el vencimiento más próximo.
- Para cargar un lote nuevo desde Sheets, agregá una fila abajo en `Lotes` con el **Código** (o el nombre exacto en **Producto**), la **Cantidad** y el **Vencimiento**. Al terminar de escribir, la planilla vincula el lote automáticamente.
- Para dar de baja un lote agotado, poné **Cantidad = `0`** o borrá la fila.

### 3. Pestaña `Movimientos`
- Registro automático (últimos 500 movimientos) de cada venta, anulación, devolución, merma o ingreso de stock hecho desde la app.

---

## Cómo funciona en el día a día

1. **Cuando vendés en la caja:** la app descuenta automáticamente el stock en `Productos` / `Lotes` (si el producto usa lotes, descuenta primero del lote que vence antes — FEFO — y elimina lotes agotados). **Nunca pisa los precios ni costos** que puedas estar editando en ese momento en Sheets.
2. **Cuando editás precios, costos, stock o vencimientos en Sheets:** abrí la app, entrá a **Productos → 📊 Planilla de Stock y Precios (Sheets)**, tocá **⬇️ Traer cambios desde Sheets**, revisá el resumen de cambios y tocá **Aplicar cambios**.
   - Los precios modificados se marcan automáticamente para reimprimir etiquetas de góndola.
   - Los cambios se sincronizan al instante en `data` para que aparezcan también en el celular y la compu.
