# Planilla de Stock, Precios y Vencimientos en Google Sheets

Esta guía explica cómo conectar una **hoja de Google Sheets nueva** (aparte de la sincronización principal y del lector de facturas) para editar **stock, precios, costos, vencimientos y lotes** de forma masiva desde la compu o el celular, mientras la caja descuenta el stock automáticamente en la hoja cada vez que vendés.

---

## Paso 1: Crear la planilla y pegar el script (solo una vez)

1. Abrí **[sheets.new](https://sheets.new)** en Google Drive (se crea una planilla nueva) y ponele un nombre, por ejemplo: `Stock y Precios Despensa`.
2. En el menú superior, entrá a **Extensiones → Apps Script**.
3. Borrá todo lo que aparece en el editor y pegá el contenido completo del archivo [`sheets-stock-precios.gs`](sheets-stock-precios.gs).
4. Verificá en la línea 24 que `SECRET` coincida con tu clave (`'despensamym'`).
5. Guardá con **Ctrl + S** (o el ícono de disquete).

## Paso 2: Publicar el script como Aplicación web

1. Arriba a la derecha, tocá **Implementar → Nueva implementación**.
2. En el engranaje de **Seleccionar tipo**, elegí **Aplicación web**.
3. Configurá:
   - **Descripción:** `Stock y precios`
   - **Ejecutar como:** `Yo`
   - **Quién tiene acceso:** `Cualquier persona`
4. Tocá **Implementar**. La primera vez Google te va a pedir autorizar permisos: tocá **Autorizar acceso → tu cuenta → Configuración avanzada → Ir a ... (no seguro) → Permitir**.
5. Copiá la **URL de la aplicación web** (termina en `/exec`).

## Paso 3: Conectar en la app

1. Abrí la app de Caja Despensa y andá a **Productos → 📊 Planilla de Stock y Precios (Sheets)** (o desde **Más → Planilla de Stock y Precios (Sheets)**).
2. Pegá la URL que copiaste y tocá **Guardar y probar conexión**.
3. Tocá **⬆️ Subir todo mi inventario a Sheets** para llenar la planilla con tus productos y lotes actuales.

> **Tip para varios dispositivos:** Si querés que el enlace quede guardado automáticamente tanto en la compu como en el celular sin pegarlo en cada dispositivo, pegá esa misma URL en la constante `SHEET_STOCK_URL` dentro de `index.html`.

---

## Cómo usar las pestañas de la planilla

El script crea 3 pestañas automáticamente:

### 1. Pestaña `Productos`
Columnas principales que podés editar libremente:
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

1. **Cuando vendés en la caja:** la app descuenta automáticamente el stock en la hoja de Sheets (si el producto usa lotes, descuenta primero del lote que vence antes — FEFO — y elimina lotes agotados). **Nunca pisa los precios ni costos** que puedas estar editando en ese momento en Sheets.
2. **Cuando editás precios, costos, stock o vencimientos en Sheets:** abrí la app, tocá **⬇️ Traer cambios desde Sheets**, revisá el resumen de cambios y tocá **Aplicar cambios**.
   - Los precios modificados se marcan automáticamente para reimprimir etiquetas de góndola.
   - Los cambios se sincronizan al instante con la nube principal para que aparezcan también en el celular y la compu.
