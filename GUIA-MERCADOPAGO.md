# Avisos de Mercado Pago en vivo (Anti-estafas)

Esta función hace que cada vez que ingrese dinero **real** a tu cuenta de Mercado Pago (por **Transferencia a Alias/CVU**, **QR** o **Tarjeta/Point**), en tu compu y celular de **Caja Despensa** suene un timbre, te lea el monto en voz alta, muestre un **cartel verde arriba** y verifique automáticamente el cobro dentro de la pantalla **Cobrar**.

---

## Paso 1: Actualizar `Código.gs` (una sola vez)

1. Abrí tu Google Sheets → **Extensiones → Apps Script**.
2. Seleccioná todo (`Ctrl + A`), borrá y pegá el archivo [`Codigo.gs`](Codigo.gs) del repositorio. Guardá (`Ctrl + S`).
3. Tocá **Implementar → Administrar implementaciones → ✏️ (lápiz) → Versión: "Nueva versión" → Implementar**.
4. Recargá Caja Despensa (`F5`), tocá el ícono **📲** arriba a la derecha (o **Más → Avisos de Mercado Pago**) y tocá **🔔 Probar aviso** para comprobar el sonido y el cartel verde.

---

## Paso 2: Transferencias por Alias / CVU de CUALQUIER banco (en 1–2 segundos con MacroDroid)

Como las transferencias por Alias/CVU desde otros bancos (Galicia, Santander, Brubank, Cuenta DNI, Naranja X, MODO, etc.) muchas veces no aparecen en la API de Mercado Pago, la forma más rápida e infalible es reenviar la notificación real de tu celular Android hacia Caja Despensa:

1. En el celular Android donde tenés tu cuenta oficial de Mercado Pago, instalá **MacroDroid** (gratis en Play Store).
2. Abrí Caja Despensa → **📲 Avisos de Mercado Pago** → tocá **📋 Copiar link para MacroDroid** (y pasátelo por WhatsApp a ese celular).
3. En MacroDroid, tocá **+ Añadir macro**:
   - **Disparador (rojo):** *Eventos del dispositivo → Notificación → Notificación recibida → Seleccionar aplicación →* elegí **Mercado Pago** (también podés sumar otras billeteras/bancos si querés). Dejá el texto en *Cualquiera*.
   - **Acción (azul):** *Aplicaciones / Web → Solicitud HTTP (GET)* → pegá el link que copiaste (termina en `&titulo={not_title}&texto={notification}`). Activá la casilla **Codificar parámetros URL** (*URL encode*).
   - Poné un nombre (ej. `Avisos MP Caja`) y tocá **Guardar** (✓).
4. Listo: cada vez que alguien te transfiera a tu Alias/CVU o te pague por QR/Point, **en 1–2 segundos** suena y aparece en tu Caja Despensa.
   - *(El script ignora automáticamente tus propios pagos, transferencias salientes, códigos de seguridad y promociones).*

---

## Paso 3 (Recomendado): API oficial de Mercado Pago (QR y Point/Tarjeta sin depender del celular)

1. Entrá a **[mercadopago.com.ar/developers](https://www.mercadopago.com.ar/developers)** con tu cuenta de Mercado Pago.
2. Entrá a **Tus integraciones → Crear aplicación** (nombre: `Caja Despensa`, producto: `Pagos presenciales / Código QR`).
3. En la izquierda entrá a **Credenciales de producción** y copiá tu **Access Token** (empieza con `APP_USR-...`).
4. En tu Apps Script → **⚙ Configuración del proyecto** (engranaje a la izquierda) → **Propiedades del script → Agregar propiedad**:
   - Propiedad: `MP_ACCESS_TOKEN`
   - Valor: tu `APP_USR-...`
   - Tocá **Guardar propiedades del script**.
5. Listo: todos los cobros de QR de MP y lector Point aparecen verificados directamente desde los servidores de Mercado Pago.

---

## Paso 4 (Opcional): Respaldo por mails de Mercado Pago en Gmail

Si los mails de aviso de Mercado Pago te llegan al **mismo Gmail** donde tenés esta planilla de Google Sheets:
1. En Apps Script → **⚙ Configuración del proyecto → Propiedades del script**, agregá:
   - Propiedad: `MP_LEER_GMAIL`
   - Valor: `1`
2. Volvé al editor de código, elegí arriba la función **`autorizarGmailMP`** y tocá **▶ Ejecutar** una sola vez para darle permiso de leer los mails de `mercadopago.com`.
