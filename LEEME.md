# Inventario de Piso · Q. Roo — Guía de instalación

App para que los encargados de Cancún, Chetumal, Cozumel, Playa del Carmen y Valladolid capturen cada viernes los enfriadores en piso (Nuevos, Reparados, En reparación y Chatarra; 1, 2 y 3 puertas, MM y Modelos especiales). Los datos se guardan en una hoja de Google Sheets con historial semanal.

## Paso 1. Base de datos (Google Sheets) — 10 min
1. Crea una hoja de cálculo nueva en Google Drive, por ejemplo "Inventario Piso QRoo".
2. Menú **Extensiones > Apps Script**. Borra lo que aparece y pega el contenido de `Code.gs`.
3. Cambia `TOKEN` por una clave propia (ej. `qroo-piso-2026`), `ADMIN_PIN` por tu PIN y en `APP_URL` pon la dirección de GitHub Pages (paso 3).
4. Guarda (💾). En el menú de funciones elige `hoja` y pulsa **Ejecutar**; acepta los permisos. Se crea la hoja *Historial*.
5. **Implementar > Nueva implementación** > tipo **Aplicación web**:
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
6. Copia la **URL** que termina en `/exec`.

## Paso 2. Configurar la app
Abre `index.html` y edita el bloque CONFIG al inicio del script:
- `API_URL`: la URL `/exec` del paso 1.
- `TOKEN`: la misma clave del paso 1.
- `ADMIN_PIN`: tu PIN para ver el tablero (por defecto 2580).
- `TELEFONOS`: opcional, 10 dígitos de cada encargado para el botón "Recordar" por WhatsApp.
- `FIREBASE` y `VAPID_KEY`: para las notificaciones (ver sección Recordatorios).

## Paso 3. Publicar en GitHub Pages
1. En github.com crea un repositorio **público**, por ejemplo `piso-qroo`.
2. **Add file > Upload files**: sube `index.html`, `manifest.json`, `sw.js`, `icon-192.png`, `icon-512.png` (no subas `Code.gs`).
3. **Settings > Pages** > Source: *Deploy from a branch* > rama `main` / carpeta `/ (root)` > Save.
4. En 1–2 minutos la app queda en `https://TU-USUARIO.github.io/piso-qroo/`.

## Paso 4. Instalar en los teléfonos
Manda el enlace por WhatsApp a cada encargado:
- **Android (Chrome):** abrir el enlace > menú ⋮ > **Instalar app** / *Agregar a pantalla principal*.
- **iPhone (Safari):** botón Compartir > **Agregar a inicio**.

La primera vez cada uno elige su CEDIS y escribe su nombre; la app lo recuerda.

## Cómo funciona cada semana
- La app abre siempre en el viernes más reciente. Al llegar el siguiente viernes cambia sola a la semana nueva y el historial queda guardado.
- Junto a cada renglón muestra la cantidad de la semana pasada, y hay un botón para copiarlas y solo ajustar lo que cambió.
- Si no hay señal, el reporte se guarda en el teléfono y se envía solo al recuperar conexión.
- Si se envía dos veces el mismo viernes, se reemplaza (no se duplica).
- **Vista Admin** (botón arriba a la derecha + PIN): quién envió y quién falta, tabla de la Zona 2 con totales, y botones para copiar cada recuadro y pegarlo en el Excel.
- En Google Sheets, menú **Inventario Piso > Generar reporte de un viernes** arma la hoja *Reporte* con el orden de columnas del archivo original.

## Recordatorios a quien falte (automáticos)
El sistema revisa quién NO ha enviado y solo a esos les avisa. Por defecto: **viernes 1 p.m., viernes 5 p.m. y sábado 9 a.m.** También puedes mandarlo cuando quieras desde la app (Admin › "Enviar recordatorio a los pendientes") o desde el menú *Inventario Piso* de la hoja.

Para activarlo: en Apps Script ejecuta una vez la función `programarRecordatorios` (para cambiar horas, edítalas en esa función). Después configura uno o varios canales:

### A) Notificación de la propia app (recomendado, gratis) — 15 min
1. Entra a https://console.firebase.google.com con tu cuenta de Google › **Agregar proyecto** (ej. `piso-qroo`; Analytics no es necesario).
2. En el proyecto: ícono **</>** (Web) › registra la app › copia los datos de `firebaseConfig` (apiKey, authDomain, projectId, messagingSenderId, appId) y pégalos en `CONFIG.FIREBASE` de `index.html`.
3. ⚙ **Configuración del proyecto › Cloud Messaging › Certificados push web › Generar par de claves**. Copia la clave y pégala en `CONFIG.VAPID_KEY`.
4. ⚙ **Configuración del proyecto › Cuentas de servicio › Generar nueva clave privada**. Se descarga un archivo .json.
5. En Apps Script: ⚙ **Configuración del proyecto › Propiedades del script › Agregar propiedad**: nombre `FCM_CUENTA`, valor = todo el contenido del .json. (Ese archivo es una llave: no lo subas a GitHub ni lo compartas.)
6. Sube el `index.html` actualizado a GitHub.
7. Cada encargado abre la app y pulsa **Activar** en el recuadro 🔔, y acepta el permiso.
   - **Android:** funciona directo.
   - **iPhone:** primero debe instalar la app con *Compartir › Agregar a inicio*, abrirla desde ese ícono y ahí activar (requiere iOS 16.4 o superior).
8. Para probar: en Apps Script ejecuta `probarNotificacion`.

Además, al abrir la app aparece un aviso rojo "Falta enviar el reporte de este viernes" mientras no se haya enviado.

### B) WhatsApp automático (opcional, vía CallMeBot)
Servicio gratuito de terceros; su versión gratuita está pensada para uso personal y no tiene garantía de entrega. Cada encargado lo activa una vez:
1. Guarda en sus contactos el número del bot que indica https://www.callmebot.com/blog/free-api-whatsapp-messages/ (el número puede cambiar; tómalo de ahí).
2. Le envía por WhatsApp: `I allow callmebot to send me messages`
3. Recibe su **APIKEY** y te la pasa.
4. Llena en `Code.gs` el bloque `WHATSAPP` con su teléfono (`+52` + 10 dígitos) y su apikey. Puedes poner el tuyo en `WHATSAPP_ADMIN` para recibir el resumen de quién falta.

Si prefieres WhatsApp oficial con el número de la empresa, se necesita la API de WhatsApp Business de Meta (cobro por mensaje y verificación del negocio).
Siempre tienes el botón **Recordar** (Admin, junto a cada pendiente) que abre tu WhatsApp con el mensaje ya escrito; para eso llena `CONFIG.TELEFONOS`.

### C) Correo (opcional)
Llena `CORREOS` y `CORREO_ADMIN` en `Code.gs`.

Cada envío queda anotado en la hoja *Recordatorios*.

## Actualizar la app
Si cambias `index.html`, súbelo de nuevo a GitHub y cambia `VERSION` en `sw.js` (ej. `piso-v3`) para que los teléfonos tomen la versión nueva.
Si cambias `Code.gs`: **Implementar > Administrar implementaciones > Editar > Nueva versión** (la URL no cambia).
