# Configurar el acceso a Gmail (una sola vez)

El script necesita permiso para **leer** tu Gmail. Lo das creando una
"app" propia en Google Cloud (gratis, solo para ti). Los nombres de los menús
de Google cambian de vez en cuando, pero los pasos son estos:

## 1. Crear un proyecto
1. Entra en https://console.cloud.google.com con la cuenta de Gmail donde te llegan las designaciones.
2. Arriba, selector de proyectos → **Proyecto nuevo** → nómbralo "Designaciones arbitro" → Crear.

## 2. Activar la API de Gmail
1. Menú → **APIs y servicios** → **Biblioteca**.
2. Busca **Gmail API** → **Habilitar**.

## 3. Pantalla de consentimiento
1. **APIs y servicios** → **Pantalla de consentimiento de OAuth** (o "Google Auth Platform").
2. Tipo de usuario: **Externo**. Rellena nombre de la app y tu email.
3. En **Usuarios de prueba**, añade tu propio correo de Gmail.
4. Publica la app en **"En producción"** (recomendado: si la dejas en modo
   "Pruebas", la autorización caduca a los 7 días y tendrías que reautorizar
   cada semana). Si el botón **"Publicar app"** sale deshabilitado y dice que
   falta información obligatoria:
   - Ve a la pestaña **Información de la marca** y rellena **Nombre de la
     aplicación** y **Correo de asistencia al usuario**.
   - En **Dominio de la app**, pon una URL en **Página principal** y otra en
     **Política de Privacidad**. No hace falta que sea una web real: al ser
     una app sin verificar y de uso personal, vale con un dominio de
     formato válido como `https://example.com` y `https://example.com/privacidad`
     (`example.com` es un dominio reservado para pruebas, no pasa nada por
     usarlo aquí).
   - Guarda, vuelve a la pestaña **Público** y pulsa **Publicar app**.
   - Verás el aviso de "app no verificada": es normal y seguirá saliendo en
     cada autorización nueva, no afecta al funcionamiento del script.

## 4. Crear las credenciales
1. **Credenciales** → **Crear credenciales** → **ID de cliente de OAuth**.
2. Tipo de aplicación: **App de escritorio**.
3. **Descargar JSON**, renómbralo a `credentials.json` y ponlo en la
   **misma carpeta que los scripts**.

## 5. Primera ejecución
```
pip install google-api-python-client google-auth-oauthlib pdfplumber openpyxl plyer
python descargar_designaciones_gmail.py --carpeta "Designaciones"
```
Se abrirá el navegador: elige tu cuenta y acepta el permiso de **solo
lectura**. Se creará `token.json` y ya no volverá a preguntarte.

## 6. Uso habitual
```
python descargar_designaciones_gmail.py --carpeta "Designaciones" --excel "partidos_arbitrados.xlsx"
```
Descarga solo las designaciones nuevas y las añade al Excel (revisa primero
la copia `*_actualizado.xlsx`; cuando confíes, añade `--in-place`).

## Búsqueda
Ya viene configurada para los correos de `noreply@novanet.es` con asunto
"Aviso desde el Comité de Árbitros" y PDF adjunto, de los últimos 30 días
(los ya revisados no se repiten). Solo se guardan PDFs cuyo contenido sea una
designación arbitral. Para programar la ejecución automática, mira AUTOMATIZAR.md.

## Seguridad (importante)
- `credentials.json` y `token.json` dan acceso de lectura a tu correo.
  **No los compartas ni los subas a GitHub**. Si versionas esta carpeta con
  git, crea un `.gitignore` con:
  ```
  credentials.json
  token.json
  gmail_procesados.json
  ```
- El permiso es solo lectura (`gmail.readonly`): el script no puede enviar,
  borrar ni modificar correos.
- Para revocar el acceso: https://myaccount.google.com/permissions