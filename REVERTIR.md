# Revertir la automatización

Si en algún momento quieres volver a apuntar los partidos a mano, o simplemente
parar esto, aquí tienes los pasos, en orden inverso a como se montó. No hace
falta hacerlos todos: puedes quedarte a medias (por ejemplo, solo desactivar
la tarea programada y seguir usando los scripts a mano cuando te llegue una
designación).

## 1. Quitar la ejecución automática (la tarea programada)

Abre el Símbolo del sistema **como administrador** (igual que cuando la
creaste) y ejecuta:
```
schtasks /Delete /TN "Designaciones arbitro" /F
```
Con esto el ordenador deja de tocar el Excel solo. A partir de aquí, aunque
no hagas nada más, ya no se ejecuta nada automáticamente.

Alternativa sin consola: abre el **Programador de tareas**, busca
"Designaciones arbitro" en la lista, clic derecho → **Eliminar** (o
**Deshabilitar**, si prefieres poder reactivarla más adelante sin tener que
volver a crearla).

## 2. Revocar el acceso a Gmail

Aunque borres los archivos, el permiso de solo lectura sigue activo en tu
cuenta de Google hasta que lo quites tú:
1. Ve a https://myaccount.google.com/permissions
2. Busca la app que creaste (el nombre que le pusiste en el paso de
   configuración, ej. "Designaciones arbitro").
3. Quítale el acceso.

Esto invalida `token.json` inmediatamente; si vuelves a ejecutar el script
después de esto, te pedirá autorizar de nuevo desde cero.

## 3. (Opcional) Borrar el proyecto de Google Cloud

Si no vas a volver a usar esto y quieres dejarlo completamente limpio:
1. https://console.cloud.google.com
2. Selector de proyectos → busca "Designaciones arbitro" (o el nombre que le
   diste) → icono de papelera / **Eliminar proyecto**.

Esto no es obligatorio: un proyecto de Google Cloud sin usar no cuesta nada
ni supone ningún riesgo si ya le quitaste el acceso en el paso 2.

## 4. Borrar los archivos locales

En `C:\Users\rober\Proyectos\Arbitraje` puedes borrar:
- `token.json` y `credentials.json` (dan acceso a tu Gmail; bórralos siempre
  si dejas de usar esto, aunque conserves el resto)
- `descargar_designaciones_gmail.py`, `actualizar_excel_arbitro.py`,
  `utilidades.py`, `ejecutar_automatico.bat`
- `gmail_procesados.json` (el registro de qué correos ya se revisaron)
- `log_designaciones.log` (y sus copias `.log.1`, `.log.2`... si las hay)
- La carpeta `Designaciones` con los PDFs, si ya no los necesitas

Tu Excel **no se toca** en ningún momento de este proceso: sigue en OneDrive
con todos los partidos que se hayan añadido hasta la fecha, tal como están.

## 5. (Opcional) Desactivar OneDrive

Solo si activaste OneDrive expresamente para esto y no lo quieres usar para
nada más:
1. Icono de OneDrive en la barra de tareas (flecha hacia arriba, junto al
   reloj) → engranaje → **Cerrar sesión**.
2. Tu Excel seguirá existiendo en la web de Microsoft 365 exactamente igual
   que antes; solo se deja de sincronizar una copia en este PC.

## Volver a activarlo más adelante

Si algún día quieres retomarlo, no hace falta rehacer todo desde cero:
- Si solo borraste `token.json`, con volver a ejecutar
  `python descargar_designaciones_gmail.py --carpeta "Designaciones"` una vez
  (sin `--auto`) te vuelve a pedir autorización y sigue funcionando igual.
- Si borraste también `credentials.json` o el proyecto de Google Cloud, toca
  repetir `CONFIGURAR_GMAIL.md` desde el principio.
- Para la tarea programada, repite el comando `schtasks /Create` de
  `AUTOMATIZAR.md`.
