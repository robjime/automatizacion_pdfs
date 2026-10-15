# Que se ejecute solo (sin que hagas nada)

El script no puede "despertarse" solo: hay que programarlo en tu ordenador.
Una vez programado, tu flujo es: te llega la designación al Gmail -> a la
siguiente ejecución programada el Excel ya la tiene. No abres nada.

## Requisitos
- Haber hecho una vez CONFIGURAR_GMAIL.md y una ejecución manual para que
  se cree `token.json` (asegúrate de haber puesto la app en "En producción",
  si no, la autorización caduca a los 7 días).
- Tu Excel **cerrado** en el momento de la ejecución (si está abierto,
  Windows lo bloquea; el script lo avisa en el log y lo reintenta la
  próxima vez sin perder nada).
- El ordenador encendido en algún momento: la tarea "al iniciar sesión" recoge
  todo lo que haya llegado mientras estaba apagado.

## Windows
1. Edita `ejecutar_automatico.bat`: cambia la ruta del Excel por la tuya.
2. Prueba a mano: doble clic en el .bat y revisa `log_designaciones.log`.
3. Abre el Símbolo del sistema y programa (ajusta la ruta del .bat):

   **Al iniciar sesión (la importante, cubre que el PC esté apagado días):**
   ```
   schtasks /Create /SC ONLOGON /DELAY 0002:00 /TN "Designaciones arbitro (inicio)" /TR "C:\ruta\ejecutar_automatico.bat"
   ```
   El retraso de 2 minutos deja que Windows conecte a internet antes de que
   el script consulte Gmail.

   **Opcional, si a veces dejas el PC encendido días seguidos:** además, cada día a las 21:00:
   ```
   schtasks /Create /SC DAILY /ST 21:00 /TN "Designaciones arbitro" /TR "C:\ruta\ejecutar_automatico.bat"
   ```
   Si `python` no se encuentra desde la tarea, pon en el .bat la ruta completa
   del ejecutable (la ves con `where python`).

## Avisos en pantalla
Si algo falla en una ejecución automática (Excel abierto, autorización de
Gmail caducada, error inesperado), aparece un aviso en Windows. Para que sea
una notificación en la esquina inferior derecha instala una vez:
```
pip install plyer
```
Sin `plyer`, el aviso sale como una ventana normal que hay que cerrar. Pruébalo
con este comando (debería aparecer el aviso):
```
python -c "import utilidades; utilidades.activar_avisos(); utilidades.avisar('Prueba de aviso')"
```
Si no ves nada, revisa que el "Asistente de concentración / No molestar" de
Windows no esté silenciando las notificaciones.

## Cómo comprobar que funciona
Abre `log_designaciones.log`: cada línea lleva fecha y hora, con entradas como
`[DESCARGADO]`, `[OK] ... -> fila N` o `[YA REGISTRADO]`. El archivo rota solo:
al llegar a 5 MB se guarda como `.log.1` y se conservan 3 antiguos, así que
no hay que hacerle mantenimiento. `errores_arranque.txt` solo recoge fallos
que ocurran antes de que arranque el registro (por ejemplo, una librería sin
instalar); lo normal es que esté vacío o no exista.

## Seguridad de tus datos
Con `--in-place` el script guarda antes una copia `partidos_arbitrados_backup.xlsx`
(se sobrescribe en cada ejecución con cambios), por si algo saliera mal.
Revisa el Excel las primeras semanas para confirmar que la categoría y el
tipo de árbitro se detectan bien en todos tus partidos.
