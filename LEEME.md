# Automatizar el Excel de designaciones arbitrales

## Qué hace
Lee un PDF de "Designación de Árbitro" (o una carpeta con varios) y añade
automáticamente la fila correspondiente en tu Excel, dentro del bloque del
mes correcto, actualizando el subtotal de ese mes con una fórmula.

## Instalación (una sola vez)
```
pip install pdfplumber openpyxl plyer
```
`utilidades.py` debe estar en la misma carpeta que los scripts.

## Uso

Un solo PDF:
```
python actualizar_excel_arbitro.py --pdf "designacion.pdf" --excel "partidos_arbitrados.xlsx"
```

Toda una carpeta de PDFs (por ejemplo, donde descargas los adjuntos de Gmail):
```
python actualizar_excel_arbitro.py --carpeta "C:/Designaciones" --excel "partidos_arbitrados.xlsx"
```

Por defecto crea `partidos_arbitrados_actualizado.xlsx` (no toca tu original).
Cuando confíes en el resultado, añade `--in-place` para que escriba directamente
sobre tu Excel real:
```
python actualizar_excel_arbitro.py --carpeta "C:/Designaciones" --excel "partidos_arbitrados.xlsx" --in-place
```

## Flujo de trabajo recomendado
1. Cuando te llegue una designación a Gmail, descarga el PDF adjunto a una
   carpeta fija (por ejemplo "Designaciones").
2. De vez en cuando (o con un doble clic si te haces un `.bat`/acceso directo),
   ejecuta el script apuntando a esa carpeta.
3. Revisa el Excel actualizado y, si todo está bien, mueve los PDFs ya
   procesados a una subcarpeta "Procesados" para no repetirlos.

## Qué detecta de cada PDF
- Fecha y hora del partido
- Tipo de árbitro (Principal / Asistente / Cuarto árbitro), según el rol que indique el PDF
- Categoría (ordinal + nivel, ej. "2º Juveniles")
- Equipos ("Equipo A - Equipo B")
- Derechos arbitrales + dietas → columna "Pago por Partido"
- Desplazamientos → columna "Pago por desplazamiento"
- Total
- La columna "Pagado" se deja en blanco (la rellenas tú cuando cobres)

## Designaciones provisionales (árbitros asistentes "PENDIENTE DESIGNACIÓN")
Cuando la Federación aún no ha asignado a los árbitros asistentes, el PDF
inicial los muestra como "PENDIENTE DESIGNACIÓN" y llega después uno
definitivo con los nombres, con otro número de designación. El script nunca
guarda esos PDFs provisionales (ni los procesa), y si alguno ya estaba
guardado de una ejecución anterior, lo borra de la carpeta la siguiente vez
que se ejecuta. Solo se queda el definitivo.

## Protección contra duplicados
Antes de insertar, el script busca en todo el Excel una fila con la misma
fecha y el mismo partido. Ignora tildes, mayúsculas, puntos y el separador
entre equipos ("A - B" = "A y B"), y funciona tanto si tus fechas son fechas
reales de Excel como texto. Si ya existe (la haya metido el script o tú a
mano), la omite y lo deja en el log como `[YA REGISTRADO]`. Esto cubre que
te reenvíen el mismo correo, que lleguen dos PDFs de la misma designación o
que ejecutes el script dos veces.
Límite: si la Federación **cambia** una designación (otra fecha u otros
equipos), el script la ve como una nueva y añadiría una segunda fila; en ese
caso hay que borrar a mano la antigua.

## Limitaciones a tener en cuenta
- Asume que tu Excel real tiene las mismas 8 columnas (A-H) y la misma
  estructura de bloques "TEMPORADA XX/YY" → MES → filas → subtotal que me
  mostraste. Si tu archivo real difiere, ajusta las constantes al principio
  del script (sección "CONFIGURACION").
- Si la temporada aún no tiene su cabecera "TEMPORADA XX/YY" creada en el
  Excel (por ejemplo, el primer partido de una temporada nueva), el script
  te lo avisará: crea esa cabecera una vez a mano y vuelve a ejecutar.
- Las filas nuevas se añaden al final del bloque del mes, no se reordenan
  por fecha si procesas designaciones fuera de orden cronológico.
- La categoría se toma completa del PDF y se simplifica solo si empieza por
  ordinal ("2ª División Provincial de Juveniles" -> "2º Juveniles"). Las demás
  ("División de Honor", "Liga Nacional") se copian tal cual. Como tu hoja mezcla
  formas ("Aficionado"/"Juvenil"/"Juveniles"), puedes fijar la tuya en la tabla
  `CATEGORIAS_ALIAS` al principio de `actualizar_excel_arbitro.py`.
- Nombres de equipo con " y" dentro ("C. y D. Leonesa") se detectan; si algún
  nombre es ambiguo, el script avisa en el log para que revises esa fila.