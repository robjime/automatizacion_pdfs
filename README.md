# Designaciones arbitro

Automatiza el registro de mis designaciones arbitrales en un Excel: descarga desde
Gmail los PDFs de designación, extrae los datos y añade la fila en el mes
correspondiente, sin duplicar partidos ya registrados.

## Cómo funciona
1. `descargar_designaciones_gmail.py` busca en Gmail los correos de designación,
   descarta los PDFs provisionales (con árbitros aún sin asignar) y descarga el resto.
2. `actualizar_excel_arbitro.py` extrae fecha, rol, categoría, equipos y pagos de
   cada PDF y los inserta en el Excel, dentro del bloque de mes correcto.
3. `ejecutar_automatico.ejemplo.bat` + el Programador de tareas de Windows lo
   ejecutan al iniciar sesión, sin intervención manual.

## Configuración
Los datos personales (remitente de los correos, nombres de categorías, etc.) no
están en el código: se leen de `config.json`, que **no** se sube al repositorio.
Copia `config.ejemplo.json` como `config.json` y edítalo con tus valores.

Hace falta además un `credentials.json` de la API de Gmail (acceso de solo
lectura), que tampoco está incluido.

## Uso
```
pip install pdfplumber openpyxl google-api-python-client google-auth-oauthlib plyer
python descargar_designaciones_gmail.py --carpeta "Designaciones" --excel "tu_excel.xlsx"
```

## Notas
- Pensado para mi propio formato de Excel (bloques `TEMPORADA XX/YY` -> mes ->
  filas -> subtotal); si tu hoja tiene otra estructura, ajusta las constantes
  al principio de `actualizar_excel_arbitro.py`.
- `credentials.json`, `token.json`, `config.json`, el Excel, los PDFs y los logs
  son datos personales y no están en este repositorio (ver `.gitignore`).
