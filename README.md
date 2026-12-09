# WACC Agent corregido 2.1

1. Descomprime la carpeta.
2. Haz doble clic en `INSTALAR_Y_EJECUTAR.bat`.
3. En usos posteriores, ejecuta `EJECUTAR.bat`.

No requiere activar PowerShell ni cambiar ExecutionPolicy.

## Ejecutar en otro equipo Windows

Comparte la carpeta del proyecto sin incluir `.venv` y descomprímela en el otro equipo. Se necesita Python 3.12 disponible mediante el lanzador `py`; después, ejecuta `INSTALAR_Y_EJECUTAR.bat`. La aplicación resuelve sus recursos desde la carpeta del proyecto, no desde una ruta personal fija. Para actualizar las visuales de Word se requiere además Microsoft Excel y Word de escritorio.

La detección de hojas admite cualquier sufijo tras `WACC`, `Peers analysis` y `Peers analysis (VALORES)`. La actualización visual requiere Windows con Excel y Word de escritorio.

Las tablas basadas en rangos se insertan como EMF para conservar nitidez y dimensiones de Word. La captura de la tasa libre de riesgo destaca el tercer valor visible, y las cifras del coste de la deuda se actualizan desde el Excel.

La cabecera muestra el tiempo total de respuesta al generar el informe.

Guarda un logo aprobado como `assets/pwc_logo.png`.
