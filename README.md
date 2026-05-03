# DPT EDITOR

## DESCRIPCIÓN DEL PROYECTO

Este proyecto automatiza la actualización de archivos DPT en Excel. El script no solo actualiza la versión del formato y las competencias, sino que también corrige errores humanos al definir el tipo de rol del cargo.

Durante el proceso, el script:

- Copia la estructura y las hojas necesarias desde el archivo maestro de formato
- Actualiza la hoja de descripción con la versión esperada
- Detecta el rol del cargo a partir del texto del puesto
- Reemplaza el valor del cargo y el tipo de rol cuando corresponde
- Ajusta la visibilidad de las hojas de competencias según el rol detectado
- Registra el resultado en un log csv transaccional

## ESTRUCTURA DEL PROYECTO

- `main.py`: script principal de procesamiento
- `requirements.txt`: dependencias de Python
- `DPT a modificar/`: carpeta de entrada con los archivos a procesar
- `Nuevos DPT/`: carpeta de salida con los archivos generados
- `log_transaccional_dpt.csv`: log de ejecución

## INSTALACIÓN

### 1. REQUISITOS PREVIOS

- Windows
- Python instalado
- Microsoft Excel instalado
- Permisos para abrir y guardar archivos de Excel desde Python

### 2. CREAR UN ENTORNO VIRTUAL

Desde la raíz del proyecto:

```powershell
python -m venv .venv
.venv\Scripts\activate
```

### 3. INSTALAR DEPENDENCIAS

Con el entorno virtual activado:

```powershell
python -m pip install -r requirements.txt
```

En este proyecto se utiliza `pywin32` para automatizar Excel mediante COM.

### 4. EJECUTAR EL SCRIPT

```powershell
python main.py
```

## CÓMO FUNCIONA LA BÚSQUEDA Y REEMPLAZO

El script toma como referencia el valor del cargo ubicado en la hoja `DESCRIPCION`, celda `C6`.

1. Lee el cargo original.
2. Lo normaliza a mayúsculas para mejorar la comparación.
3. Busca coincidencias contra el diccionario `ROLE_KEYWORDS`.
4. Evalúa los roles en el orden definido por `ROLE_PRIORITY`.
5. Si encuentra un rol, reemplaza el valor de `C9` con ese tipo de rol.
6. Copia y ajusta las hojas relacionadas con competencias para dejar el archivo listo.

La lógica de búsqueda no hace una sustitución textual simple, sino una detección por palabras clave y patrones para reconocer variantes del cargo.

## ACLARACIONES IMPORTANTES

1. Si se quieren agregar cargos, editar el diccionario `ROLE_KEYWORDS` y tener en cuenta la prioridad de los roles en la lista `ROLE_PRIORITY`.

2. Antes de ejecutar se recomienda cerrar Excel y cerrar todo proceso relacionado con él en el PC. Pueden volver a iniciarlos luego de terminada la ejecución.

3. Revisar en el log csv los cargos de jefes, ya que actualmente muchos el script los clasifica como `TÁCTICO`, pero pueden haber ocultos en ellos algunos jefes `LIDER TÁCTICO` y otros `OPERATIVO`. Caso similar con los coordinadores, donde todos son `TÁCTICO` pero pueden haber ocultos algunos que deban ser `OPERATIVO`. Caso igual de los cargos `SUPERVISOR`.

## SALIDA Y LOG

Al finalizar la ejecución, el script genera:

- Los archivos procesados dentro de `Nuevos DPT/`
- El archivo `log_transaccional_dpt.csv` con el detalle de cada procesamiento

## NOTAS TÉCNICAS

- El proyecto trabaja con archivos de Excel mediante automatización COM.
- Se incluyen reintentos ante errores temporales de comunicación con Excel.
- El archivo maestro de formato se detecta automáticamente buscando `Formato DPT V3*.xlsx`, `Formato DPT V3*.xlsm` o `Formato DPT V3*.xls` en la raíz del proyecto.
