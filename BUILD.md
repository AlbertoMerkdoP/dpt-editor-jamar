Empaquetado del proyecto (Windows)

1) Preparación
- Coloca las carpetas `DPT a modificar` y `Nuevos DPT` en el mismo directorio donde estará el ejecutable.
- Asegúrate de tener Python 3.8+ instalado y accesible como `python`.

2) Crear ejecutable (automático)
Desde la raíz del proyecto, ejecutar en PowerShell:

```powershell
.\build.ps1
```

Esto creará un entorno virtual `.venv`, instalará dependencias y generará `dist\main.exe`.

3) Opciones manuales
- Instalar deps sin usar el script:

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install -r requirements.txt pyinstaller
.venv\Scripts\python.exe -m PyInstaller --onefile --noconfirm --console main.py
```

- Si tu aplicación necesita incluir archivos adicionales (templates, recursos), añade `--add-data "ruta;dest"` a PyInstaller.

4) Uso por el usuario final
- Entregar la carpeta `dist` con `main.exe`.
- El usuario debe colocar `DPT a modificar` y `Nuevos DPT` junto al `main.exe`.
- Al ejecutar `main.exe` se generará/actualizará `log_transaccional_dpt.csv` en el mismo directorio y se crearán archivos en `Nuevos DPT`.

Nota sobre la ventana de consola
- Si ejecutas `main.exe` por doble clic, el programa pausará al finalizar y mostrará "Presiona Enter para salir...". Esto evita que la ventana se cierre inmediatamente.
- Puedes forzar la pausa estableciendo la variable de entorno `DPT_EDITOR_PAUSE=1` antes de ejecutar el binario.

5) Notas
- Si al ejecutar el `.exe` se producen errores relacionados con imports ocultos, compilar con `--hidden-import modulename`.
- Para empaquetar dependencias de datos, usar `--add-data`.
- Probar siempre en un equipo limpio o VM para validar la distribución.
