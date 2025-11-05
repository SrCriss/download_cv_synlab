# download-cv-synlab

Este repositorio contiene un script (`download_cv.py`) que automatiza la descarga de PDFs desde el portal de resultados de Synlab.

## Requisitos
- Python 3.10+ (recomendado 3.11)
- Windows PowerShell (o cualquier terminal)

## Instalar dependencias (PowerShell)
```pwsh
python -m venv .venv #CREACION DEL ENTORNO VIRTUAL

.\.venv\Scripts\Activate.ps1 #ACTIVACION DEL ENTORNO VIRTUAL

pip install -r requirements.txt #INSTALAR DEPENDECIAS DESCRITAS EN EL ARCHIVO DE requeriments.txt

# Instalar navegadores para Playwright
python -m playwright install
```

Si tienes problemas con permisos en PowerShell, ejecuta `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`.

## Uso
1. Abrir PowerShell en la carpeta del proyecto.
2. Activar el entorno virtual (ver arriba).
3. Ejecutar:
```pwsh
python download_cv.py
```

## Notas
- Asegúrate de cerrar el archivo Excel antes de ejecutar el script (Windows bloquea archivos abiertos).
- Revisa y actualiza las constantes en `download_cv.py` como `RUTA_EXCEL`, `RUTA_DESCARGAS`, `USUARIO`, `PASSWORD` si es necesario.

## Problemas comunes
- `PermissionError` al guardar Excel: cerrar el archivo en Excel.
- Playwright no detecta descargas: verifica `accept_downloads=True` en el contexto.
