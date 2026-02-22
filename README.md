# App Compartible Tiendas

Este paquete sirve para enviar a otra persona y ejecutar los actualizadores de:

- Sony
- Specialized
- Casa Ideas
- Decathlon

Incluye:

- App principal con selector de sistema (Windows/macOS)
- Botones de descarga de herramientas oficiales (Python + Chrome)
- Botones para ejecutar cada tienda o todas

## Estructura

- `app_tiendas_compartible.py` -> app principal
- `start_windows.bat` -> arranque en Windows (instala dependencias y abre app)
- `start_mac.command` -> arranque en macOS (instala dependencias y abre app)
- `requirements.txt` -> librerias Python
- `tiendas/` -> scripts de cada tienda

## Uso para el destinatario

### Windows

1. Descomprimir el paquete.
2. Doble clic en `start_windows.bat`.
3. Esperar instalación inicial.
4. En la app: elegir botones de tienda.

### macOS

1. Descomprimir el paquete.
2. Dar permiso de ejecución a `start_mac.command`.
3. Ejecutar `start_mac.command`.
4. En la app: elegir botones de tienda.

## Notas

//MORE INFO IN FILE EXPLICACION_COMPLETA_PROYECTO.txt//

- Requisito para el usuario: tener Python y Chrome (no requiere VSCode ni Git).
- La primera ejecución puede tardar porque instala dependencias y Chromium (Playwright).
- Casa Ideas usa Playwright, por eso se instala Chromium automáticamente.
- Los Excels se guardan dentro de cada subcarpeta en `tiendas/`.
