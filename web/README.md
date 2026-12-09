# Tablero web (React + FastAPI)

Interfaz nueva del tablero de seguimiento BIM. Requiere Python y Node.js. La app Streamlit (`Aplicacion_Jefatura/app.py`) sigue funcionando igual.

## Usar

Desde PowerShell, en la carpeta del proyecto:

```powershell
py -m pip install -r web/requirements.txt   # solo la primera vez
.\web\iniciar.ps1
```

Se abre http://127.0.0.1:8000. Se detiene con Ctrl+C.

Si PowerShell bloquea el script: `powershell -ExecutionPolicy Bypass -File web\iniciar.ps1`

## De dónde salen los números

- `core.py` carga las funciones de cálculo desde `app.py`; no hay fórmulas copiadas.
- Parte de la preparación de datos, la vista BIM, las exportaciones y el visor IFC está mezclada con los widgets en `app.py`, así que se repite en `core.py`. Si cambias esas partes, actualiza ambos.
- Después de cambiar `app.py` o `logic/`, reinicia el servidor y ejecuta `py web/test_paridad.py`. Compara las tarjetas KPI y la tabla de partidas entre las dos aplicaciones (no compara la vista BIM, las exportaciones ni el visor).

## Cambiar el diseño

Los archivos están en `frontend/src`. Para ver cambios al instante, deja el servidor corriendo y en otra terminal ejecuta `npm run dev` dentro de `web/frontend`. Para dejarlos en la versión final: `npm run build`.

## Visor 3D

Usa el motor Fragments de That Open Company. La primera vez convierte cada IFC a `web/cache/*.frag` (requiere Node.js y tarda unos minutos); después carga en segundos. Si un IFC cambia, se reconvierte solo.

## Problema conocido

En Sanitario, vista semanal, una opción "Sin ITEM" no tiene valores en el Excel. La app Streamlit se cae al elegirla; la web muestra un aviso.
