# Inventario de Insumos con Flet

Aplicacion de escritorio para registrar entradas y salidas de insumos usando un archivo Excel como base de trazabilidad.

## Funcionalidades
- Carga o crea un archivo Excel.
- Registra movimientos de tipo `Entrada` y `Salida`.
- Valida stock antes de permitir salidas.
- Calcula stock actual por `insumo + unidad`.
- Muestra historial reciente de movimientos.

## Estructura del Excel
El archivo mantiene dos hojas:
- `Movimientos`: historial completo.
- `Stock`: resumen calculado automaticamente.

## Requisitos
- Python 3.10+
- Dependencias de `requirements.txt`

## Ejecucion local
```bash
cd inventario_web
python -m venv .venv
.venv\\Scripts\\activate
pip install -r requirements.txt
python app.py
```

## Uso rapido
1. En la caja "Ruta del archivo Excel" pega la ruta de tu kardex.
2. Clic en `Cargar / Crear`.
3. Registra movimientos con `Guardar movimiento`.
4. Revisa stock e historial en la parte inferior.

## Nota sobre rutas de red
Si usas una ruta UNC como `\\servidor\carpeta\archivo.xlsx`, asegurate de tener permisos de lectura y escritura.
