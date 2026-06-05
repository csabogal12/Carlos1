# Alimentador de la hoja "Plan_Real"

Programa con interfaz gráfica para **agregar registros a la hoja `Plan_Real`**
del archivo Excel (ej. `AC_Tenaris_5.56MWP...xlsx`) de forma fácil, sin tener
que rellenar a mano las ~362 columnas diarias.

## ¿Qué resuelve?

La hoja `Plan_Real` tiene una columna por cada día (del 18/02/2026 al
14/02/2027). Cargar un recurso/actividad a mano implica escribir la misma
cantidad en decenas o cientos de celdas. Este programa lo hace por usted:

- Usted llena el formulario con los datos del recurso (FRENTE, Actividad,
  Naturaleza, Proveedor, Valor unitario, fechas, etc.).
- Indica una **Fecha INICIO**, una **Fecha FIN** y una **Cantidad por día**.
- El programa **rellena solo** todas las columnas de días del rango y calcula:
  - **Cantidad Total** = suma de las cantidades diarias.
  - **Costo Total** = Valor unitario × Cantidad Total.
- Agrega el registro como **una fila nueva al final** de los datos.
- Crea una **copia de seguridad** (`..._backup_AAAAMMDD_HHMMSS.xlsx`) antes de
  guardar.

## Requisitos

- **Python 3.8 o superior** (Tkinter viene incluido con Python en Windows y
  macOS). En Linux puede requerir `sudo apt install python3-tk`.
- La librería **openpyxl**:

```
pip install openpyxl
```

## Cómo ejecutarlo

```
python alimentar_plan_real.py
```

1. Pulse **"Abrir Excel..."** y seleccione el archivo.
   *(El archivo es grande, la carga puede tardar unos segundos.)*
2. Complete los campos del formulario. Los campos con valores conocidos
   (FRENTE, Capítulo, Actividad, Naturaleza, Proveedor, UM...) aparecen como
   listas desplegables ya cargadas con lo que existe en la hoja; puede elegir
   uno o escribir uno nuevo.
3. Escriba las fechas en formato **dd/mm/aaaa**.
4. En la sección **"RELLENO DE DÍAS"**:
   - Escriba la Fecha INICIO y la Fecha FIN del relleno, **o**
   - Pulse el botón *"Usar 'Fecha Inicio' y 'Fecha Corte' para el relleno"*
     para copiarlas automáticamente desde los campos de arriba.
   - Indique la **Cantidad por día** (por defecto `1`).
5. Pulse **"Agregar registro y guardar"**. Confirme el resumen.

## Estructura de la hoja `Plan_Real` (referencia)

| Columnas | Contenido |
|----------|-----------|
| 1–22 | Metadatos (FRENTE, Capítulo, F6, Actividad, Clase de coste, Naturaleza, Descr. Naturaleza, Descrip. clases coste, Texto breve, UM, Valor unit, Servicio/F6 Suministrador, Proveedor, Duración, Fecha Ingreso/Retiro/Inicio/Corte, Cant_Total, Cantidad_Consumo, Columna1) |
| 23–384 | Una columna por día (18/02/2026 → 14/02/2027) |
| 385 | Cantidad Total |
| 386 | Costo Total |

- **Fila 1**: fechas reales por columna.
- **Fila 2**: "Fecha CORTE" global.
- **Fila 4**: encabezados.
- **Fila 5 en adelante**: datos.

## Notas importantes

- `openpyxl` **reescribe todo el libro** al guardar. Las fórmulas se conservan,
  pero algunos elementos avanzados (gráficos, tablas dinámicas) podrían
  perderse. Por eso el programa **siempre crea una copia `.bak`** antes de
  guardar. Si el archivo original es crítico, trabaje sobre una copia.
- Si una fecha del rango no existe en el calendario de la hoja, esos días se
  omiten; el programa avisa si el rango no coincide con ninguna columna.
- Las fechas se guardan como fechas reales de Excel; los números aceptan punto
  o coma como separador decimal.
