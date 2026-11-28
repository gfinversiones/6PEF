# Proyectos PEF – App Streamlit

App para consultar y modificar los modelos PEF (archivos Excel) desde el navegador.

- **Selector de proyecto** en la barra lateral: cada `.xlsx` de la carpeta `proyectos/` es un proyecto.
- **INPUTS se completa a mano**: por rubro (Obras, Repavimentación, Operación, Mantenimiento,
  Servicios al Usuario, Administración) se editan Monto, Factor 1 y Factor 2 de cada año.
  También se puede **pegar una columna copiada desde Excel**.
- **Hipótesis** (hoja CONTROL): tarifa, tránsito, plazo, deuda, sistema de amortización,
  sensibilidades, garantías e impuestos.
- **Buscar tarifa objetivo**: calcula la tarifa que lleva VAFF/VAE al valor indicado (como *Buscar objetivo* en Excel).
- **Resultados**: TIR, TIR modificada, VAN, VAFF/VAE, payback, gráficos, composición de ingresos/egresos y controles.
- **Flujo de fondos** anual (en $ o millones de $), con detalle de impuestos y descarga a CSV.
- **Comparar proyectos**: indicadores de todos los proyectos lado a lado.
- **Descargar Excel con los cambios** o **guardarlos en el archivo** del proyecto.

## Cómo calcula

`engine.py` lee las fórmulas del propio Excel y las recalcula en Python (≈6.000 fórmulas en ~15 ms).
No hay lógica reescrita a mano: si modificás una fórmula en el Excel, la app usa la nueva.
Se validó contra los valores guardados por Excel en los 6 proyectos y contra LibreOffice en escenarios modificados.

Funciones soportadas: IF, SUM, AND, OR, NOT, ISNUMBER, ISERROR, IFERROR, PMT, NPV, IRR, MIRR, EDATE,
ROUND, COUNTIF, MATCH, LOOKUP, MAX, MIN, AVERAGE, ABS, YEAR/MONTH/DAY/DATE, TRUE/FALSE.
Si un Excel nuevo usa otra función, la celda queda con su último valor guardado.

## Ejecutar en tu computadora

```bash
pip install -r requirements.txt
streamlit run app.py
```

Se abre en http://localhost:8501.

## Publicar en Streamlit Community Cloud

1. Subí esta carpeta a un repositorio de GitHub (incluida la carpeta `proyectos/`).
2. En https://share.streamlit.io elegí el repo y `app.py` como archivo principal.

Nota: en la nube el disco no es permanente. "Guardar cambios en el archivo" funciona durante la sesión
del servidor; para conservar los cambios, descargá el Excel y subilo al repositorio.

## Agregar proyectos

Copiá el `.xlsx` en `proyectos/` o usá **➕ Agregar proyecto** en la barra lateral.
El archivo debe tener la misma estructura (hojas INPUTS, CONTROL, FLUJO, etc.).
