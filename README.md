# MF PRISMA — Scoring y Cumplimiento · Etapa 3

**Interfaz simplificada:** una sola pantalla, sin menú lateral y sin páginas separadas.

1. Selecciona un archivo `.xlsx` por cada categoría (Scoring Resumen, Cartera, Ahorros, Data Full y PEP relacionados). El sistema comprueba los encabezados y las posiciones de las columnas, aunque cambien los nombres de los archivos, las hojas o el periodo.
2. Si un archivo tiene varias hojas o categorías compatibles, selecciona la fuente y la hoja. **Procesar bases** se habilita cuando hay una asignación válida por categoría. Corrige los archivos incompatibles o retira los duplicados antes de continuar.
3. Revisa el resumen y filtra las coincidencias por tipo, o busca un documento.
4. Pulsa **Descargar Excel**. Las incidencias están en un desplegable opcional.

### Columnas de fecha confirmadas por Hiomara

- **Cartera**: columna **M — Fecha de desembolso** de la hoja validada. Para socios con varios créditos, **máxima fecha válida**.
- **Ahorros**: columna **AE — FECHA ULTIMO MOV.** de la hoja validada. Para socios con varias cuentas, **máxima fecha válida**.
- Los productos de cada socio se conservan al determinar vinculación. La fecha seleccionada no altera la condición de socio activo.
- Fechas sin valor, ilegibles o del año 1900 no se toman como reales.

### Qué genera el Excel

- `Scoring consolidado`: una fila por documento presente en el Scoring original con calificación, listas, fechas, familiaridad, fecha de Cartera y fecha de Ahorros más recientes, y revisión sugerida.
- `Alertas sin Scoring`: personas con una coincidencia PEP/relacionado/u otra lista y sin registro en el Scoring recibido. No se pierden estos casos.
- `Coincidencias`: cada match de lista o familiaridad; conserva los registros y el origen si una persona tiene varias coincidencias.
- `Incidencias`: excepciones sin resolver (documentos, conflictos, productos repetidos, etc.).
- `Fuentes`: metadatos y hashes para trazabilidad.

El Scoring es **leído del archivo original**; la herramienta no recalcula riesgos ni modifica SOFICOP. Una coincidencia PEP no implica automáticamente vigencia PEP ni Régimen Reforzado. `Revisión de Scoring` señala posibles verificaciones, no decisiones aprobadas.

### Ejecutar en Windows

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Abrir `http://localhost:8501`. Después de la instalación inicial, también puedes abrir **`iniciar.bat`** con doble clic. Alternativa sin activar entorno:

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py
```

### Seguridad y límites

Ejecución local en `127.0.0.1`, no se envían los archivos a proveedores externos, el proyecto no incluye bases de socios y la descarga solo se genera por acción del usuario. Usar únicamente equipos corporativos autorizados. No subir bases reales a Streamlit Cloud.

Las reglas de socio activo, vigencia PEP y actualización a Régimen Reforzado deben ser verificadas con Hiomara. Los registros sin Cartera/Ahorros no se etiquetan como formalmente inactivos.

### Pruebas

```powershell
python -m pytest -q tests
```


## Exportación sobre el Scoring original (Etapa 4)

La descarga **MF_PRISMA_Scoring_Original_Enriquecido.xlsx** ahora conserva directamente el Excel de SOFICOP cargado, incluyendo logotipo, estructura, celdas combinadas, colores y todas sus filas originales. Agrega 8 columnas en V:AC, inmediatamente después de la calificación global: **PEP, Fecha inicio, fecha fin, familiaridad, PEP familiar, Cartera (mes), Ahorros (mes), Observaciones**. El mes se toma del nombre del Scoring cuando está incluido (por ejemplo, `Octubre`).

* Cartera: fecha de desembolso máxima por documento.
* Ahorros: fecha del último movimiento máxima por documento.
* Familiaridad: documento del relacionado (DNIREL), tal como el modelo manual.
* PEP familiar: documento del PEP referente (DNI_PEP).
* Si hay varias coincidencias en Data Full, se prioriza PEP y luego fecha de inicio más reciente; se informa que requiere revisión en Observaciones. Esta priorización no determina vigencia PEP.
* Las fechas 01/01/1900, NOAPLICA, #N/D y vacías no se interpretan como fechas válidas.
* Nunca altera la calificación del Scoring original ni confirma formalmente Régimen Reforzado.
* **Requiere el Scoring original** (sin columnas añadidas). No sobrescribe el documento fuente; entrega una descarga nueva.

La navegación sigue siendo de una sola pantalla.

## Mejoras de presentación (Etapa 5)

Las ocho columnas incorporadas al Excel de SOFICOP (V:AC) llevan bordes finos gris oscuro en los encabezados y en **todas las filas de datos**, incluso vacías. Se mantienen los colores originales, las filas y el espacio en blanco entre el encabezado y los registros. Esto se aplica automáticamente al descargar el Scoring enriquecido desde Streamlit.
