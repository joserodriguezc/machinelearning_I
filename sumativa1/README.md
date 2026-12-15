# Sumativa 1 — Fase 1: definición analítica y tipo de aprendizaje

**MCDI504 Machine Learning I · Grupo 10 · Docente: David Ruete · Entrega: 17-12-2026**

## Objetivo

Definir el problema analítico del proyecto con el conjunto AI4I 2020, clasificar el tipo de aprendizaje, relacionarlo con el proceso KDD y dejar declarado el código base del flujo. **Esta fase no entrena modelos.**

**Pregunta analítica:** ¿en qué medida las condiciones de operación de un proceso (tipo de producto, temperaturas, velocidad de rotación, torque y desgaste de la herramienta) permiten anticipar si ese proceso terminará en una falla de la máquina?

**Decisión:** aprendizaje **supervisado de clasificación binaria desbalanceada** de `Machine failure` (339 fallas en 10.000 procesos, 3,39 %).

## Entregables

| Archivo | Contenido |
|---|---|
| [`informe/MCDI504_S1_1_GRUPO10.pdf`](informe/MCDI504_S1_1_GRUPO10.pdf) | Informe (apartados I–XI) sobre la plantilla institucional; también en `.docx` |
| [`notebooks/F1_Definicion.ipynb`](notebooks/F1_Definicion.ipynb) | Notebook ejecutado: 11 secciones, 26 tablas, 11 figuras y 36 comprobaciones automáticas |

El notebook se nombró sin tilde (`F1_Definicion`) por la convención de nombres de archivo del repositorio.

## Estructura

```text
sumativa1/
├── docs/              # plantilla, instrucciones y apuntes del curso (material docente)
├── data/raw/          # ai4i2020.csv congelado, variables.csv, metadata.json, procedencia.json (SHA-256)
├── data/processed/    # tablas del notebook (tabla_<sección>_<n>.csv) y resumen_ejecucion.json
├── figuras/           # figuras del notebook (fig_<sección>_<n>.png)
├── notebooks/         # F1_Definicion.ipynb
├── scripts/
│   ├── obtener_datos.py     # descarga con ucimlrepo y verificación de la copia congelada
│   └── generar_informe.py   # informe DOCX/PDF a partir de las tablas y figuras del notebook
└── informe/           # MCDI504_S1_1_GRUPO10.docx y .pdf
```

## Cómo reproducir

Desde la raíz del repositorio:

```bash
uv sync --frozen
uv run jupyter nbconvert --to notebook --execute --inplace sumativa1/notebooks/F1_Definicion.ipynb
uv run python sumativa1/scripts/generar_informe.py --pdf
```

1. El notebook verifica la huella SHA-256 de `data/raw/ai4i2020.csv`. Si la copia no existe, la descarga con `ucimlrepo`.
2. El notebook exporta sus tablas y figuras y escribe `resumen_ejecucion.json`. Se detiene si alguna cifra citada en el informe deja de coincidir con los datos.
3. El script del informe comprueba de nuevo esas cifras, construye el DOCX y, con `--pdf`, usa Microsoft Word (Windows) para actualizar el índice y exportar el PDF.

## Decisiones clave

| Id | Decisión | Evidencia |
|---|---|---|
| D3 · D6 | `Machine failure` es el objetivo y el problema es de clasificación supervisada binaria | Etiqueta binaria observada en los 10.000 procesos; no hay acciones ni recompensas |
| D4 | TWF, HDF, PWF, OSF y RNF se excluyen de los predictores (fuga) y se usan solo para interpretar | Las reglas físicas de la ficha UCI reproducen el 100 % de HDF, PWF y OSF |
| D5 | `UID` y `Product ID` se excluyen | Son identificadores sin valor predictivo generalizable |
| D7 | Se descartan el enfoque no supervisado, el refuerzo y la regresión de vida útil remanente | Solo el 21,2 % de las fallas son atípicas; no hay entorno; no hay identificador de máquina ni etiqueta de vida útil |
| D8 | Partición estratificada 80/20 y `StratifiedKFold(5)` con semilla 42 | Desbalance de 28,5:1 |
| D9 | En F3 se contrastará con una partición ordenada por `UID` | 114 de los 115 casos HDF están entre los UID 3.601 y 5.200 |
| D10 | Métricas principales: PR-AUC y recall de fallas | Una regla constante «sin falla» logra 96,6 % de exactitud |
| D11 | El preprocesamiento se declara en un `Pipeline` ajustado solo con entrenamiento | Evita fuga en el escalamiento |

El registro completo (D1–D12 y los cambios C1–C5) está en el informe (apartado VIII) y en el notebook (sección 10).

## Continuidad hacia F2–F4

- **F2 (preprocesamiento y transformación):** variables derivadas (ΔT, potencia, desgaste × torque) y tratamiento del desbalance dentro de la validación cruzada.
- **F3 (minería):** comparar regresión logística, árboles y ensambles con `StratifiedKFold`, y contrastar con una partición ordenada por `UID`.
- **F4 (interpretación):** PR-AUC y recall en el conjunto de prueba, ajuste del umbral según costos, importancia de variables y errores por modo de falla.
