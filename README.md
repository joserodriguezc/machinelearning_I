# MCDI504 · Machine Learning I — Proyecto ABP (Grupo 10)

Repositorio del proyecto de la asignatura MCDI504 Machine Learning I (Universidad Andrés Bello). El proyecto aplica aprendizaje automático al **mantenimiento predictivo** con el conjunto [AI4I 2020 Predictive Maintenance](https://archive.ics.uci.edu/dataset/601/ai4i+2020+predictive+maintenance+dataset) (UCI, id 601). Cada fase del curso tiene su carpeta.

- **Docente:** David Ruete
- **Equipo (Grupo 10):** José Ignacio Rodríguez Cisternas, Sebastián Eduardo Rojas Araya y Yerko Gallardo Miranda

## Entregas

| Fase | Evaluación | Carpeta | Informe | Notebook |
|---|---|---|---|---|
| F1 | Sumativa 1: definición analítica y tipo de aprendizaje | [`sumativa1/`](sumativa1/) | [`MCDI504_S1_1_GRUPO10.pdf`](sumativa1/informe/MCDI504_S1_1_GRUPO10.pdf) | [`F1_Definicion.ipynb`](sumativa1/notebooks/F1_Definicion.ipynb) |

## Reproducción

El entorno se gestiona con [uv](https://docs.astral.sh/uv/) y tiene las versiones fijadas en `uv.lock` (Python 3.14). Desde la raíz del repositorio:

```bash
uv sync --frozen
uv run jupyter nbconvert --to notebook --execute --inplace sumativa1/notebooks/F1_Definicion.ipynb
uv run python sumativa1/scripts/generar_informe.py --pdf   # requiere Microsoft Word en Windows para el PDF
```

Sin `--pdf`, el script genera solo el DOCX y funciona en cualquier sistema.

## Datos

- **Fuente:** Matzka, S. (2020). *AI4I 2020 Predictive Maintenance Dataset* [Conjunto de datos]. UCI Machine Learning Repository. https://doi.org/10.24432/C5HS5C. Licencia CC BY 4.0.
- **Obtención:** `ucimlrepo.fetch_ucirepo(id=601)` en [`sumativa1/scripts/obtener_datos.py`](sumativa1/scripts/obtener_datos.py).
- **Copia congelada:** `sumativa1/data/raw/ai4i2020.csv`, con su huella SHA-256 en [`procedencia.json`](sumativa1/data/raw/procedencia.json). El notebook verifica la huella antes de usar los datos y los descarga de nuevo solo si la copia no existe.

## Estructura

```text
├── pyproject.toml · uv.lock · .python-version
└── sumativa1/        # Fase 1: definición del problema y del tipo de aprendizaje
```
