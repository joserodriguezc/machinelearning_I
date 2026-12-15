"""Adquisición y congelamiento del dataset AI4I 2020 Predictive Maintenance (UCI id = 601).

Descarga el conjunto con ``ucimlrepo`` y guarda en ``sumativa1/data/raw/``:

- ``ai4i2020.csv``: tabla original (identificadores + predictores + objetivos), 10.000 filas.
- ``variables.csv``: tabla de variables publicada por UCI (rol, tipo y unidades).
- ``metadata.json``: metadatos completos del repositorio UCI.
- ``procedencia.json``: URL, DOI, licencia, fecha de consulta y huella SHA-256 de cada archivo.

Uso (desde la raíz del repositorio)::

    uv run python sumativa1/scripts/obtener_datos.py           # descarga solo si falta la copia
    uv run python sumativa1/scripts/obtener_datos.py --forzar  # vuelve a descargar

El notebook ``F1_Definicion.ipynb`` importa ``asegurar_datos()`` para verificar la huella
antes de usar los datos, de modo que la ejecución es reproducible sin conexión.
"""

from __future__ import annotations

import argparse
import hashlib
import json
from datetime import date
from pathlib import Path

import pandas as pd

UCI_ID = 601
RAW_DIR = Path(__file__).resolve().parents[1] / "data" / "raw"
CSV = RAW_DIR / "ai4i2020.csv"
VARIABLES = RAW_DIR / "variables.csv"
METADATA = RAW_DIR / "metadata.json"
PROCEDENCIA = RAW_DIR / "procedencia.json"


def sha256(ruta: Path) -> str:
    """Huella SHA-256 de un archivo, leído por bloques."""
    h = hashlib.sha256()
    with ruta.open("rb") as f:
        for bloque in iter(lambda: f.read(1 << 16), b""):
            h.update(bloque)
    return h.hexdigest()


def descargar() -> dict:
    """Descarga el dataset con ucimlrepo y escribe los archivos congelados."""
    from ucimlrepo import fetch_ucirepo

    repo = fetch_ucirepo(id=UCI_ID)
    RAW_DIR.mkdir(parents=True, exist_ok=True)

    # `original` = ids + features + targets en el orden publicado por UCI.
    repo.data.original.to_csv(CSV, index=False, lineterminator="\n")
    repo.variables.to_csv(VARIABLES, index=False, lineterminator="\n")
    METADATA.write_text(
        json.dumps(repo.metadata, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )

    meta = repo.metadata
    paper = meta.get("intro_paper") or {}
    procedencia = {
        "dataset": meta.get("name"),
        "uci_id": UCI_ID,
        "repository_url": meta.get("repository_url"),
        "data_url": meta.get("data_url"),
        "dataset_doi": f"https://doi.org/{meta.get('dataset_doi')}",
        "licencia": "CC BY 4.0",
        "articulo_de_origen": {
            "autor": paper.get("authors"),
            "titulo": paper.get("title"),
            "evento": paper.get("venue"),
            "anio": paper.get("year"),
            "doi": paper.get("DOI"),
        },
        "obtenido_con": "ucimlrepo.fetch_ucirepo(id=601)",
        "fecha_consulta": date.today().isoformat(),
        "archivos": {
            p.name: {"sha256": sha256(p), "bytes": p.stat().st_size}
            for p in (CSV, VARIABLES, METADATA)
        },
        "forma_csv": list(repo.data.original.shape),
    }
    PROCEDENCIA.write_text(
        json.dumps(procedencia, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return procedencia


def asegurar_datos(forzar: bool = False) -> pd.DataFrame:
    """Devuelve la tabla congelada tras verificar su SHA-256; descarga si falta.

    Si el archivo existe pero su huella no coincide con ``procedencia.json``,
    se detiene con un error en lugar de usar datos alterados.
    """
    if forzar or not (CSV.exists() and PROCEDENCIA.exists()):
        descargar()
    esperado = json.loads(PROCEDENCIA.read_text(encoding="utf-8"))["archivos"][CSV.name]["sha256"]
    obtenido = sha256(CSV)
    if obtenido != esperado:
        raise ValueError(
            f"La huella de {CSV.name} no coincide (esperada {esperado[:12]}…, obtenida {obtenido[:12]}…)."
        )
    return pd.read_csv(CSV)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--forzar", action="store_true", help="vuelve a descargar desde UCI")
    args = parser.parse_args()
    df = asegurar_datos(forzar=args.forzar)
    proc = json.loads(PROCEDENCIA.read_text(encoding="utf-8"))
    print(f"{CSV.name}: {df.shape[0]} filas × {df.shape[1]} columnas")
    for nombre, info in proc["archivos"].items():
        print(f"  {nombre}: sha256 {info['sha256']}")
