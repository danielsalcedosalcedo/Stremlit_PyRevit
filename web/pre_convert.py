#!/usr/bin/env python
"""Pre-convierte los modelos IFC a Fragments para evitar esperas en la primera carga del visor."""

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from web import core

def main():
    """Convierte todos los modelos IFC encontrados en cada frente."""
    total_converted = 0
    total_errors = 0

    for frente in core.app.FRENTES:
        try:
            ctx = core.load_frente(frente)
            ifc_files = ctx.get("ifc_models", [])
            if not ifc_files:
                print(f"  {frente}: sin modelos IFC")
                continue

            print(f"{frente}:")
            for ifc_file in ifc_files:
                try:
                    frag_path = core.fragment_file(ifc_file)
                    size_mb = frag_path.stat().st_size / (1024 * 1024)
                    print(f"  ✓ {ifc_file.name:30} → {size_mb:.1f} MB")
                    total_converted += 1
                except Exception as e:
                    print(f"  ✗ {ifc_file.name:30} → {e}")
                    total_errors += 1
        except Exception as e:
            print(f"{frente}: error al cargar → {e}")
            total_errors += 1

    print()
    print(f"Resumen: {total_converted} convertidos, {total_errors} errores.")
    return 0 if total_errors == 0 else 1

if __name__ == "__main__":
    sys.exit(main())
