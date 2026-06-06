#!/usr/bin/env python3
"""
Automatizador de Reportes Excel → PDF
Uso: python main.py archivo.xlsx
"""

import sys
import os
from generator import ReportGenerator


def main():
    print("📊 Automatizador de Reportes Excel → PDF\n")

    if len(sys.argv) < 2:
        print("Uso:    python main.py archivo.xlsx")
        print("Ejemplo: python main.py datos_ejemplo.xlsx\n")
        print("Tip: corre primero  python crear_ejemplo.py  para generar datos de prueba.")
        sys.exit(0)

    path = sys.argv[1]

    if not os.path.exists(path):
        print(f"❌  Archivo no encontrado: {path}")
        sys.exit(1)

    if not path.lower().endswith(('.xlsx', '.xls', '.csv')):
        print("❌  Formato no soportado. Usa .xlsx, .xls o .csv")
        sys.exit(1)

    print(f"📂  Procesando: {path}")

    gen    = ReportGenerator(path)
    output = gen.generate()

    print(f"✅  Reporte generado: {output}")
    print("📄  Abre el PDF con tu visor para verlo.")


if __name__ == "__main__":
    main()
