"""
Genera un Excel de ejemplo con datos financieros para probar el automatizador.
Corre: python crear_ejemplo.py
"""

import pandas as pd
import numpy as np

np.random.seed(42)

# ── Hoja 1: Presupuesto anual ──────────────────────────────────────────────────
meses = ['Enero','Febrero','Marzo','Abril','Mayo','Junio',
         'Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']

ingresos_ppto  = np.random.randint(8_000_000, 12_000_000, 12)
ingresos_real  = (ingresos_ppto * np.random.uniform(0.9, 1.15, 12)).astype(int)
gastos_ppto    = np.random.randint(5_000_000,  8_000_000, 12)
gastos_real    = (gastos_ppto * np.random.uniform(0.88, 1.12, 12)).astype(int)

presupuesto = pd.DataFrame({
    'Mes':                 meses,
    'Ingresos Presupuesto': ingresos_ppto,
    'Ingresos Real':        ingresos_real,
    'Gastos Presupuesto':   gastos_ppto,
    'Gastos Real':          gastos_real,
    'Utilidad Presupuesto': ingresos_ppto - gastos_ppto,
    'Utilidad Real':        ingresos_real  - gastos_real,
})
presupuesto['Variación %'] = (
    (presupuesto['Utilidad Real'] - presupuesto['Utilidad Presupuesto'])
    / presupuesto['Utilidad Presupuesto'] * 100
).round(1)

# ── Hoja 2: Ventas por producto ────────────────────────────────────────────────
productos   = ['Producto A', 'Producto B', 'Producto C', 'Producto D', 'Producto E']
trimestres  = ['Q1', 'Q2', 'Q3', 'Q4']
ventas_rows = []
for trim in trimestres:
    for prod in productos:
        unidades = np.random.randint(100, 1000)
        precio   = round(np.random.uniform(5_000, 50_000), 0)
        ventas_rows.append({
            'Trimestre':       trim,
            'Producto':        prod,
            'Unidades':        unidades,
            'Precio Unitario': precio,
            'Total Ventas':    round(unidades * precio, 0),
        })
ventas = pd.DataFrame(ventas_rows)

# ── Exportar ───────────────────────────────────────────────────────────────────
output = 'datos_ejemplo.xlsx'
with pd.ExcelWriter(output, engine='openpyxl') as writer:
    presupuesto.to_excel(writer, sheet_name='Presupuesto 2024', index=False)
    ventas.to_excel(writer,      sheet_name='Ventas por Producto', index=False)

print(f"✅  Archivo creado: {output}")
print("   Contiene 2 hojas: 'Presupuesto 2024' y 'Ventas por Producto'")
print("\nAhora corre:  python main.py datos_ejemplo.xlsx")
