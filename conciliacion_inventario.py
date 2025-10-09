# Proyecto Inventario Ficticio Digital
# Autor: Santiago Ruella (GitHub: santiagoruella)
# Objetivo: Comparar el stock del sistema vs el stock físico
# y generar un reporte automatizado con Excel y gráfico de diferencias

import pandas as pd
import matplotlib.pyplot as plt
import openpyxl

# ------------------------------------------------------
# Cargar los datasets (los CSV que creamos)
# ------------------------------------------------------
system = pd.read_csv('inventarios-diferencia-main\inventarios-diferencia\inventario_sistema.csv')
physical = pd.read_csv('inventarios-diferencia-main\inventarios-diferencia\inventario_fisico.csv')

# Ver las primeras filas para revisar que los datos estén bien
system.head()
physical.head()

# ------------------------------------------------------
# Combinar ambos datasets por SKU y producto
# ------------------------------------------------------
merged = pd.merge(system, physical, on=['SKU', 'product'], how='outer')

# Crear una nueva columna con la diferencia entre ambos valores
merged['difference'] = merged['stock_physical'] - merged['stock_system']

# Si hay diferencia ≠ 0, marcar como "Review", si no, "OK"
merged['observation'] = merged['difference'].apply(lambda x: 'Review' if x != 0 else 'OK')

# Mostrar el resultado combinado
merged.head()

if 'stock_physical' in merged.columns and 'stock_system' in merged.columns:
    merged['difference'] = merged['stock_physical'] - merged['stock_system']
else:
    print("⚠️ Error: faltan columnas esperadas en el DataFrame.")
    print("Columnas disponibles:", merged.columns)

# ------------------------------------------------------
# Exportar resultados a Excel
# ------------------------------------------------------
with pd.ExcelWriter('resultados_conciliacion.xlsx', engine='openpyxl') as writer:
    merged.to_excel(writer, sheet_name='Reconciliation', index=False)
    
    # Crear una hoja resumen (total de unidades)
    summary = pd.DataFrame({
        'total_system_stock': [merged['stock_system'].sum()],
        'total_physical_stock': [merged['stock_physical'].sum()],
        'total_difference': [merged['difference'].sum()]
    })
    summary.to_excel(writer, sheet_name='Summary', index=False)

print("Excel generado: resultados_conciliacion.xlsx")

# ------------------------------------------------------
# Visualización (gráfico de barras)
# ------------------------------------------------------
# Gráfico general
plt.figure(figsize=(10,5))
plt.bar(merged['product'], merged['difference'])
plt.title("Diferencias de inventario (general)")
plt.xticks(rotation=90)
plt.tight_layout()
plt.show()

# Gráfico de pequeñas diferencias
pequenas = merged[(abs(merged['difference']) < 50) & (merged['difference'] != 0)]
if not pequenas.empty:
    plt.figure(figsize=(10,5))
    plt.bar(pequenas['product'], pequenas['difference'], color='orange')
    plt.title("Diferencias menores a 50 unidades")
    plt.xticks(rotation=90)
    plt.tight_layout()
    plt.show()