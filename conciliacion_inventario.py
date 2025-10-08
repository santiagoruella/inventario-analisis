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
system = pd.read_csv('proyectos\Inventarios_diferencia_git\inventario_sistema.csv')
physical = pd.read_csv('proyectos\Inventarios_diferencia_git\inventario_fisico.csv')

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
plt.figure(figsize=(10,6))
plt.bar(merged['product'], merged['difference'], color='steelblue')
plt.xticks(rotation=45, ha='right')
plt.ylabel('Diferencia (Fisica - Sistema) (Unidades)')
plt.title('Diferencias por producto')
plt.tight_layout()
plt.savefig('diferencias_inventario.png', dpi=150)
plt.show()

print("Gráfico generado: chart_differences.png")
