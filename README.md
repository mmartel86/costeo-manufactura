# Costeo de manufactura · Manufacturing cost analysis

[Español](#español) · [English](#english)

## Español
Plantilla de **análisis de precio unitario (APU)** para piezas manufacturadas, con el mismo rigor que
uso en costos de obra pública (LOPSRM): costo directo + indirectos + financiamiento + utilidad.

**Archivo:** [`plantilla_APU_manufactura.xlsx`](plantilla_APU_manufactura.xlsx)

| Hoja | Contenido |
|---|---|
| Leyenda | Cómo usarla; código de colores (azul = entrada, negro = fórmula, verde = liga, amarillo = supuesto clave) |
| Materiales | Catálogo de insumos con clave, unidad, precio y fuente/fecha |
| Mano_de_obra | Salario base × **FSR** = salario real; costo por hora por categoría |
| Costo_horario_CNC | Costo horario de máquina: depreciación, inversión, seguros, mantenimiento, energía, herramienta y operación |
| APU | Análisis por pieza que jala insumos por clave (`INDEX/MATCH`), amortiza el molde por número de piezas y aplica indirectos, financiamiento y utilidad |

Todas las cifras son fórmulas visibles, sin valores fijos; los supuestos están en celdas propias y comentados.

### Ejemplo incluido: spoiler de fibra de carbono
| Concepto | MXN |
|---|---:|
| Materiales | 1,558 |
| Mano de obra + herramienta menor | 366 |
| Molde amortizado (50 piezas) | 86 |
| **Costo directo** | **2,010** |
| Indirectos 15 % · Financiamiento 2 % · Utilidad 15 % | 701 |
| **Precio unitario (sin IVA)** | **≈ 2,711** |

Costo horario resultante del router CNC: ≈ $232/h (máquina propia). *Valores ilustrativos, no son cotizaciones.*

Relacionado: [carbon-spoiler-mold-cam](https://github.com/mmartel86/carbon-spoiler-mold-cam) (de dónde salen las horas de CNC) y
[cnc-plasma-5x10](https://github.com/mmartel86/cnc-plasma-5x10) (costeo de una máquina completa con precios verificados).

`scripts/generar_plantilla.py` regenera el archivo con openpyxl.

## English
A **unit-price analysis** template for manufactured parts (direct cost + overhead + financing + profit),
with separate input tables for materials, labor (real wage via FSR factor) and machine hourly cost,
all driven by visible formulas. Worked example: carbon fiber spoiler, ≈ 2,711 MXN per part (illustrative).

**Autor / Author:** Marco Rodríguez · Ensenada, B.C., México
