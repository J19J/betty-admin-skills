#!/usr/bin/env python3
"""Crea la figura del informe de ejemplo: ejecución presupuestal por rubro.

Uso: python3 crear_figura_ejemplo.py [salida.png]
Una sola serie, un solo color de la marca, valores rotulados y sin adornos.
"""
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

PRIMARIO, TEXTO, SUAVE, BORDE = "#1F3A5F", "#222222", "#5A5A5A", "#C9CED6"
RUBROS = ["Servicios públicos", "Mantenimiento", "Tecnología", "Arrendamientos", "Nómina administrativa"]
EJECUCION = [102.9, 91.8, 91.2, 100.0, 97.3]  # porcentaje del presupuesto del trimestre

salida = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("ejecucion_por_rubro.png")
instaladas = {f.name for f in font_manager.fontManager.ttflist}
plt.rcParams["font.family"] = next(f for f in ("Calibri", "Carlito", "DejaVu Sans") if f in instaladas)
fig, ax = plt.subplots(figsize=(6.6, 3.2), dpi=200)
barras = ax.barh(RUBROS, EJECUCION, color=PRIMARIO, height=0.55)
ax.axvline(100, color=SUAVE, linewidth=0.9, linestyle=(0, (4, 3)))
ax.text(99, len(RUBROS) - 0.42, "Presupuesto del rubro (100 %)", color=SUAVE, fontsize=10, ha="right", va="bottom")
for barra, valor in zip(barras, EJECUCION):
    ax.text(valor - 1.5, barra.get_y() + barra.get_height() / 2, f"{valor:.1f}".replace(".", ",") + " %",
            va="center", ha="right", color="white", fontsize=11, fontweight="bold")
ax.set_xlim(0, 112)
ax.set_ylim(-0.6, len(RUBROS) - 0.1)
ax.set_xticks([0, 25, 50, 75, 100])
ax.set_xticklabels(["0 %", "25 %", "50 %", "75 %", "100 %"])
ax.tick_params(axis="x", colors=SUAVE, labelsize=10, length=0)
ax.tick_params(axis="y", colors=TEXTO, labelsize=11, length=0)
ax.xaxis.grid(True, color=BORDE, linewidth=0.6)
ax.set_axisbelow(True)
for lado in ("top", "right", "bottom", "left"):
    ax.spines[lado].set_visible(False)
fig.tight_layout()
fig.savefig(salida, facecolor="white")
print(f"Figura creada: {salida}")
