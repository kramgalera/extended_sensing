import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter

plt.rcParams["font.family"] = "DejaVu Sans"

AZUL = "#0B3D6B"
AZUL_CLARO = "#1B6EC2"
ROJO = "#B31B1B"
GRIS = "#3C3C3C"

# --- Grafico 1: comparativa de cifras (escala log para que se vean todas) ---
labels = ["Fondos del\nrescate", "Beneficio\npresunto", "Pago anual\nconsultoría"]
valores = [53_000_000, 1_900_000, 70_000]
colores = [AZUL, ROJO, AZUL_CLARO]

fig, ax = plt.subplots(figsize=(6.2, 3.6), dpi=200)
bars = ax.bar(labels, valores, color=colores, width=0.6, zorder=3)
ax.set_yscale("log")
ax.set_ylim(40_000, 90_000_000)
ax.grid(axis="y", color="#D9DEE5", linewidth=0.8, zorder=0)
ax.set_axisbelow(True)
for spine in ["top", "right", "left"]:
    ax.spines[spine].set_visible(False)
ax.tick_params(axis="y", length=0, labelsize=8, colors=GRIS)
ax.tick_params(axis="x", length=0, labelsize=10, colors=GRIS)

etiquetas = ["53 M€", "1,9 M€", "70.000 €"]
for bar, txt in zip(bars, etiquetas):
    ax.annotate(txt, xy=(bar.get_x()+bar.get_width()/2, bar.get_height()),
                xytext=(0, 6), textcoords="offset points",
                ha="center", va="bottom", fontsize=11, fontweight="bold", color=GRIS)

ax.set_title("Las cifras del caso (escala logarítmica)",
             fontsize=11, color=AZUL, fontweight="bold", pad=12, loc="left")
fig.tight_layout()
fig.savefig("chart_cifras.png", transparent=True, bbox_inches="tight")
print("OK chart_cifras.png")
