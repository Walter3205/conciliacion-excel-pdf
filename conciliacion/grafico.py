"""Gráfico de saldo pendiente por cliente, como PNG para el PDF."""

from __future__ import annotations

from io import BytesIO

import matplotlib

matplotlib.use('Agg')  # sin ventana: solo genera la imagen
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib import font_manager  # noqa: E402

from .tablas import dinero  # noqa: E402

# La misma familia que el texto del PDF (Helvetica) si el sistema la tiene.
_DISPONIBLES = {f.name for f in font_manager.fontManager.ttflist}
FUENTE = next((f for f in ('Helvetica', 'Arial', 'Liberation Sans') if f in _DISPONIBLES), 'DejaVu Sans')

SERIE = '#257de0'
TEXTO = '#191919'
TEXTO_SECUNDARIO = '#666666'
CUADRICULA = '#e7e7e7'
EJE = '#c2c2c2'


def grafico_pendiente_por_cliente(tabla: pd.DataFrame, ancho_pulgadas: float = 7.0) -> BytesIO:
    """Barras horizontales ordenadas de mayor a menor. `tabla` viene de `pendiente_por_cliente`."""
    clientes = list(tabla['Cliente'])[::-1]  # el mayor arriba
    centavos = [int(c) for c in tabla['Pendiente']][::-1]
    montos = [c / 100 for c in centavos]
    maximo = max(montos, default=1)

    with plt.rc_context({'font.family': FUENTE}):
        figura, eje = plt.subplots(figsize=(ancho_pulgadas, 0.42 * len(tabla) + 0.5), dpi=200)
        eje.barh(clientes, montos, height=0.55, color=SERIE, zorder=2)
        for y, (monto, exacto) in enumerate(zip(montos, centavos)):
            eje.text(monto + maximo * 0.015, y, dinero(exacto), va='center', ha='left', fontsize=8.5, color=TEXTO)

        eje.set_xlim(0, maximo * 1.18)
        eje.xaxis.set_major_formatter(lambda x, _: f'${x:,.0f}')
        eje.grid(axis='x', color=CUADRICULA, linewidth=0.6, zorder=0)
        eje.tick_params(axis='x', colors=TEXTO_SECUNDARIO, labelsize=8, length=0)
        eje.tick_params(axis='y', colors=TEXTO, labelsize=8.5, length=0, pad=6)
        for lado in ('top', 'right', 'bottom'):
            eje.spines[lado].set_visible(False)
        eje.spines['left'].set_color(EJE)
        eje.spines['left'].set_linewidth(0.8)

        figura.tight_layout(pad=0.4)
        imagen = BytesIO()
        figura.savefig(imagen, format='png', facecolor='white')
        plt.close(figura)
    imagen.seek(0)
    return imagen
