"""Excel con el detalle completo: una hoja por tabla, con formato y filtros."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .cruce import Resultado
from .limpieza import Bitacora
from .tablas import (fecha, resumir, puntos_a_revisar, tabla_conciliados, tabla_diferencias, tabla_limpieza,
                     tabla_pendientes, tabla_sin_identificar)

FORMATO_DINERO = '"$"#,##0.00;-"$"#,##0.00'
FORMATO_FECHA = 'DD/MM/YYYY'
COLUMNAS_DINERO = {'Total', 'Facturado', 'Recibido', 'Diferencia', 'Monto', 'Importe'}
COLUMNAS_FECHA = {'Fecha', 'Fecha factura', 'Fecha pago'}
ENCABEZADO = PatternFill('solid', fgColor='EEF1F5')


def _dar_formato(hoja: Worksheet, tabla: pd.DataFrame) -> None:
    for j, columna in enumerate(tabla.columns, start=1):
        letra = get_column_letter(j)
        textos = [str(columna)] + [str(v) for v in tabla[columna].head(200)]
        hoja.column_dimensions[letra].width = min(max(len(t) for t in textos) + 3, 60)
        formato = FORMATO_DINERO if columna in COLUMNAS_DINERO else FORMATO_FECHA if columna in COLUMNAS_FECHA else None
        if formato:
            if columna in COLUMNAS_FECHA:
                hoja.column_dimensions[letra].width = 12
            for (celda,) in hoja.iter_rows(min_row=2, min_col=j, max_col=j):
                celda.number_format = formato
    for celda in hoja[1]:
        celda.font = Font(bold=True)
        celda.fill = ENCABEZADO
        celda.alignment = Alignment(vertical='center')
    hoja.freeze_panes = 'A2'
    if len(tabla):
        hoja.auto_filter.ref = hoja.dimensions


def generar_excel(resultado: Resultado, bitacoras: list[Bitacora], ruta: Path | str, empresa: str = '') -> Path:
    ruta = Path(ruta)
    resumen = resumir(resultado)
    hojas = {
        'Conciliados': tabla_conciliados(resultado),
        'Diferencias': tabla_diferencias(resultado),
        'Pendientes': tabla_pendientes(resultado),
        'Abonos sin identificar': tabla_sin_identificar(resultado),
        'Limpieza': tabla_limpieza(bitacoras),
    }
    cifras = pd.DataFrame(
        [
            ('Facturado', resumen.facturas, resumen.facturado),
            ('Conciliado', resumen.conciliadas, resumen.conciliado),
            ('Pagado con diferencia (monto facturado)', resumen.con_diferencia, resumen.esperado_con_diferencia),
            ('Pendiente de cobro', resumen.pendientes, resumen.pendiente),
            ('  de ese, con más de 30 días', resumen.vencidas, resumen.vencido),
            ('Abonos sin identificar', resumen.sin_identificar, resumen.sin_identificar_monto),
        ],
        columns=['Concepto', 'Cantidad', 'Importe'],
    )
    cifras['Importe'] = cifras['Importe'] / 100

    with pd.ExcelWriter(ruta, engine='openpyxl') as libro:
        cifras.to_excel(libro, sheet_name='Resumen', index=False, startrow=3)
        hoja = libro.sheets['Resumen']
        hoja['A1'] = 'Conciliación de ventas y banco' + (f' · {empresa}' if empresa else '')
        hoja['A1'].font = Font(bold=True, size=14)
        periodo = f'Facturas del {fecha(resumen.desde)} al {fecha(resumen.hasta)} · ' if resumen.desde else ''
        hoja['A2'] = f'{periodo}Pagos en el banco hasta el {fecha(resumen.corte)}'
        hoja['A2'].font = Font(color='666666')
        for celda in hoja[4]:
            celda.font = Font(bold=True)
            celda.fill = ENCABEZADO
        for (celda,) in hoja.iter_rows(min_row=5, min_col=3, max_col=3):
            celda.number_format = FORMATO_DINERO
        fila = 4 + len(cifras) + 2
        hoja.cell(fila, 1, 'Qué revisar').font = Font(bold=True)
        for i, punto in enumerate(puntos_a_revisar(resumen, bitacoras), start=1):
            hoja.cell(fila + i, 1, f'• {punto}')
        hoja.column_dimensions['A'].width = 42
        hoja.column_dimensions['B'].width = 11
        hoja.column_dimensions['C'].width = 15

        for nombre, tabla in hojas.items():
            tabla.to_excel(libro, sheet_name=nombre, index=False)
            _dar_formato(libro.sheets[nombre], tabla)
    return ruta
