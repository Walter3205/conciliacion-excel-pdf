"""Resumen y tablas del resultado (pandas), compartidas por el PDF y el Excel."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal

import pandas as pd

from .cruce import Resultado
from .limpieza import Bitacora, Factura

TRAMOS_ANTIGUEDAD = [-1, 15, 30, 10_000]
NOMBRES_TRAMOS = ['0 a 15 días', '16 a 30 días', 'Más de 30 días']


def dinero(centavos: int) -> str:
    texto = f'${Decimal(abs(centavos)) / 100:,.2f}'
    return f'-{texto}' if centavos < 0 else texto


def fecha(valor: date) -> str:
    return f'{valor:%d/%m/%Y}'


def plural(n: int, singular: str, plural_: str | None = None) -> str:
    return f'{n} {singular if n == 1 else (plural_ or singular + "s")}'


@dataclass(frozen=True)
class Resumen:
    facturas: int
    facturado: int
    conciliadas: int
    conciliado: int
    con_diferencia: int
    esperado_con_diferencia: int
    diferencia: int
    pendientes: int
    pendiente: int
    vencidas: int  # pendientes con más de 30 días
    vencido: int
    sin_identificar: int
    sin_identificar_monto: int
    a_confirmar: int
    desde: date | None
    hasta: date | None
    corte: date

    @property
    def porcentaje_conciliado(self) -> float:
        return 100 * self.conciliado / self.facturado if self.facturado else 0.0


def resumir(resultado: Resultado) -> Resumen:
    todas = [c.factura for c in resultado.conciliados] + resultado.pendientes + [
        f for d in resultado.diferencias for f in d.facturas
    ]
    vencidas = [f for f in resultado.pendientes if resultado.antiguedad(f) > 30]
    return Resumen(
        facturas=len(todas),
        facturado=sum(f.total for f in todas),
        conciliadas=len(resultado.conciliados),
        conciliado=sum(c.factura.total for c in resultado.conciliados),
        con_diferencia=sum(len(d.facturas) for d in resultado.diferencias),
        esperado_con_diferencia=sum(d.esperado for d in resultado.diferencias),
        diferencia=sum(d.diferencia for d in resultado.diferencias),
        pendientes=len(resultado.pendientes),
        pendiente=sum(f.total for f in resultado.pendientes),
        vencidas=len(vencidas),
        vencido=sum(f.total for f in vencidas),
        sin_identificar=len(resultado.sin_identificar),
        sin_identificar_monto=sum(s.movimiento.abono for s in resultado.sin_identificar),
        a_confirmar=len(resultado.a_confirmar),
        desde=min((f.fecha for f in todas), default=None),
        hasta=max((f.fecha for f in todas), default=None),
        corte=resultado.corte,
    )


def puntos_a_revisar(resumen: Resumen, bitacoras: list[Bitacora]) -> list[str]:
    """Frases cortas para el inicio del reporte, de lo más urgente a lo menos."""
    def segun(n: int, uno: str, varios: str) -> str:
        return uno if n == 1 else varios

    puntos = []
    if resumen.con_diferencia:
        n = resumen.con_diferencia
        sentido = 'menos' if resumen.diferencia < 0 else 'más'
        puntos.append(f'{plural(n, "factura")} {segun(n, "se pagó", "se pagaron")} con un monto distinto: '
                      f'{segun(n, "llegaron", "en total llegaron")} {dinero(abs(resumen.diferencia))} de {sentido}.')
    if resumen.vencidas:
        n = resumen.vencidas
        puntos.append(f'{plural(n, "factura")} {segun(n, "lleva", "llevan")} más de 30 días sin pago '
                      f'({dinero(resumen.vencido)}).')
    if resumen.sin_identificar:
        n = resumen.sin_identificar
        puntos.append(f'{plural(n, "abono")} del banco ({dinero(resumen.sin_identificar_monto)}) '
                      f'no se {segun(n, "pudo", "pudieron")} asociar a ninguna factura.')
    if resumen.a_confirmar:
        n = resumen.a_confirmar
        puntos.append(f'{plural(n, "cruce")} por monto {segun(n, "tenía", "tenían")} otra opción posible; '
                      f'conviene {segun(n, "confirmarlo", "confirmarlos")}.')
    descartadas = sum(len(b.notas) for b in bitacoras)
    if descartadas:
        puntos.append(f'Al limpiar los archivos se {segun(descartadas, "omitió", "omitieron")} '
                      f'{plural(descartadas, "fila")} (duplicadas, anuladas, totales o con datos inválidos); '
                      'el detalle está al final.')
    return puntos or ['Todo cuadra: cada factura tiene su pago y cada abono su factura.']


# --- DataFrames -------------------------------------------------------------

def _usd(centavos: int) -> float:
    return centavos / 100


def tabla_conciliados(resultado: Resultado) -> pd.DataFrame:
    return pd.DataFrame(
        [{
            'Factura': c.factura.numero, 'Fecha factura': c.factura.fecha, 'Cliente': c.factura.cliente,
            'Total': _usd(c.factura.total), 'Fecha pago': c.movimiento.fecha, 'Días para pagar': c.dias_para_pagar,
            'Descripción en el banco': c.movimiento.descripcion, 'Cruce': c.metodo, 'Nota': c.nota,
        } for c in resultado.conciliados],
        columns=['Factura', 'Fecha factura', 'Cliente', 'Total', 'Fecha pago', 'Días para pagar',
                 'Descripción en el banco', 'Cruce', 'Nota'],
    )


def tabla_diferencias(resultado: Resultado) -> pd.DataFrame:
    return pd.DataFrame(
        [{
            'Facturas': ', '.join(f.numero for f in d.facturas), 'Cliente': d.facturas[0].cliente,
            'Facturado': _usd(d.esperado), 'Recibido': _usd(d.movimiento.abono), 'Diferencia': _usd(d.diferencia),
            'Fecha pago': d.movimiento.fecha, 'Descripción en el banco': d.movimiento.descripcion,
        } for d in resultado.diferencias],
        columns=['Facturas', 'Cliente', 'Facturado', 'Recibido', 'Diferencia', 'Fecha pago', 'Descripción en el banco'],
    )


def tabla_pendientes(resultado: Resultado) -> pd.DataFrame:
    tabla = pd.DataFrame(
        [{
            'Factura': f.numero, 'Fecha': f.fecha, 'Cliente': f.cliente, 'Total': _usd(f.total),
            'Días sin pago': resultado.antiguedad(f),
        } for f in resultado.pendientes],
        columns=['Factura', 'Fecha', 'Cliente', 'Total', 'Días sin pago'],
    )
    tabla['Antigüedad'] = pd.cut(tabla['Días sin pago'], TRAMOS_ANTIGUEDAD, labels=NOMBRES_TRAMOS).astype(str)
    return tabla.sort_values(['Días sin pago', 'Factura'], ascending=[False, True], ignore_index=True)


def tabla_sin_identificar(resultado: Resultado) -> pd.DataFrame:
    return pd.DataFrame(
        [{
            'Fecha': s.movimiento.fecha, 'Descripción': s.movimiento.descripcion, 'Referencia': s.movimiento.referencia,
            'Monto': _usd(s.movimiento.abono), 'Fila en el banco': s.movimiento.fila, 'Nota': s.nota,
        } for s in resultado.sin_identificar],
        columns=['Fecha', 'Descripción', 'Referencia', 'Monto', 'Fila en el banco', 'Nota'],
    )


def tabla_limpieza(bitacoras: list[Bitacora]) -> pd.DataFrame:
    return pd.DataFrame(
        [{'Archivo': n.archivo, 'Fila': n.fila, 'Motivo': n.motivo, 'Detalle': n.detalle}
         for b in bitacoras for n in b.notas],
        columns=['Archivo', 'Fila', 'Motivo', 'Detalle'],
    )


def pendiente_por_cliente(pendientes: list[Factura], maximo: int = 8) -> pd.DataFrame:
    """Saldo pendiente por cliente, de mayor a menor; a partir del puesto `maximo` se agrupa en 'Otros'."""
    if not pendientes:
        return pd.DataFrame(columns=['Cliente', 'Pendiente', 'Facturas'])
    tabla = (
        pd.DataFrame({'Cliente': [f.cliente for f in pendientes], 'Pendiente': [f.total for f in pendientes]})
        .groupby('Cliente', as_index=False)
        .agg(Pendiente=('Pendiente', 'sum'), Facturas=('Pendiente', 'size'))
        .sort_values(['Pendiente', 'Cliente'], ascending=[False, True], ignore_index=True)
    )
    if len(tabla) > maximo:
        resto = tabla.iloc[maximo - 1:]
        otros = pd.DataFrame([{'Cliente': f'Otros ({len(resto)} clientes)', 'Pendiente': resto['Pendiente'].sum(),
                               'Facturas': resto['Facturas'].sum()}])
        tabla = pd.concat([tabla.iloc[:maximo - 1], otros], ignore_index=True)
    return tabla
