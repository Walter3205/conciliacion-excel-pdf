"""Genera ejemplos/facturas.xlsx y ejemplos/banco.xlsx con datos ficticios.

Los archivos imitan lo que exportan un sistema de facturación y la banca en
línea, con los problemas de siempre: títulos encima de los encabezados, fechas
y montos como texto, una fecha como número de serie, nombres en mayúsculas con
espacios de más, una fila duplicada, una factura anulada y una fila de totales.

Los casos de cobranza también están a propósito: pagos con referencia, sin
referencia, un pago para dos facturas, una retención, un pago parcial, un pago
doble, dos facturas iguales con un solo pago, facturas sin pagar y depósitos
que no corresponden a ninguna factura. Siempre genera los mismos datos.

Uso: python scripts/generar_ejemplos.py [carpeta]
"""

from __future__ import annotations

import random
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

EMPRESA = 'Distribuidora Demo, S.A. de C.V.'
CLIENTES = [
    'Comercial Brisa Norte', 'Ferretería El Tornillo', 'Distribuidora Sol Naciente', 'Tienda Ahorro Plus',
    'Farmacia Vida Sana', 'Librería Punto y Coma', 'Panadería Trigo Dorado', 'Agroservicio Campo Verde',
    'Restaurante La Terraza Azul', 'Minisúper La Ceiba',
]
PRIMERA, CANTIDAD = 1001, 60
INICIO, CORTE = date(2026, 11, 1), date(2026, 12, 5)
EPOCA_EXCEL = date(1899, 12, 30)

ANULADA = 1015
DUPLICADA = 1030
PENDIENTES = {1003, 1008, 1049, 1053, 1055, 1057, 1058, 1060}
RETENCION = 1033  # gran contribuyente: retiene el 1 % de IVA
PARCIAL = 1047
PAR = (1020, 1021)  # un pago para las dos
SIN_REFERENCIA = {1005, 1012, 1026, 1038, 1044, 1052}
AMBIGUAS = (1040, 1041)  # mismo cliente, fecha y monto; solo se pagó una
PAGO_DOBLE = 1010

# Lo que la conciliación debe encontrar con estos datos (lo usan las pruebas).
ESPERADO = {
    'facturas': CANTIDAD - 1, 'conciliadas': 48, 'con_diferencia': 2, 'pendientes': len(PENDIENTES) + 1,
    'sin_identificar': 3, 'a_confirmar': 1, 'notas_facturas': 3, 'notas_banco': 0, 'cargos': 5,
}

FORMATOS_REFERENCIA = ['PAGO FACT {n}', 'TRANSF {c} FACT {n}', 'ABONO FACTURA #{n}', 'DEP CHEQUE F-{n}',
                       'PAGO FAC.{n}', 'TRANSF ACH {c} F-{n}']


def _mayusculas_sin_tildes(texto: str, largo: int = 18) -> str:
    sin_tildes = unicodedata.normalize('NFKD', texto).encode('ascii', 'ignore').decode()
    return sin_tildes.upper()[:largo].strip()


def _facturas(rng: random.Random) -> dict[int, tuple[date, str, int]]:
    facturas = {}
    for i in range(CANTIDAD):
        facturas[PRIMERA + i] = (INICIO + timedelta(days=i // 2), rng.choice(CLIENTES), rng.randint(4_000, 150_000))
    facturas[PAR[1]] = (facturas[PAR[1]][0], facturas[PAR[0]][1], facturas[PAR[1]][2])
    facturas[AMBIGUAS[1]] = facturas[AMBIGUAS[0]]
    return facturas


def _movimientos(rng: random.Random, facturas: dict[int, tuple[date, str, int]]) -> list[tuple[date, str, int, int]]:
    """(fecha, descripción, cargo, abono) en centavos."""
    movimientos = []
    for numero, (fecha, cliente, total) in facturas.items():
        if numero in PENDIENTES or numero in (ANULADA, AMBIGUAS[1], PAR[1]):
            continue
        cliente_corto = _mayusculas_sin_tildes(cliente)
        if numero in SIN_REFERENCIA or numero == AMBIGUAS[0]:
            dias, abono = rng.randint(0, 4), total
            descripcion = rng.choice(['TRANSF RECIBIDA', 'DEPOSITO EN EFECTIVO', f'TRANSF ACH {cliente_corto}'])
        elif numero == PAR[0]:
            dias, abono = 6, total + facturas[PAR[1]][2]
            descripcion = f'PAGO FACTS {PAR[0]} Y {PAR[1]}'
        elif numero == RETENCION:
            dias, abono = 9, total - round(total / 1.13 * 0.01)
            descripcion = f'TRANSF {cliente_corto} FACT {numero} RET IVA'
        elif numero == PARCIAL:
            dias, abono = 3, total // 2
            descripcion = f'ABONO PARCIAL FACT {numero}'
        else:
            dias, abono = rng.randint(1, 20), total
            descripcion = rng.choice(FORMATOS_REFERENCIA).format(n=numero, c=cliente_corto)
        pago = min(fecha + timedelta(days=dias), CORTE)
        movimientos.append((pago, descripcion, 0, abono))
        if numero == PAGO_DOBLE:
            movimientos.append((pago + timedelta(days=9), f'PAGO FACT {numero}', 0, abono))

    movimientos += [
        (date(2026, 11, 3), 'PAGO FACT 0987', 0, 31_240),  # factura de octubre: no está en el archivo
        (date(2026, 11, 18), 'DEPOSITO EN EFECTIVO AG. CENTRO', 0, 13_725),
        (date(2026, 11, 10), 'PAGO PROVEEDOR TRANSF 5521', 85_000, 0),
        (date(2026, 11, 15), 'PAGO PLANILLA QUINCENA', 240_000, 0),
        (date(2026, 11, 22), 'CARGO CHEQUE 0157', 32_040, 0),
        (date(2026, 11, 30), 'PAGO PLANILLA QUINCENA', 240_000, 0),
        (date(2026, 11, 30), 'COMISION MANEJO DE CUENTA', 500, 0),
    ]
    rng.shuffle(movimientos)
    movimientos.sort(key=lambda m: m[0])
    return movimientos


def _escribir_facturas(ruta: Path, facturas: dict[int, tuple[date, str, int]]) -> None:
    libro = Workbook()
    hoja = libro.active
    hoja.title = 'Ventas'
    hoja.append([EMPRESA])
    hoja.append(['Reporte de ventas – noviembre 2026'])
    hoja.append(['Generado el 01/12/2026 08:15'])
    hoja.append([])
    hoja.append(['N° Factura', 'Fecha emisión', 'Cliente', 'Total ($)', 'Estado'])
    for i, (numero, (fecha, cliente, total)) in enumerate(facturas.items()):
        celda_numero = f'f-{numero} ' if i % 9 == 4 else f'F-{numero:06d}'
        if i == 17:
            celda_fecha: object = (fecha - EPOCA_EXCEL).days  # número de serie sin formato de fecha
        elif i % 4 == 1:
            celda_fecha = f'{fecha:%d/%m/%Y}'
        else:
            celda_fecha = datetime(fecha.year, fecha.month, fecha.day)
        if i % 3 == 2:
            celda_total: object = f'${total / 100:,.2f}'
        elif i % 7 == 0:
            celda_total = f' {total / 100:.2f} '
        else:
            celda_total = total / 100
        celda_cliente = f'  {cliente.upper().replace(" ", "  ")} ' if i % 5 == 3 else cliente
        fila = [celda_numero, celda_fecha, celda_cliente, celda_total, 'Anulada' if numero == ANULADA else 'Emitida']
        hoja.append(fila)
        if numero == DUPLICADA:
            hoja.append(fila)
        if i == 44:
            hoja.append([])
    hoja.append([])
    hoja.append(['TOTAL', None, None, sum(t for _, _, t in facturas.values()) / 100])

    for (celda,) in hoja.iter_rows(min_row=6, min_col=2, max_col=2):
        if isinstance(celda.value, datetime):
            celda.number_format = 'DD/MM/YYYY'
    for (celda,) in hoja.iter_rows(min_row=6, min_col=4, max_col=4):
        if isinstance(celda.value, float):
            celda.number_format = '#,##0.00'
    for letra, ancho in zip('ABCDE', (14, 15, 34, 13, 10)):
        hoja.column_dimensions[letra].width = ancho
    libro.save(ruta)


def _escribir_banco(ruta: Path, movimientos: list[tuple[date, str, int, int]], rng: random.Random) -> None:
    libro = Workbook()
    hoja = libro.active
    hoja.title = 'Movimientos'
    hoja.append(['Banco Demo'])
    hoja.append([f'Cuenta corriente ****4821 · {EMPRESA}'])
    hoja.append([f'Movimientos del {INICIO:%d/%m/%Y} al {CORTE:%d/%m/%Y}'])
    hoja.append([])
    hoja.append(['Fecha', 'Descripción', 'Referencia', 'Cargos', 'Abonos', 'Saldo'])
    saldo = 1_254_033
    hoja.append([f'{INICIO:%d/%m/%Y}', 'SALDO INICIAL', None, None, None, saldo / 100])
    for k, (fecha, descripcion, cargo, abono) in enumerate(movimientos):
        saldo += abono - cargo
        celda_fecha: object = datetime(fecha.year, fecha.month, fecha.day) if k % 5 == 0 else f'{fecha:%d/%m/%Y}'
        celda_abono: object = (f'{abono / 100:,.2f}' if k % 6 == 0 else abono / 100) if abono else None
        hoja.append([celda_fecha, descripcion, str(rng.randint(10_000_000, 99_999_999)),
                     cargo / 100 if cargo else None, celda_abono, saldo / 100])
    for (celda,) in hoja.iter_rows(min_row=6, min_col=1, max_col=1):
        if isinstance(celda.value, datetime):
            celda.number_format = 'DD/MM/YYYY'
    for letra, ancho in zip('ABCDEF', (12, 40, 12, 12, 12, 13)):
        hoja.column_dimensions[letra].width = ancho
    libro.save(ruta)


def generar(carpeta: Path | str) -> tuple[Path, Path]:
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    rng = random.Random(2026)
    facturas = _facturas(rng)
    movimientos = _movimientos(rng, facturas)
    abonos_sueltos = {31_240, 13_725}
    assert not abonos_sueltos & {t for _, _, t in facturas.values()}, 'un abono suelto coincide con una factura'
    ruta_facturas, ruta_banco = carpeta / 'facturas.xlsx', carpeta / 'banco.xlsx'
    _escribir_facturas(ruta_facturas, facturas)
    _escribir_banco(ruta_banco, movimientos, rng)
    return ruta_facturas, ruta_banco


if __name__ == '__main__':
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent / 'ejemplos'
    for ruta in generar(destino):
        print(ruta)
