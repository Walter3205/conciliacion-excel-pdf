from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

from conciliacion.limpieza import (ErrorDeArchivo, a_centavos, a_fecha, limpiar_banco, limpiar_facturas,
                                   limpiar_nombre, normalizar)


def excel(ruta: Path, filas: list[list[object]]) -> Path:
    libro = Workbook()
    for fila in filas:
        libro.active.append(fila)
    libro.save(ruta)
    return ruta


@pytest.mark.parametrize('valor, esperado', [
    (datetime(2026, 11, 5, 10, 30), (date(2026, 11, 5), False)),
    (date(2026, 11, 5), (date(2026, 11, 5), False)),
    ('05/11/2026', (date(2026, 11, 5), True)),  # día/mes/año
    (' 2026-11-05 ', (date(2026, 11, 5), True)),
    (46331, (date(2026, 11, 5), True)),  # número de serie de Excel
    ('31/11/2026', (None, False)),  # no existe
    ('pendiente', (None, False)),
    (None, (None, False)),
    (12.5, (None, False)),
])
def test_fechas(valor, esperado):
    assert a_fecha(valor) == esperado


@pytest.mark.parametrize('valor, esperado', [
    (1234.5, (123450, False)),
    (0.1 + 0.2, (30, False)),  # sin errores de coma flotante
    ('$1,234.50', (123450, True)),
    (' 245.00 ', (24500, True)),
    ('USD 80', (8000, True)),
    ('1234,5', (123450, True)),  # coma decimal
    ('(25.00)', (-2500, True)),
    ('1,234,567.891', (123456789, True)),
    ('abc', (None, False)),
    ('', (None, False)),
    (True, (None, False)),
])
def test_montos(valor, esperado):
    assert a_centavos(valor) == esperado


def test_nombres_y_encabezados():
    assert limpiar_nombre('  FERRETERÍA  EL TORNILLO ') == 'Ferretería El Tornillo'
    assert limpiar_nombre('comercial brisa norte s.a. de c.v.') == 'Comercial Brisa Norte S.A. de C.V.'
    assert limpiar_nombre('Librería Punto y Coma') == 'Librería Punto y Coma'  # ya estaba bien
    assert normalizar(' N° Factura ') == 'n factura'
    assert normalizar('Descripción') == 'descripcion'


def test_facturas_encuentra_encabezados_y_omite_lo_que_no_es_factura(tmp_path):
    ruta = excel(tmp_path / 'ventas.xlsx', [
        ['Mi empresa'],
        ['Reporte de ventas'],
        [],
        ['Nº Factura', 'Fecha emisión', 'Razón social', 'Total ($)', 'Estado'],
        ['F-000001', '02/11/2026', 'CLIENTE UNO', '$100.00', 'Emitida'],
        ['F-000002', datetime(2026, 11, 3), 'Cliente Dos', 50, 'ANULADA'],
        [],
        ['f-3 ', 46331, 'Cliente Tres', 75.5, None],
        ['F-000001', '02/11/2026', 'Cliente Uno', 100, 'Emitida'],  # duplicada
        ['F-000004', '2/13/2026', 'Cliente Cuatro', 10, None],  # mes 13
        ['F-000005', '04/11/2026', 'Cliente Cinco', 'gratis', None],
        ['F-000003', '05/11/2026', 'Otro', 20, None],  # mismo número, otros datos
        ['TOTAL', None, None, 355.5],
    ])
    facturas, bitacora = limpiar_facturas(ruta)

    assert bitacora.fila_encabezado == 4
    assert [(f.numero, f.clave, f.fecha, f.cliente, f.total) for f in facturas] == [
        ('F-000001', 1, date(2026, 11, 2), 'Cliente Uno', 10000),
        ('F-000003', 3, date(2026, 11, 5), 'Cliente Tres', 7550),  # número uniformado
    ]
    assert [(n.fila, n.motivo) for n in bitacora.notas] == [
        (6, 'Factura anulada'),
        (9, 'Fila duplicada'),
        (10, 'Fecha no reconocida'),
        (11, 'Total no válido'),
        (12, 'Número repetido con otros datos'),
        (13, 'Fila de totales'),
    ]
    assert 'ya estaba en la fila 5' in bitacora.notas[1].detalle


def test_banco_deja_solo_abonos(tmp_path):
    ruta = excel(tmp_path / 'banco.xlsx', [
        ['Banco'],
        ['Fecha', 'Concepto', 'Ref.', 'Débitos', 'Créditos', 'Saldo'],
        ['01/11/2026', 'SALDO INICIAL', None, None, None, 1000],
        ['02/11/2026', 'PAGO FACT 1', '123', None, '1,000.00', 2000],
        ['03/11/2026', 'COMISION', None, 5, None, 1995],
        ['xx', 'PAGO FACT 2', None, None, 50, 2045],
        ['04/11/2026', 'SIN MONTO', None, None, None, 2045],
    ])
    movimientos, bitacora = limpiar_banco(ruta)
    assert [(m.fila, m.fecha, m.descripcion, m.referencia, m.abono) for m in movimientos] == [
        (4, date(2026, 11, 2), 'PAGO FACT 1', '123', 100000),
    ]
    assert bitacora.ignoradas == 1
    assert [n.motivo for n in bitacora.notas] == ['Fecha no reconocida', 'Movimiento sin monto']


def test_banco_con_una_sola_columna_de_monto(tmp_path):
    ruta = excel(tmp_path / 'banco.xlsx', [
        ['Fecha', 'Descripción', 'Monto'],
        [datetime(2026, 11, 2), 'PAGO FACT 1', 25],
        [datetime(2026, 11, 3), 'COMISION', -3],
    ])
    movimientos, bitacora = limpiar_banco(ruta)
    assert [m.abono for m in movimientos] == [2500]
    assert bitacora.ignoradas == 1


def test_errores_con_mensaje_claro(tmp_path):
    with pytest.raises(ErrorDeArchivo, match='No existe'):
        limpiar_facturas(tmp_path / 'no-existe.xlsx')
    (tmp_path / 'texto.xlsx').write_text('esto no es un Excel')
    with pytest.raises(ErrorDeArchivo, match='No pude abrir texto.xlsx'):
        limpiar_facturas(tmp_path / 'texto.xlsx')
    sin_total = excel(tmp_path / 'sin-total.xlsx', [['Factura', 'Fecha', 'Cliente'], ['F-1', '01/11/2026', 'X']])
    with pytest.raises(ErrorDeArchivo, match='número de factura, fecha, cliente, total'):
        limpiar_facturas(sin_total)
