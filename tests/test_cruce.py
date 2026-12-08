from datetime import date

from conciliacion.cruce import conciliar, facturas_citadas
from conciliacion.limpieza import Factura, Movimiento
from conciliacion.tablas import puntos_a_revisar, resumir


def factura(clave: int, dia: int, total: int, cliente: str = 'Cliente') -> Factura:
    return Factura(clave, f'F-{clave:06d}', clave, date(2026, 11, dia), cliente, total)


def abono(fila: int, dia: int, monto: int, descripcion: str = 'TRANSF RECIBIDA', referencia: str = '') -> Movimiento:
    return Movimiento(fila, date(2026, 11, dia), descripcion, referencia, monto)


def test_lee_las_formas_comunes_de_citar_facturas():
    casos = {
        'PAGO FACT 1045': [1045], 'DEP CHEQUE F-1046': [1046], 'ABONO FACTURA #1050': [1050],
        'PAGO FAC.0987': [987], 'PAGO FACTS 1020 Y 1021': [1020, 1021], 'facturas 7, 8/9': [7, 8, 9],
        'TRANSF RECIBIDA 0045123': [], 'DEPOSITO EN EFECTIVO AG. CENTRO': [], 'PAGO FACT 12 RET 1%': [12],
    }
    for texto, esperado in casos.items():
        assert facturas_citadas(abono(1, 1, 100, texto)) == esperado, texto
    assert facturas_citadas(abono(1, 1, 100, 'TRANSF', referencia='FACT 33')) == [33]


def test_por_referencia_incluye_un_pago_para_varias_facturas():
    r = conciliar([factura(1, 2, 10000), factura(2, 3, 5000), factura(3, 3, 2500)],
                  [abono(10, 8, 15000, 'PAGO FACTS 1 Y 2'), abono(11, 9, 2501, 'PAGO FACT 3')])
    assert [(c.factura.clave, c.metodo, c.movimiento.fila) for c in r.conciliados] == [
        (1, 'Referencia', 10), (2, 'Referencia', 10), (3, 'Referencia', 11),  # un centavo de tolerancia
    ]
    assert r.conciliados[0].nota == 'Un solo pago para 2 facturas.'
    assert r.conciliados[0].dias_para_pagar == 6
    assert not (r.pendientes or r.diferencias or r.sin_identificar)


def test_monto_distinto_con_referencia_es_una_diferencia():
    r = conciliar([factura(1, 2, 11300)], [abono(10, 8, 11200, 'PAGO FACT 1 RET IVA')])
    [d] = r.diferencias
    assert (d.esperado, d.movimiento.abono, d.diferencia) == (11300, 11200, -100)
    assert not (r.conciliados or r.pendientes)


def test_sin_referencia_cruza_por_monto_exacto_dentro_de_la_tolerancia():
    facturas = [factura(1, 2, 4000), factura(2, 2, 5000), factura(3, 10, 6000)]
    movimientos = [
        abono(10, 7, 4000),  # 5 días: sí
        abono(11, 8, 5000),  # 6 días: no
        abono(12, 9, 6000),  # antes de la factura: no
    ]
    r = conciliar(facturas, movimientos, tolerancia_dias=5, corte=date(2026, 12, 5))
    assert [(c.factura.clave, c.metodo) for c in r.conciliados] == [(1, 'Monto y fecha')]
    assert [f.clave for f in r.pendientes] == [2, 3]
    assert [s.movimiento.fila for s in r.sin_identificar] == [11, 12]
    assert r.antiguedad(r.pendientes[0]) == 33


def test_dos_facturas_iguales_y_un_pago_queda_por_confirmar():
    r = conciliar([factura(1, 2, 4000), factura(2, 2, 4000)], [abono(10, 4, 4000)])
    [c] = r.conciliados
    assert c.factura.clave == 1
    assert c.nota.startswith('Confirmar')
    assert r.a_confirmar == [c]
    assert [f.clave for f in r.pendientes] == [2]


def test_prefiere_el_pago_mas_cercano_en_fecha():
    r = conciliar([factura(1, 2, 4000), factura(2, 6, 4000)], [abono(10, 3, 4000), abono(11, 7, 4000)])
    assert [(c.factura.clave, c.movimiento.fila) for c in r.conciliados] == [(1, 10), (2, 11)]


def test_explica_por_que_un_abono_no_se_identifico():
    r = conciliar([factura(10, 2, 4000)],
                  [abono(1, 3, 4000, 'PAGO FACT 10'), abono(2, 9, 4000, 'PAGO FACT 10'),
                   abono(3, 4, 3124, 'PAGO FACT 0987'), abono(4, 5, 1375, 'DEPOSITO')])
    assert [s.nota for s in r.sin_identificar] == [
        'Cita la factura 0987, que no está en el archivo de facturas.',
        'Sin referencia y ninguna factura pendiente tiene ese monto.',
        'Cita F-000010, que ya tenía su pago. ¿Pago doble?',
    ]


def test_el_resumen_suma_lo_mismo_que_lo_facturado():
    facturas = [factura(1, 2, 10000), factura(2, 3, 5000), factura(3, 4, 2000), factura(4, 15, 999)]
    r = conciliar(facturas, [abono(1, 6, 10000, 'FACT 1'), abono(2, 6, 4000, 'FACT 2'), abono(3, 7, 777)],
                  corte=date(2026, 12, 10))
    resumen = resumir(r)
    assert resumen.facturado == 17999
    assert resumen.conciliado + resumen.esperado_con_diferencia + resumen.pendiente == resumen.facturado
    assert (resumen.diferencia, resumen.vencidas, resumen.vencido) == (-1000, 1, 2000)
    assert puntos_a_revisar(resumen, []) == [
        '1 factura se pagó con un monto distinto: llegaron $10.00 de menos.',
        '1 factura lleva más de 30 días sin pago ($20.00).',
        '1 abono del banco ($7.77) no se pudo asociar a ninguna factura.',
    ]


def test_sin_problemas():
    r = conciliar([factura(1, 2, 100)], [abono(1, 3, 100, 'FACT 1')])
    assert puntos_a_revisar(resumir(r), []) == ['Todo cuadra: cada factura tiene su pago y cada abono su factura.']
