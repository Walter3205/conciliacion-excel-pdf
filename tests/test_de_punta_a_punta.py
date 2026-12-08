from datetime import date

import pytest
from openpyxl import load_workbook

from conciliacion.__main__ import main
from conciliacion.cruce import conciliar
from conciliacion.excel import generar_excel
from conciliacion.limpieza import limpiar_banco, limpiar_facturas
from conciliacion.pdf import generar_pdf
from conciliacion.tablas import resumir
from generar_ejemplos import ESPERADO, generar


@pytest.fixture(scope='module')
def ejemplos(tmp_path_factory):
    return generar(tmp_path_factory.mktemp('ejemplos'))


@pytest.fixture(scope='module')
def conciliacion(ejemplos):
    ruta_facturas, ruta_banco = ejemplos
    facturas, bitacora_facturas = limpiar_facturas(ruta_facturas)
    movimientos, bitacora_banco = limpiar_banco(ruta_banco)
    return conciliar(facturas, movimientos), [bitacora_facturas, bitacora_banco]


def test_los_ejemplos_dan_lo_que_se_preparo(conciliacion):
    resultado, (bitacora_facturas, bitacora_banco) = conciliacion
    resumen = resumir(resultado)
    assert {
        'facturas': resumen.facturas, 'conciliadas': resumen.conciliadas, 'con_diferencia': resumen.con_diferencia,
        'pendientes': resumen.pendientes, 'sin_identificar': resumen.sin_identificar,
        'a_confirmar': resumen.a_confirmar, 'notas_facturas': len(bitacora_facturas.notas),
        'notas_banco': len(bitacora_banco.notas), 'cargos': bitacora_banco.ignoradas,
    } == ESPERADO
    assert resumen.conciliado + resumen.esperado_con_diferencia + resumen.pendiente == resumen.facturado
    assert resultado.corte == date(2026, 12, 5)
    assert {f.numero for f in resultado.pendientes} >= {'F-001003', 'F-001041'}  # 'f-1041 ' uniformado
    assert sorted(d.facturas[0].numero for d in resultado.diferencias) == ['F-001033', 'F-001047']


def test_genera_el_pdf_y_el_excel(conciliacion, tmp_path):
    resultado, bitacoras = conciliacion
    pdf = generar_pdf(resultado, bitacoras, tmp_path / 'r.pdf', 'Empresa Demo')
    assert pdf.read_bytes().startswith(b'%PDF')

    excel = generar_excel(resultado, bitacoras, tmp_path / 'r.xlsx', 'Empresa Demo')
    libro = load_workbook(excel)
    assert libro.sheetnames == ['Resumen', 'Conciliados', 'Diferencias', 'Pendientes', 'Abonos sin identificar',
                                'Limpieza']
    assert libro['Conciliados'].max_row == 1 + ESPERADO['conciliadas']
    assert libro['Pendientes'].max_row == 1 + ESPERADO['pendientes']
    assert libro['Conciliados']['D2'].number_format == '"$"#,##0.00;-"$"#,##0.00'
    assert libro['Resumen']['A5'].value == 'Facturado'


def test_linea_de_comandos(ejemplos, tmp_path, capsys):
    ruta_facturas, ruta_banco = ejemplos
    assert main([str(ruta_facturas), str(ruta_banco), '--salida', str(tmp_path), '--corte', '2026-12-31']) == 0
    salida = capsys.readouterr().out
    assert f'conciliadas:      {ESPERADO["conciliadas"]}' in salida
    assert (tmp_path / 'conciliacion-2026-12-31.pdf').exists()
    assert (tmp_path / 'conciliacion-2026-12-31.xlsx').exists()


def test_linea_de_comandos_con_un_archivo_que_no_existe(ejemplos, tmp_path, capsys):
    assert main([str(tmp_path / 'no.xlsx'), str(ejemplos[1])]) == 2
    assert 'No existe el archivo' in capsys.readouterr().err
