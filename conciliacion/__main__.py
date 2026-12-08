"""python -m conciliacion facturas.xlsx banco.xlsx [--salida carpeta] [--empresa "..."]"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from .cruce import conciliar
from .excel import generar_excel
from .limpieza import ErrorDeArchivo, limpiar_banco, limpiar_facturas
from .pdf import generar_pdf
from .tablas import dinero, resumir


def _fecha_iso(texto: str) -> date:
    try:
        return date.fromisoformat(texto)
    except ValueError as error:
        raise argparse.ArgumentTypeError('usa el formato AAAA-MM-DD, por ejemplo 2026-12-05') from error


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog='python -m conciliacion',
        description='Concilia el reporte de ventas con los abonos del banco y genera un PDF y un Excel.',
    )
    parser.add_argument('facturas', type=Path, help='Excel con las facturas emitidas')
    parser.add_argument('banco', type=Path, help='Excel con los movimientos del banco')
    parser.add_argument('--salida', type=Path, default=Path('salida'), help='carpeta de los reportes (salida)')
    parser.add_argument('--empresa', default='', help='nombre que aparece en el reporte')
    parser.add_argument('--tolerancia', type=int, default=5,
                        help='días máximos entre factura y pago para cruzar abonos sin referencia (5)')
    parser.add_argument('--corte', type=_fecha_iso,
                        help='fecha para calcular los días sin pago, AAAA-MM-DD (por defecto, el último abono)')
    args = parser.parse_args(argv)

    try:
        facturas, bitacora_facturas = limpiar_facturas(args.facturas)
        movimientos, bitacora_banco = limpiar_banco(args.banco)
    except ErrorDeArchivo as error:
        print(f'Error: {error}', file=sys.stderr)
        return 2

    resultado = conciliar(facturas, movimientos, args.tolerancia, args.corte)
    bitacoras = [bitacora_facturas, bitacora_banco]
    args.salida.mkdir(parents=True, exist_ok=True)
    base = args.salida / f'conciliacion-{resultado.corte:%Y-%m-%d}'
    try:
        pdf = generar_pdf(resultado, bitacoras, base.with_suffix('.pdf'), args.empresa)
        excel = generar_excel(resultado, bitacoras, base.with_suffix('.xlsx'), args.empresa)
    except PermissionError as error:
        print(f'Error: no pude escribir {error.filename}. ¿Está abierto en Excel o en el visor de PDF? '
              'Ciérralo y vuelve a intentar.', file=sys.stderr)
        return 3

    r = resumir(resultado)
    print(f'Facturas: {r.facturas} por {dinero(r.facturado)}')
    print(f'  conciliadas:     {r.conciliadas:>3}  {dinero(r.conciliado):>12}')
    print(f'  con diferencia:  {r.con_diferencia:>3}  {dinero(r.esperado_con_diferencia):>12}')
    print(f'  pendientes:      {r.pendientes:>3}  {dinero(r.pendiente):>12}')
    print(f'Abonos sin identificar: {r.sin_identificar} por {dinero(r.sin_identificar_monto)}')
    print(f'Filas omitidas al limpiar: {sum(len(b.notas) for b in bitacoras)}')
    print(f'\nReportes:\n  {pdf}\n  {excel}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
