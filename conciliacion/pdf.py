"""Reporte en PDF para quien revisa la cobranza (no para quien programa)."""

from __future__ import annotations

from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .cruce import Resultado
from .grafico import grafico_pendiente_por_cliente
from .limpieza import Bitacora
from .tablas import Resumen, dinero, fecha, pendiente_por_cliente, plural, puntos_a_revisar, resumir

ANCHO_PAGINA, ALTO_PAGINA = letter
MARGEN = 18 * mm
ANCHO_UTIL = ANCHO_PAGINA - 2 * MARGEN

TEXTO = colors.HexColor('#191919')
SECUNDARIO = colors.HexColor('#666666')
LINEA = colors.HexColor('#e7e7e7')
EJE = colors.HexColor('#c2c2c2')
FONDO = colors.HexColor('#f6f7f9')
ACENTO = colors.HexColor('#257de0')

ESTILOS = {
    'titulo': ParagraphStyle('titulo', fontName='Helvetica-Bold', fontSize=18, leading=22, textColor=TEXTO),
    'subtitulo': ParagraphStyle('subtitulo', fontName='Helvetica', fontSize=9.5, leading=13, textColor=SECUNDARIO),
    'seccion': ParagraphStyle('seccion', fontName='Helvetica-Bold', fontSize=12, leading=15, textColor=TEXTO,
                              spaceBefore=14, spaceAfter=6, keepWithNext=1),
    'texto': ParagraphStyle('texto', fontName='Helvetica', fontSize=9, leading=12.5, textColor=TEXTO),
    'nota': ParagraphStyle('nota', fontName='Helvetica', fontSize=8.5, leading=11.5, textColor=SECUNDARIO),
    'punto': ParagraphStyle('punto', fontName='Helvetica', fontSize=9.5, leading=13, textColor=TEXTO,
                            leftIndent=10, bulletIndent=0, spaceAfter=3),
    'celda': ParagraphStyle('celda', fontName='Helvetica', fontSize=8.5, leading=10.5, textColor=TEXTO),
    'celda_der': ParagraphStyle('celda_der', fontName='Helvetica', fontSize=8.5, leading=10.5, textColor=TEXTO,
                                alignment=2),
    'encabezado': ParagraphStyle('encabezado', fontName='Helvetica-Bold', fontSize=7.5, leading=9.5,
                                 textColor=SECUNDARIO),
    'encabezado_der': ParagraphStyle('encabezado_der', fontName='Helvetica-Bold', fontSize=7.5, leading=9.5,
                                     textColor=SECUNDARIO, alignment=2),
    'cifra': ParagraphStyle('cifra', fontName='Helvetica-Bold', fontSize=13, leading=16, textColor=TEXTO),
    'etiqueta': ParagraphStyle('etiqueta', fontName='Helvetica', fontSize=7.5, leading=9.5, textColor=SECUNDARIO),
}


def _p(texto: object, estilo: str = 'celda') -> Paragraph:
    return Paragraph(escape(str(texto)), ESTILOS[estilo])


def _tabla(encabezados: list[str], filas: list[list[object]], anchos_mm: list[float],
           derecha: frozenset[int] = frozenset()) -> Table:
    datos = [[_p(t, 'encabezado_der' if i in derecha else 'encabezado') for i, t in enumerate(encabezados)]]
    for fila in filas:
        datos.append([c if isinstance(c, Paragraph) else _p(c, 'celda_der' if i in derecha else 'celda')
                      for i, c in enumerate(fila)])
    tabla = Table(datos, colWidths=[a * mm for a in anchos_mm], repeatRows=1)
    tabla.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LINEBELOW', (0, 0), (-1, 0), 0.8, EJE),
        ('LINEBELOW', (0, 1), (-1, -1), 0.4, LINEA),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ('LEFTPADDING', (0, 0), (-1, -1), 3),
        ('RIGHTPADDING', (0, 0), (-1, -1), 3),
    ]))
    return tabla


def _cifras(resumen: Resumen) -> Table:
    tarjetas = [
        ('Facturado', dinero(resumen.facturado), plural(resumen.facturas, 'factura')),
        ('Conciliado', dinero(resumen.conciliado),
         f'{plural(resumen.conciliadas, "factura")} · {resumen.porcentaje_conciliado:.0f} %'),
        ('Pagado con diferencia', dinero(resumen.esperado_con_diferencia), plural(resumen.con_diferencia, 'factura')),
        ('Pendiente de cobro', dinero(resumen.pendiente), plural(resumen.pendientes, 'factura')),
        ('Abonos sin identificar', dinero(resumen.sin_identificar_monto), plural(resumen.sin_identificar, 'abono')),
    ]
    celdas = [[[_p(etiqueta, 'etiqueta'), _p(cifra, 'cifra'), _p(detalle, 'etiqueta')]
               for etiqueta, cifra, detalle in tarjetas]]
    ancho = ANCHO_UTIL / len(tarjetas)
    tabla = Table(celdas, colWidths=[ancho] * len(tarjetas))
    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), FONDO),
        ('LINEAFTER', (0, 0), (-2, -1), 2, colors.white),  # separación entre tarjetas
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('LEFTPADDING', (0, 0), (-1, -1), 7),
    ]))
    return tabla


def _grafico(resultado: Resultado) -> Image:
    imagen = Image(grafico_pendiente_por_cliente(pendiente_por_cliente(resultado.pendientes)))
    proporcion = imagen.imageHeight / imagen.imageWidth
    imagen.drawWidth = ANCHO_UTIL
    imagen.drawHeight = ANCHO_UTIL * proporcion
    return imagen


def _lienzo_con_pie(pie: str) -> type[canvas.Canvas]:
    """Lienzo que escribe 'Página X de Y' al final, cuando ya se sabe el total."""

    class Lienzo(canvas.Canvas):
        def __init__(self, *args: object, **kwargs: object) -> None:
            super().__init__(*args, **kwargs)
            self._paginas: list[dict] = []

        def showPage(self) -> None:  # noqa: N802 (nombre de reportlab)
            self._paginas.append(dict(self.__dict__))
            self._startPage()

        def save(self) -> None:
            total = len(self._paginas)
            for estado in self._paginas:
                self.__dict__.update(estado)
                self.setFont('Helvetica', 7.5)
                self.setFillColor(SECUNDARIO)
                self.drawString(MARGEN, 11 * mm, pie)
                self.drawRightString(ANCHO_PAGINA - MARGEN, 11 * mm, f'Página {self._pageNumber} de {total}')
                super().showPage()
            super().save()

    return Lienzo


def generar_pdf(resultado: Resultado, bitacoras: list[Bitacora], ruta: Path | str, empresa: str = '',
                generado: date | None = None) -> Path:
    ruta = Path(ruta)
    resumen = resumir(resultado)
    generado = generado or date.today()
    contenido: list = []

    contenido.append(_p('Conciliación de ventas y banco', 'titulo'))
    periodo = (f'Facturas del {fecha(resumen.desde)} al {fecha(resumen.hasta)}' if resumen.desde and resumen.hasta
               else 'Sin facturas')
    linea = ' · '.join(x for x in (empresa, periodo, f'Pagos en el banco hasta el {fecha(resumen.corte)}') if x)
    contenido += [Spacer(1, 3), _p(linea, 'subtitulo'), Spacer(1, 12), _cifras(resumen)]

    contenido.append(_p('Qué revisar', 'seccion'))
    contenido += [Paragraph(escape(punto), ESTILOS['punto'], bulletText='•')
                  for punto in puntos_a_revisar(resumen, bitacoras)]

    if resultado.pendientes:
        contenido.append(_p('Saldo pendiente por cliente', 'seccion'))
        contenido.append(_grafico(resultado))

    if resultado.diferencias:
        contenido.append(_p('Pagos con diferencia', 'seccion'))
        contenido.append(_p('El abono cita la factura, pero el monto no coincide. Suele ser una retención, '
                            'un pago parcial o un error de digitación.', 'nota'))
        contenido.append(Spacer(1, 4))
        contenido.append(_tabla(
            ['Facturas', 'Cliente', 'Facturado', 'Recibido', 'Diferencia', 'Abono en el banco'],
            [[', '.join(f.numero for f in d.facturas), d.facturas[0].cliente, dinero(d.esperado),
              dinero(d.movimiento.abono), dinero(d.diferencia),
              f'{fecha(d.movimiento.fecha)} · {d.movimiento.descripcion}'] for d in resultado.diferencias],
            [30, 40, 22, 22, 22, 44], derecha=frozenset({2, 3, 4}),
        ))

    if resultado.pendientes:
        contenido.append(_p('Facturas pendientes de cobro', 'seccion'))
        pendientes = sorted(resultado.pendientes, key=lambda f: (-resultado.antiguedad(f), f.clave))
        contenido.append(_tabla(
            ['Factura', 'Fecha', 'Cliente', 'Total', 'Días sin pago'],
            [[f.numero, fecha(f.fecha), f.cliente, dinero(f.total), resultado.antiguedad(f)] for f in pendientes],
            [28, 24, 80, 26, 22], derecha=frozenset({3, 4}),
        ))

    if resultado.sin_identificar:
        contenido.append(_p('Abonos sin identificar', 'seccion'))
        contenido.append(_p('Dinero que entró al banco y no corresponde a ninguna factura del período.', 'nota'))
        contenido.append(Spacer(1, 4))
        contenido.append(_tabla(
            ['Fecha', 'Descripción en el banco', 'Monto', 'Por qué no se asoció'],
            [[fecha(s.movimiento.fecha), s.movimiento.descripcion, dinero(s.movimiento.abono), s.nota]
             for s in resultado.sin_identificar],
            [20, 62, 22, 76], derecha=frozenset({2}),
        ))

    if resultado.a_confirmar:
        contenido.append(_p('Cruces por confirmar', 'seccion'))
        contenido.append(_p('Se asociaron por monto y fecha, pero había otra factura posible con el mismo monto.', 'nota'))
        contenido.append(Spacer(1, 4))
        contenido.append(_tabla(
            ['Factura', 'Cliente', 'Total', 'Abono en el banco'],
            [[c.factura.numero, c.factura.cliente, dinero(c.factura.total),
              f'{fecha(c.movimiento.fecha)} · {c.movimiento.descripcion}'] for c in resultado.a_confirmar],
            [28, 62, 24, 66], derecha=frozenset({2}),
        ))

    contenido.append(_p('Limpieza de los archivos', 'seccion'))
    for b in bitacoras:
        partes = [f'encabezados en la fila {b.fila_encabezado}', plural(b.correcciones, 'celda corregida', 'celdas corregidas'),
                  plural(len(b.notas), 'fila omitida', 'filas omitidas')]
        if b.ignoradas:
            partes.append(f'{plural(b.ignoradas, "cargo")} sin efecto en la cobranza')
        contenido.append(Paragraph(f'<b>{escape(b.archivo)}</b>: {escape(", ".join(partes))}.', ESTILOS['texto']))
    notas = [n for b in bitacoras for n in b.notas]
    if notas:
        contenido.append(Spacer(1, 6))
        contenido.append(_tabla(['Archivo', 'Fila', 'Motivo', 'Detalle'],
                                [[n.archivo, n.fila, n.motivo, n.detalle] for n in notas],
                                [30, 12, 40, 98], derecha=frozenset({1})))

    contenido.append(Spacer(1, 12))
    contenido.append(_p(
        f'Celdas corregidas: fechas y montos escritos como texto, números de factura con otro formato, '
        f'y nombres con espacios o mayúsculas de más. '
        f'Los cruces sin referencia aceptan hasta {resultado.tolerancia_dias} días entre la factura y el pago. '
        f'El detalle de las {resumen.conciliadas} facturas conciliadas está en el Excel que acompaña este reporte. '
        f'Generado el {fecha(generado)}.', 'nota'))

    pie = ' · '.join(x for x in ('Conciliación al ' + fecha(resumen.corte), empresa) if x)
    documento = SimpleDocTemplate(str(ruta), pagesize=letter, leftMargin=MARGEN, rightMargin=MARGEN,
                                  topMargin=MARGEN, bottomMargin=20 * mm, title='Conciliación de ventas y banco',
                                  author=empresa or 'Conciliación')
    documento.build(contenido, canvasmaker=_lienzo_con_pie(pie))
    return ruta
