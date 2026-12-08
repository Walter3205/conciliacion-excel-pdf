"""Lectura y limpieza de los dos archivos de Excel.

Los reportes que exportan los sistemas y la banca en línea casi nunca vienen
listos: tienen títulos encima de los encabezados, fechas y montos escritos como
texto, filas en blanco, filas de totales, duplicados y facturas anuladas. Este
módulo los convierte en listas de `Factura` y `Movimiento` limpias y deja una
nota de cada fila que descarta, con su número de fila en Excel.
"""

from __future__ import annotations

import math
import numbers
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field, replace
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import load_workbook


class ErrorDeArchivo(Exception):
    """El archivo no se puede usar; el mensaje está escrito para quien lo usa."""


@dataclass(frozen=True)
class Nota:
    archivo: str
    fila: int
    motivo: str
    detalle: str


@dataclass(frozen=True)
class Factura:
    fila: int
    numero: str
    clave: int  # número de la factura sin prefijo ni ceros: F-001045 -> 1045
    fecha: date
    cliente: str
    total: int  # centavos


@dataclass(frozen=True)
class Movimiento:
    fila: int
    fecha: date
    descripcion: str
    referencia: str
    abono: int  # centavos


@dataclass
class Bitacora:
    """Lo que pasó al limpiar un archivo."""

    archivo: str
    fila_encabezado: int = 0
    notas: list[Nota] = field(default_factory=list)
    correcciones: int = 0  # celdas convertidas: texto a fecha o a número, nombres
    ignoradas: int = 0  # filas válidas que no aplican (cargos del banco)

    def nota(self, fila: int, motivo: str, detalle: str) -> None:
        self.notas.append(Nota(self.archivo, fila, motivo, detalle))

    def fecha(self, valor: object) -> date | None:
        fecha, convertida = a_fecha(valor)
        self.correcciones += convertida
        return fecha

    def monto(self, valor: object) -> int | None:
        centavos, convertido = a_centavos(valor)
        self.correcciones += convertido
        return centavos


# --- Conversión de celdas ---------------------------------------------------

EPOCA_EXCEL = date(1899, 12, 30)
FORMATOS_FECHA = (
    '%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y', '%d/%m/%y', '%Y-%m-%d',
    '%d/%m/%Y %H:%M', '%d/%m/%Y %H:%M:%S', '%Y-%m-%d %H:%M:%S',
)


def es_vacio(valor: object) -> bool:
    if valor is None:
        return True
    if isinstance(valor, str):
        return not valor.strip()
    return isinstance(valor, float) and math.isnan(valor)


def normalizar(valor: object) -> str:
    """'  N° Factura ' -> 'n factura'; 'Descripción' -> 'descripcion'."""
    sin_tildes = unicodedata.normalize('NFKD', str(valor)).encode('ascii', 'ignore').decode()
    return re.sub(r'[^a-z0-9]+', ' ', sin_tildes.lower()).strip()


def a_texto(valor: object) -> str:
    if es_vacio(valor):
        return ''
    if isinstance(valor, numbers.Real) and not isinstance(valor, bool) and float(valor).is_integer():
        return str(int(valor))  # 1045.0 -> '1045'
    return re.sub(r'\s+', ' ', str(valor)).strip()


def a_fecha(valor: object) -> tuple[date | None, bool]:
    """Devuelve la fecha y si hubo que convertirla. Las fechas en texto se leen día/mes/año."""
    if isinstance(valor, datetime):
        return valor.date(), False
    if isinstance(valor, date):
        return valor, False
    if isinstance(valor, bool) or es_vacio(valor):
        return None, False
    if isinstance(valor, numbers.Real):
        # Fecha guardada como número de serie de Excel (45966 = 05/11/2025).
        if 20000 <= float(valor) <= 80000:
            return EPOCA_EXCEL + timedelta(days=int(valor)), True
        return None, False
    if isinstance(valor, str):
        texto = valor.strip()
        for formato in FORMATOS_FECHA:
            try:
                return datetime.strptime(texto, formato).date(), True
            except ValueError:
                pass
    return None, False


def _a_centavos(texto: str) -> int:
    return int((Decimal(texto) * 100).quantize(Decimal(1), rounding=ROUND_HALF_UP))


def a_centavos(valor: object) -> tuple[int | None, bool]:
    """Devuelve el monto en centavos y si hubo que convertirlo desde texto.

    Acepta '$1,234.50', ' 245.00 ', '1234,5', '(25.00)' y 'USD 80'.
    """
    if isinstance(valor, bool) or es_vacio(valor):
        return None, False
    if isinstance(valor, numbers.Real):
        return _a_centavos(repr(float(valor))), False
    if not isinstance(valor, str):
        return None, False
    texto = re.sub(r'\s+|\$|USD', '', valor.upper())
    negativo = texto.startswith('-') or (texto.startswith('(') and texto.endswith(')'))
    texto = texto.strip('()-')
    if re.fullmatch(r'\d{1,3}(,\d{3})+(\.\d+)?', texto):
        texto = texto.replace(',', '')  # separador de miles
    elif re.fullmatch(r'\d+,\d{1,2}', texto):
        texto = texto.replace(',', '.')  # coma decimal
    if not re.fullmatch(r'\d+(\.\d+)?', texto):
        return None, False
    centavos = _a_centavos(texto)
    return (-centavos if negativo else centavos), True


CONECTORES = {'de', 'del', 'y', 'e'}


def limpiar_nombre(valor: object) -> str:
    """Quita espacios de más y corrige nombres escritos todo en mayúsculas o minúsculas."""
    texto = a_texto(valor)
    if not (texto.isupper() or texto.islower()):
        return texto
    palabras = []
    for i, palabra in enumerate(texto.split(' ')):
        if '.' in palabra:
            palabras.append(palabra.upper())  # S.A., C.V.
        elif i > 0 and palabra.lower() in CONECTORES:
            palabras.append(palabra.lower())
        else:
            palabras.append(palabra.capitalize())
    return ' '.join(palabras)


# --- Lectura de la tabla ----------------------------------------------------

Alias = dict[str, tuple[str, ...]]


def leer_tabla(ruta: Path, alias: Alias, obligatorias: tuple[tuple[str, ...], ...], bitacora: Bitacora) -> list[dict[str, object]]:
    """Busca la fila de encabezados en las primeras 30 y devuelve las filas siguientes.

    Cada fila es un diccionario {campo: valor} con la clave '_fila' (número de fila en Excel).
    `obligatorias` lista grupos de campos: de cada grupo debe existir al menos uno.
    """
    if not ruta.exists():
        raise ErrorDeArchivo(f'No existe el archivo {ruta}.')
    try:
        libro = load_workbook(ruta, data_only=True)
    except Exception as error:  # openpyxl lanza tipos distintos según el daño
        raise ErrorDeArchivo(f'No pude abrir {ruta.name} como Excel (.xlsx): {error}') from error
    hoja = libro.worksheets[0]
    filas = list(hoja.iter_rows(values_only=True))
    for i, fila in enumerate(filas[:30]):
        columnas: dict[str, int] = {}
        for j, celda in enumerate(fila):
            nombre = normalizar(celda) if not es_vacio(celda) else ''
            for campo, nombres in alias.items():
                if nombre in nombres and campo not in columnas:
                    columnas[campo] = j
        if all(any(c in columnas for c in grupo) for grupo in obligatorias):
            bitacora.fila_encabezado = i + 1
            return [
                {'_fila': k + 1, **{campo: (fila[j] if j < len(fila) else None) for campo, j in columnas.items()}}
                for k, fila in enumerate(filas[i + 1:], start=i + 1)
            ]
    necesarias = ', '.join(' o '.join(NOMBRES_DE_CAMPO[c] for c in grupo) for grupo in obligatorias)
    raise ErrorDeArchivo(
        f'No encontré los encabezados en {ruta.name}. Necesito estas columnas: {necesarias}. '
        'Revisa que estén en la primera hoja, dentro de las primeras 30 filas.'
    )


NOMBRES_DE_CAMPO = {
    'numero': 'número de factura', 'fecha': 'fecha', 'cliente': 'cliente', 'total': 'total',
    'descripcion': 'descripción', 'abono': 'abonos', 'monto': 'monto',
}


# --- Facturas ---------------------------------------------------------------

ALIAS_FACTURAS: Alias = {
    'numero': ('factura', 'no factura', 'n factura', 'no de factura', 'n de factura', 'numero factura',
               'numero de factura', 'num factura', 'no documento', 'numero'),
    'fecha': ('fecha', 'fecha emision', 'fecha de emision', 'fecha factura'),
    'cliente': ('cliente', 'nombre cliente', 'nombre del cliente', 'razon social'),
    'total': ('total', 'total factura', 'monto', 'monto total', 'total a pagar', 'importe'),
    'estado': ('estado', 'estatus', 'status'),
}
ANULADAS = {'anulada', 'anulado', 'invalidada', 'invalidado', 'cancelada'}
FILA_DE_TOTALES = re.compile(r'^(total|totales|gran total|suma)\b')


def clave_de_factura(numero: str) -> int | None:
    grupos = re.findall(r'\d+', numero)
    return int(grupos[-1]) if grupos else None


def limpiar_facturas(ruta: Path | str) -> tuple[list[Factura], Bitacora]:
    ruta = Path(ruta)
    bitacora = Bitacora(ruta.name)
    filas = leer_tabla(ruta, ALIAS_FACTURAS, (('numero',), ('fecha',), ('cliente',), ('total',)), bitacora)
    facturas: list[Factura] = []
    vistas: dict[int, Factura] = {}

    for fila in filas:
        n = int(fila['_fila'])
        valores = [v for k, v in fila.items() if k != '_fila']
        if all(es_vacio(v) for v in valores):
            continue
        numero = a_texto(fila['numero']).upper().replace(' ', '')
        clave = clave_de_factura(numero)
        if clave is None:
            if any(FILA_DE_TOTALES.match(normalizar(v)) for v in valores if isinstance(v, str)):
                bitacora.nota(n, 'Fila de totales', 'No es una factura; se omitió.')
            else:
                bitacora.nota(n, 'Sin número de factura', 'Se omitió la fila.')
            continue
        if normalizar(fila.get('estado') or '') in ANULADAS:
            bitacora.nota(n, 'Factura anulada', f'{numero} está anulada; no se espera su pago.')
            continue
        fecha = bitacora.fecha(fila['fecha'])
        if fecha is None:
            bitacora.nota(n, 'Fecha no reconocida', f'{numero}: "{a_texto(fila["fecha"])}". Se omitió la factura.')
            continue
        total = bitacora.monto(fila['total'])
        if total is None or total <= 0:
            bitacora.nota(n, 'Total no válido', f'{numero}: "{a_texto(fila["total"])}". Se omitió la factura.')
            continue
        cliente = limpiar_nombre(fila['cliente'])
        bitacora.correcciones += cliente != fila['cliente']
        factura = Factura(n, numero, clave, fecha, cliente, total)

        anterior = vistas.get(clave)
        if anterior is not None:
            if (anterior.fecha, anterior.total, anterior.cliente) == (fecha, total, cliente):
                bitacora.nota(n, 'Fila duplicada', f'{numero} ya estaba en la fila {anterior.fila}; se contó una vez.')
            else:
                bitacora.nota(n, 'Número repetido con otros datos',
                              f'{numero} también está en la fila {anterior.fila} con otra fecha o monto; '
                              'se usó la primera. Revísalo.')
            continue
        vistas[clave] = factura
        facturas.append(factura)
    return _uniformar_numeros(facturas, bitacora), bitacora


FORMATO_NUMERO = re.compile(r'^([A-Z]*)(-?)(\d+)$')


def _uniformar_numeros(facturas: list[Factura], bitacora: Bitacora) -> list[Factura]:
    """Escribe todos los números como el formato más común del archivo: 'F-1041' -> 'F-001041'."""
    formatos = Counter((m[1], m[2], len(m[3])) for f in facturas if (m := FORMATO_NUMERO.match(f.numero)))
    if not formatos:
        return facturas
    (prefijo, guion, digitos), _ = formatos.most_common(1)[0]
    uniformes = []
    for factura in facturas:
        m = FORMATO_NUMERO.match(factura.numero)
        if m and m[1] == prefijo and len(m[3]) <= digitos and (m[2], len(m[3])) != (guion, digitos):
            factura = replace(factura, numero=f'{prefijo}{guion}{factura.clave:0{digitos}d}')
            bitacora.correcciones += 1
        uniformes.append(factura)
    return uniformes


# --- Banco ------------------------------------------------------------------

ALIAS_BANCO: Alias = {
    'fecha': ('fecha', 'fecha operacion', 'fecha de operacion', 'fecha valor', 'fecha movimiento'),
    'descripcion': ('descripcion', 'concepto', 'detalle', 'descripcion del movimiento'),
    'referencia': ('referencia', 'ref', 'no referencia', 'numero de referencia', 'documento', 'no documento'),
    'cargo': ('cargo', 'cargos', 'debito', 'debitos', 'retiro', 'retiros'),
    'abono': ('abono', 'abonos', 'credito', 'creditos', 'deposito', 'depositos'),
    'monto': ('monto', 'importe', 'valor'),  # una sola columna con signo
}
FILA_DE_SALDO = re.compile(r'^(saldo (inicial|anterior|final|al)|total|totales)\b')


def limpiar_banco(ruta: Path | str) -> tuple[list[Movimiento], Bitacora]:
    """Devuelve solo los abonos (dinero que entra); los cargos se cuentan como ignorados."""
    ruta = Path(ruta)
    bitacora = Bitacora(ruta.name)
    filas = leer_tabla(ruta, ALIAS_BANCO, (('fecha',), ('descripcion',), ('abono', 'monto')), bitacora)
    movimientos: list[Movimiento] = []

    for fila in filas:
        n = int(fila['_fila'])
        valores = [v for k, v in fila.items() if k != '_fila']
        if all(es_vacio(v) for v in valores):
            continue
        descripcion = a_texto(fila['descripcion'])
        if FILA_DE_SALDO.match(normalizar(descripcion)):
            continue  # saldo inicial o final: no es un movimiento
        fecha = bitacora.fecha(fila['fecha'])
        if fecha is None:
            bitacora.nota(n, 'Fecha no reconocida', f'"{descripcion}": "{a_texto(fila["fecha"])}". Se omitió.')
            continue
        if 'abono' in fila:
            abono = bitacora.monto(fila['abono'])
        else:
            monto = bitacora.monto(fila['monto'])
            abono = monto if monto is not None and monto > 0 else None
        if abono is None or abono <= 0:
            if 'monto' in fila or not es_vacio(fila.get('cargo')):
                bitacora.ignoradas += 1  # cargo: no se concilia contra ventas
            else:
                bitacora.nota(n, 'Movimiento sin monto', f'"{descripcion}" no tiene abono ni cargo. Se omitió.')
            continue
        movimientos.append(Movimiento(n, fecha, descripcion, a_texto(fila.get('referencia')), abono))
    return movimientos, bitacora
