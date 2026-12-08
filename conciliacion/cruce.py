"""Cruce de facturas con los abonos del banco.

1. **Por referencia.** Si la descripción o la referencia del abono cita uno o
   varios números de factura ("PAGO FACT 1045", "F-1046", "FACTS 1050 Y 1051"),
   se comparan con el total de esas facturas. Si cuadra, quedan conciliadas; si
   no, el pago va a *diferencias* (retenciones, pagos parciales, errores).
2. **Por monto y fecha.** Los abonos sin referencia se cruzan con facturas del
   mismo monto exacto pagadas entre 0 y `tolerancia_dias` días después de
   emitidas; primero los pares más cercanos en fecha. Si había más de una
   factura posible, el cruce queda marcado para confirmarlo.
3. Lo que sobra son **facturas pendientes de cobro** y **abonos sin identificar**.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass
from datetime import date

from .limpieza import Factura, Movimiento

TOLERANCIA_CENTAVOS = 1  # redondeos de un centavo en pagos con referencia

CITA_DE_FACTURA = re.compile(
    r'\b(?:FACTURAS?|FACTS?|FAC|F)\b\s*[#.:\-]?\s*(\d{1,8}(?:\s*(?:,|/|&|-|\bY\b)\s*\d{1,8})*)',
    re.IGNORECASE,
)


def _citas(movimiento: Movimiento) -> list[str]:
    """Números de factura tal como están escritos en el banco ('0987'), sin repetir."""
    citas: list[str] = []
    for texto in (movimiento.descripcion, movimiento.referencia):
        for cita in CITA_DE_FACTURA.finditer(texto):
            citas += [n for n in re.findall(r'\d+', cita.group(1)) if n not in citas]
    return citas


def facturas_citadas(movimiento: Movimiento) -> list[int]:
    """Números de factura que aparecen en la descripción o la referencia, sin repetir."""
    return list(dict.fromkeys(int(n) for n in _citas(movimiento)))


@dataclass(frozen=True)
class Conciliado:
    factura: Factura
    movimiento: Movimiento
    metodo: str  # 'Referencia' o 'Monto y fecha'
    nota: str = ''

    @property
    def dias_para_pagar(self) -> int:
        return (self.movimiento.fecha - self.factura.fecha).days


@dataclass(frozen=True)
class Diferencia:
    facturas: tuple[Factura, ...]
    movimiento: Movimiento

    @property
    def esperado(self) -> int:
        return sum(f.total for f in self.facturas)

    @property
    def diferencia(self) -> int:
        """Negativa si pagaron de menos."""
        return self.movimiento.abono - self.esperado


@dataclass(frozen=True)
class SinIdentificar:
    movimiento: Movimiento
    nota: str = ''


@dataclass
class Resultado:
    conciliados: list[Conciliado]
    diferencias: list[Diferencia]
    pendientes: list[Factura]
    sin_identificar: list[SinIdentificar]
    corte: date
    tolerancia_dias: int

    def antiguedad(self, factura: Factura) -> int:
        return (self.corte - factura.fecha).days

    @property
    def a_confirmar(self) -> list[Conciliado]:
        return [c for c in self.conciliados if c.nota.startswith('Confirmar')]


def conciliar(facturas: list[Factura], movimientos: list[Movimiento], tolerancia_dias: int = 5,
              corte: date | None = None) -> Resultado:
    existentes = {f.clave: f for f in facturas}
    libres = dict(existentes)  # facturas que aún no tienen pago
    conciliados: list[Conciliado] = []
    diferencias: list[Diferencia] = []
    restantes: list[Movimiento] = []

    # 1. Por referencia
    for mov in sorted(movimientos, key=lambda m: (m.fecha, m.fila)):
        claves = [c for c in facturas_citadas(mov) if c in libres]
        if not claves:
            restantes.append(mov)
            continue
        grupo = tuple(libres.pop(c) for c in claves)
        esperado = sum(f.total for f in grupo)
        if abs(mov.abono - esperado) <= TOLERANCIA_CENTAVOS:
            nota = f'Un solo pago para {len(grupo)} facturas.' if len(grupo) > 1 else ''
            conciliados.extend(Conciliado(f, mov, 'Referencia', nota) for f in grupo)
        else:
            diferencias.append(Diferencia(grupo, mov))

    # 2. Por monto exacto y fecha cercana
    pares = [
        (dias, mov.fecha, mov.fila, fac.fila, mov, fac)
        for mov in restantes
        for fac in libres.values()
        if fac.total == mov.abono and 0 <= (dias := (mov.fecha - fac.fecha).days) <= tolerancia_dias
    ]
    pares.sort(key=lambda p: p[:4])
    opciones_mov = Counter(p[4].fila for p in pares)
    opciones_fac = Counter(p[5].clave for p in pares)
    usados: set[int] = set()
    for _, _, _, _, mov, fac in pares:
        if mov.fila in usados or fac.clave not in libres:
            continue
        usados.add(mov.fila)
        del libres[fac.clave]
        dudoso = opciones_mov[mov.fila] > 1 or opciones_fac[fac.clave] > 1
        nota = ('Confirmar: había otra factura o pago con el mismo monto y fechas cercanas.' if dudoso
                else 'Sin referencia en el banco; coincide el monto exacto.')
        conciliados.append(Conciliado(fac, mov, 'Monto y fecha', nota))

    # 3. Lo que sobra
    sin_identificar = []
    for mov in restantes:
        if mov.fila in usados:
            continue
        citas = _citas(mov)
        pagadas = list(dict.fromkeys(existentes[int(c)].numero for c in citas if int(c) in existentes))
        ajenas = [c for c in citas if int(c) not in existentes]
        if pagadas:
            ya = 'que ya tenía su pago' if len(pagadas) == 1 else 'que ya tenían su pago'
            nota = f'Cita {", ".join(pagadas)}, {ya}. ¿Pago doble?'
        elif ajenas:
            cual = 'la factura' if len(ajenas) == 1 else 'las facturas'
            esta = 'no está' if len(ajenas) == 1 else 'no están'
            nota = f'Cita {cual} {", ".join(ajenas)}, que {esta} en el archivo de facturas.'
        else:
            nota = 'Sin referencia y ninguna factura pendiente tiene ese monto.'
        sin_identificar.append(SinIdentificar(mov, nota))

    if corte is None:
        fechas = [m.fecha for m in movimientos] or [f.fecha for f in facturas] or [date.today()]
        corte = max(fechas)
    return Resultado(
        conciliados=sorted(conciliados, key=lambda c: (c.factura.fecha, c.factura.clave)),
        diferencias=diferencias,
        pendientes=sorted(libres.values(), key=lambda f: (f.fecha, f.clave)),
        sin_identificar=sin_identificar,
        corte=corte,
        tolerancia_dias=tolerancia_dias,
    )
