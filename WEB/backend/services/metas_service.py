"""Panel de Metas: ver e ingresar las metas mensuales de cada negocio en las tablas que ya leen las productividades.

NEGOCIOS describe, por negocio, sus secciones (una tabla o una parte de ella) y sus columnas. La pagina se arma con
esa descripcion: para agregar un negocio basta con declararlo aqui.

- Los valores viajan como texto en la unidad en que se ingresan ("35" = 35%); `escala` los lleva a la de la tabla
  (Itau y BIT guardan fracciones: 0.35).
- Un mes sin metas se ofrece con las del ultimo mes anterior, sin guardar nada hasta que se confirma.
- Guardar reemplaza el mes del negocio en una transaccion: actualiza, agrega y quita filas. Quitar = activo 0 donde la
  tabla tiene esa columna. En procuradores_metas no se tocan los logros ni quien los ingreso.
- Los errores impiden guardar; los avisos piden confirmar.
"""
from __future__ import annotations

import hashlib
import logging
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import Callable

import cache
from database import get_connection, run_query
from services import procuradores_service as proc
from services import sth_service as sth
from services._comunes import clean
from services.gm_service import BUCKET_ORDER
from services.sc_tardia_service import METAS_ORDER


logger = logging.getLogger("uvicorn.error")

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
CIEN = Decimal(100)
FRACCION = Decimal("0.01")  # tablas que guardan 0.35 para 35%


class MetasInvalidas(ValueError):
    """Lo ingresado no se puede guardar; el mensaje se muestra tal cual."""


class MetasCambiaron(RuntimeError):
    """Las metas se modificaron en la base desde que se abrio el formulario."""


# ---------------------------------------------------------------- Descripcion de los negocios


@dataclass(frozen=True)
class Col:
    campo: str
    titulo: str
    tipo: str  # opcion | texto | pct | numero | monto
    clave: bool = False
    opciones: tuple[tuple[str, str], ...] = ()  # (valor en la tabla, etiqueta)
    escala: Decimal = Decimal(1)
    decimales: int = 2
    opcional: bool = False
    positivo: bool = False  # una meta en 0 deja el cumplimiento en 0
    compartido: str = ""  # el valor es el mismo en todas las filas con igual valor en esta columna
    derivado: tuple[str, dict[str, str]] | None = None  # (columna de origen, {valor: derivado}); solo lectura
    largo: int = 0
    ayuda: str = ""

    @property
    def es_numero(self) -> bool:
        return self.tipo in ("pct", "numero", "monto")


@dataclass(frozen=True)
class Seccion:
    codigo: str
    titulo: str
    tabla: str
    columnas: tuple[Col, ...]
    periodo_texto: bool = False  # True: CHAR(7) 'YYYY-MM'; False: DATE del dia 1
    constantes: dict[str, object] = field(default_factory=dict)  # columnas fijas de la seccion
    filtro: str = ""  # parte de la tabla que es de esta seccion
    con_activo: bool = True
    opcional: bool = False
    copiar: bool = True  # False: son metas puntuales de un mes, no se proponen para el siguiente
    protege: str = ""  # una fila con esta columna llena no se puede quitar
    descripcion: str = ""

    @property
    def claves(self) -> list[Col]:
        return [c for c in self.columnas if c.clave]

    @property
    def valores(self) -> list[Col]:
        return [c for c in self.columnas if not c.clave and not c.derivado]

    def periodo(self, mes: str) -> str:
        return mes if self.periodo_texto else f"{mes}-01"


@dataclass(frozen=True)
class Negocio:
    codigo: str
    titulo: str
    secciones: tuple[Seccion, ...]
    revisar: Callable[[str, dict[str, list[dict]]], tuple[list[str], list[str]]]  # -> (errores, avisos)
    sugerencias: Callable[[str], dict[str, list[str]]] | None = None  # {campo: valores} para las columnas de texto
    hereda: bool = False  # un mes sin metas usa las del ultimo mes ingresado
    nota: str = ""


def _ops(*valores: str) -> tuple[tuple[str, str], ...]:
    return tuple((v, v) for v in valores)


def _fases(*fases: int) -> tuple[tuple[str, str], ...]:
    return tuple((str(f), f"Fase {f}") for f in fases)


PRODUCTOS_ITAU = (("CONSUMO", "Consumo"), ("HIPOTECARIO", "Hipotecario"))

# Variables de SC Tardia / SC Piloto y el tipo que espera sc_tardia_service: PCT y STOCK reparten el cumplimiento final.
TIPO_STC = {
    **{v: "ALTAS CUANTIAS" if v.endswith("C1_C2") else "PCT" for v in METAS_ORDER},
    "Recupero castigo F1": "STOCK",
    "Recupero castigo F2": "STOCK",
    "Recupero castigo F3": "STOCK",
}
NOMBRE_TIPO_STC = {"ALTAS CUANTIAS": "altas cuantías", "PCT": "mora tardía", "STOCK": "castigo"}
_COLUMNAS_STC = (
    Col("variable", "Variable", "opcion", clave=True, opciones=_ops(*TIPO_STC)),
    Col("meta_tipo", "Tipo", "texto", opciones=tuple(NOMBRE_TIPO_STC.items()), derivado=("variable", TIPO_STC)),
    Col("meta_valor", "Meta %", "pct", positivo=True),
    Col("ponderador_nivel_1_pct", "Peso final %", "pct", compartido="meta_tipo",
        ayuda="Peso en el cumplimiento final: mora tardía y castigo suman 100"),
    Col("ponderador_nivel_2_pct", "Peso del ciclo %", "pct", opcional=True, ayuda="Peso del ciclo dentro de mora tardía"),
    Col("ponderador_nivel_3_pct", "Contención / normalización %", "pct", opcional=True,
        ayuda="Cómo se reparte el ciclo entre contención y normalización"),
)


# ---------------------------------------------------------------- Revision por negocio


def _num(valor: Decimal) -> str:
    texto = f"{valor:f}"
    return (texto.rstrip("0").rstrip(".") if "." in texto else texto).replace(".", ",")


def _suma_100(avisos: list[str], que: str, valores) -> None:
    valores = [v for v in valores if v is not None]
    if valores and sum(valores) != CIEN:
        avisos.append(f"{que} suman {_num(sum(valores))}%, no 100%.")


def _por_grupo(errores: list[str], filas: list[dict], grupo: str, campo: str, que: str, nombres: dict[str, str]) -> dict[str, Decimal]:
    """Valor de `campo` por grupo. Las productividades leen uno solo por grupo, asi que deben ser iguales."""
    valores: dict[str, set] = defaultdict(set)
    for fila in filas:
        valores[fila[grupo]].add(fila[campo])
    for nombre, distintos in valores.items():
        if len(distintos) > 1:
            errores.append(f"{que} de {nombres.get(nombre, nombre)} debe ser igual en todas sus filas.")
    return {nombre: next(iter(distintos)) for nombre, distintos in valores.items()}


def _revisar_gm(_mes: str, datos: dict[str, list[dict]]):
    errores, avisos = [], []
    filas = datos["metas"]
    for f in filas:
        _suma_100(avisos, f"{f['bucket']}: los pesos de contención y normalización",
                  [f["ponderador_contencion_pct"], f["ponderador_normalizacion_pct"]])
    pesos = {f["bucket"].lower(): f["ponderador_tramo_pct"] for f in filas}
    con_peso = {b: p for b, p in pesos.items() if p is not None}
    if con_peso and len(con_peso) < len(pesos):
        avisos.append("Hay tramos sin peso: no contarán en el cumplimiento individual.")
    tempranos = {p for b, p in con_peso.items() if b != BUCKET_ORDER[-1]}
    ultimo = con_peso.get(BUCKET_ORDER[-1])
    if len(tempranos) > 1:
        avisos.append(f"Los tramos anteriores a {BUCKET_ORDER[-1]} deberían llevar el mismo peso.")
    elif tempranos and ultimo is not None:
        _suma_100(avisos, f"El peso de los tramos tempranos y el de {BUCKET_ORDER[-1]}", [*tempranos, ultimo])
        if ultimo in tempranos:
            avisos.append(f"Con el mismo peso en los tempranos y en {BUCKET_ORDER[-1]}, el cumplimiento individual se pondera por deuda.")
    return errores, avisos


def _revisar_stc(_mes: str, datos: dict[str, list[dict]]):
    errores, avisos = [], []
    filas = datos["metas"]
    nivel_1 = _por_grupo(errores, filas, "meta_tipo", "ponderador_nivel_1_pct", "El peso final", NOMBRE_TIPO_STC)
    _suma_100(avisos, "Los pesos finales de mora tardía y castigo", [nivel_1.get("PCT"), nivel_1.get("STOCK")])
    _suma_100(avisos, "Los pesos de los ciclos de mora tardía",
              [f["ponderador_nivel_2_pct"] for f in filas if f["meta_tipo"] == "PCT" and f["variable"].startswith("Cont")])
    for ciclo in ("C1_C2", "C3"):
        _suma_100(avisos, f"{ciclo}: contención y normalización",
                  [f["ponderador_nivel_3_pct"] for f in filas if f["variable"].endswith(f" {ciclo}")])
    return errores, avisos


def _revisar_sth(mes: str, datos: dict[str, list[dict]]):
    avisos = []
    periodo = f"{mes}-01"
    for f in datos["metas"]:
        producto = next((k for k, c in sth.PRODUCT_CONFIG.items() if c["nombre_meta"] == f["producto"]), None)
        if producto is None:
            continue
        if producto not in sth._productos_del_periodo(periodo):
            avisos.append(f"{f['producto']} no se mide en {_mes_texto(mes)}: su meta no se usará.")
            continue
        if producto == "multiproducto":
            esperado = {sth.MULTIPRODUCTO_TRAMO}
        elif sth._multiciclo(producto, periodo):
            esperado = {"Multiciclo"}
        elif producto == "tarjeta":
            esperado = {"Ciclo 0", "Multiciclo"}
        else:
            esperado = {f"Ciclo {c}" for c in sth.ciclos_del_periodo(producto, periodo)}
        if f["tramo"] not in esperado:
            avisos.append(f"{f['producto']} se mide en {_mes_texto(mes)} por {', '.join(sorted(esperado))}: "
                          f"la meta de {f['tramo']} no se usará.")
    return [], avisos


def _revisar_itau_castigo(mes: str, datos: dict[str, list[dict]]):
    avisos = []
    if datos["ejecutivos"]:
        conocidos = {n.lower() for n in _ejecutivos_castigo(mes)}
        for f in datos["ejecutivos"]:
            if f["ejecutivo"].lower() not in conocidos:
                avisos.append(f"{f['ejecutivo']} no está en el carterizado de Itaú Castigo de {_mes_texto(mes)}: su meta especial no se usará.")
    return [], avisos


def _revisar_itau_contencion(_mes: str, datos: dict[str, list[dict]]):
    errores, avisos = [], []
    columna = "producto" if "producto" in datos["metas"][0] else "variable"
    pesos = _por_grupo(errores, datos["metas"], columna, "ponderacion", "El peso", dict(PRODUCTOS_ITAU))
    castigo = [f["ponderacion"] for f in datos.get("castigo", [])]
    _suma_100(avisos, "Los pesos", [*pesos.values(), *castigo])
    return errores, avisos


def _revisar_bit(_mes: str, datos: dict[str, list[dict]]):
    avisos = []
    _suma_100(avisos, "Los pesos de los tramos", [f["ponderacion"] for f in datos["metas"]])
    return [], avisos


def _revisar_procuradores(_mes: str, datos: dict[str, list[dict]]):
    avisos = []
    filas = datos["metas"]
    usuarios_sc = set(proc.REPARTO_SC.values())
    for cartera, titulo in proc.CARTERAS.items():
        propias = [f for f in filas if f["cartera"] == cartera]
        for ejecutivo in sorted({f["ejecutivo"] for f in propias} - {proc.GRUPAL}):
            _suma_100(avisos, f"{titulo}, {ejecutivo}: los pesos (con los grupales)",
                      [f["peso"] for f in propias if f["ejecutivo"] in (ejecutivo, proc.GRUPAL)])
            usuarios = {f["usuario_crm"] for f in propias if f["ejecutivo"] == ejecutivo and f["variable"] not in proc.MANUALES}
            if cartera == proc.SANTANDER and _mes >= proc.REPARTO_SC_DESDE and not usuarios <= usuarios_sc:
                avisos.append(f"{titulo}, {ejecutivo}: el usuario CRM debe ser uno de {', '.join(sorted(usuarios_sc))}; si no, sus gestiones salen en 0.")
    return [], avisos


def _ejecutivos_castigo(mes: str) -> list[str]:
    return [
        clean(r["ejecutivo"])
        for r in run_query(
            "SELECT DISTINCT ejecutivo FROM dbo.tmp_carterizado_ITAU_CASTIGO WHERE mes_carterizado = ? ORDER BY ejecutivo",
            (f"{mes}-01",),
        )
        if clean(r["ejecutivo"])
    ]


def _sugerencias_procuradores(_mes: str) -> dict[str, list[str]]:
    filas = run_query("SELECT DISTINCT ejecutivo, usuario_crm FROM dbo.procuradores_metas")
    return {campo: sorted({clean(f[campo]) for f in filas if clean(f[campo])}) for campo in ("ejecutivo", "usuario_crm")}


NEGOCIOS: dict[str, Negocio] = {
    n.codigo: n
    for n in (
        Negocio(
            "sc-tardia", "SC Tardía",
            (Seccion("metas", "Metas por variable", "stc_metas_mensuales", _COLUMNAS_STC,
                     descripcion="Contención y normalización como % de la deuda asignada; castigo como % del stock."),),
            _revisar_stc,
        ),
        Negocio(
            "sc-piloto", "SC Piloto",
            (Seccion("metas", "Metas por variable", "sc_piloto_metas_mensuales", _COLUMNAS_STC,
                     descripcion="Contención como % de la deuda asignada; castigo como % del stock."),),
            _revisar_stc,
        ),
        Negocio(
            "gm", "General Motors",
            (Seccion("metas", "Metas por tramo", "gm_metas_mensuales", (
                Col("bucket", "Tramo", "opcion", clave=True, opciones=_ops(*BUCKET_ORDER)),
                Col("meta_contencion_pct", "Meta contención %", "pct", positivo=True),
                Col("ponderador_contencion_pct", "Peso contención %", "pct"),
                Col("meta_normalizacion_pct", "Meta normalización %", "pct", positivo=True),
                Col("ponderador_normalizacion_pct", "Peso normalización %", "pct"),
                Col("ponderador_tramo_pct", "Peso del tramo %", "pct", opcional=True,
                    ayuda="Peso en el cumplimiento individual (ej. 70 los tempranos y 30 el 91 a 150). Vacío: se pondera por deuda"),
            )),),
            _revisar_gm,
        ),
        Negocio(
            "sth", "Santander Hipotecario",
            (Seccion("metas", "Metas por producto y ciclo", "sth_metas_mensuales", (
                Col("producto", "Producto", "opcion", clave=True,
                    opciones=_ops(*(c["nombre_meta"] for c in sth.PRODUCT_CONFIG.values() if not c.get("sin_meta")))),
                Col("tramo", "Ciclo", "opcion", clave=True,
                    opciones=_ops(*(f"Ciclo {c}" for c in range(8)), "Multiciclo", sth.MULTIPRODUCTO_TRAMO)),
                Col("meta_contenido_pct", "Meta contención %", "pct", positivo=True),
                Col("ponderador_nivel_1_pct", "Peso %", "pct"),
            ), descripcion="Desde diciembre 2026 las carteras digitales llevan meta por ciclo (Hipoteca Digital 4 a 7, Consumo Digital 3 a 6)."),),
            _revisar_sth,
        ),
        Negocio(
            "itau-castigo", "Itaú Castigo",
            (
                Seccion("metas", "Meta de recupero por ejecutivo", "itau_castigo_metas_mensuales", (
                    Col("cobrador_des", "Cobrador", "opcion", clave=True, opciones=_ops("Phoenix", "Phoenix MCV")),
                    Col("meta_recupero", "Meta recupero $", "monto", positivo=True),
                ), descripcion="Meta mensual de cada ejecutivo según su cobrador."),
                Seccion("ejecutivos", "Metas especiales", "itau_castigo_metas_ejecutivo", (
                    Col("ejecutivo", "Ejecutivo", "texto", clave=True, largo=150),
                    Col("cobrador_des", "Cobrador", "opcion", clave=True, opcional=True, opciones=_ops("Phoenix", "Phoenix MCV")),
                    Col("meta_recupero", "Meta recupero $", "monto", positivo=True),
                    Col("comentario", "Comentario", "texto", opcional=True, largo=250),
                ), opcional=True, copiar=False,
                    descripcion="Solo si un ejecutivo tiene este mes una meta distinta a la de su cobrador. No se copian de un mes a otro."),
            ),
            _revisar_itau_castigo,
            sugerencias=lambda mes: {"ejecutivo": _ejecutivos_castigo(mes)},
        ),
        Negocio(
            "itau-vencida", "Itaú Vencida",
            (Seccion("metas", "Metas por producto y fase", "itau_vencida_metas", (
                Col("producto", "Producto", "opcion", clave=True, opciones=PRODUCTOS_ITAU),
                Col("fase", "Fase", "opcion", clave=True, opciones=_fases(4, 5, 6, 7)),
                Col("meta_contencion", "Meta contención %", "pct", escala=FRACCION, positivo=True),
                Col("ponderacion", "Peso del producto %", "pct", escala=FRACCION, compartido="producto"),
            ), descripcion="Una fase sin meta no entra al cumplimiento."),),
            _revisar_itau_contencion,
            hereda=True,
        ),
        Negocio(
            "itau-vigente", "Itaú Vigente",
            (
                Seccion("metas", "Metas por producto y fase", "itau_vigente_metas", (
                    Col("variable", "Producto", "opcion", clave=True, opciones=PRODUCTOS_ITAU),
                    Col("fase", "Fase", "opcion", clave=True, opciones=_fases(1, 2, 3)),
                    Col("meta", "Meta contención %", "pct", escala=FRACCION, positivo=True),
                    Col("ponderacion", "Peso del producto %", "pct", escala=FRACCION, compartido="variable"),
                ), filtro="variable <> 'CASTIGO'"),
                Seccion("castigo", "Recupero castigo", "itau_vigente_metas", (
                    Col("meta", "Meta recupero $", "monto", positivo=True),
                    Col("ponderacion", "Peso %", "pct", escala=FRACCION),
                ), constantes={"variable": "CASTIGO", "fase": 0}, filtro="variable = 'CASTIGO'", opcional=True,
                    descripcion="Solo si el mes también mide el recupero de castigo."),
            ),
            _revisar_itau_contencion,
            hereda=True,
        ),
        Negocio(
            "bit", "Banco Internacional",
            (
                Seccion("metas", "Vigente: metas por tramo", "tmp_BIT_metas", (
                    Col("tramo", "Tramo", "opcion", clave=True, opciones=_ops("30-90", "90+")),
                    Col("meta", "Meta contención %", "pct", escala=FRACCION, decimales=0, positivo=True, ayuda="Sin decimales"),
                    Col("ponderacion", "Peso %", "pct", escala=FRACCION, decimales=0, ayuda="Sin decimales"),
                ), periodo_texto=True, con_activo=False, filtro="tramo <> 'Castigo'"),
                Seccion("castigo", "Castigo: meta de recupero", "tmp_BIT_metas", (
                    Col("meta", "Meta recupero $", "monto", positivo=True),
                ), periodo_texto=True, con_activo=False, constantes={"tramo": "Castigo"}, filtro="tramo = 'Castigo'"),
            ),
            _revisar_bit,
        ),
        Negocio(
            "procuradores", "Procuradores",
            (Seccion("metas", "Metas por procurador y variable", "procuradores_metas", (
                Col("cartera", "Cartera", "opcion", clave=True, opciones=tuple(proc.CARTERAS.items())),
                Col("ejecutivo", "Procurador", "texto", clave=True, largo=80, ayuda="GRUPAL = la meta es de toda la cartera"),
                Col("variable", "Variable", "opcion", clave=True, opciones=tuple(proc.ETIQUETAS.items())),
                Col("meta", "Meta", "numero", positivo=True, ayuda="Recupero en MM$; el resto, cantidad de gestiones"),
                Col("peso", "Peso %", "pct", escala=FRACCION),
                Col("usuario_crm", "Usuario CRM", "texto", opcional=True, largo=120,
                    ayuda="Santander Consumer: nombre exacto en el CRM. Tanner y Forum van vacíos: cuentan toda la cartera"),
            ), periodo_texto=True, con_activo=False, protege="logro_manual",
                descripcion="Los logros de recupero y gestión judicial se siguen ingresando en Procuradores."),),
            _revisar_procuradores,
            sugerencias=_sugerencias_procuradores,
        ),
    )
}


# ---------------------------------------------------------------- Texto <-> tabla


def _mes_texto(mes: str) -> str:
    return f"{MESES[int(mes[5:7]) - 1]} {mes[:4]}"


def _a_texto(col: Col, valor: object) -> str:
    """Valor de la tabla como se ingresa en el formulario."""
    if valor is None:
        return ""
    if not col.es_numero:
        return clean(valor)
    numero = Decimal(str(valor)) / col.escala
    if col.tipo == "monto":
        return f"{numero:,.0f}".replace(",", ".")
    return _num(numero)


def _a_numero(col: Col, texto: str, donde: str) -> Decimal:
    """Numero ingresado, en la unidad del formulario. Los montos aceptan puntos de miles; el resto, coma o punto decimal."""
    limpio = texto.replace("%", "").replace("$", "").replace(" ", "")
    if col.tipo == "monto":
        if not re.fullmatch(r"\d{1,15}|\d{1,3}(\.\d{3}){1,4}", limpio):
            raise MetasInvalidas(f"{donde}: «{texto}» no es un monto válido (pesos, sin decimales).")
        numero = Decimal(limpio.replace(".", ""))
    else:
        partes = re.fullmatch(r"(\d{1,9})(?:[.,](\d+))?", limpio)
        if not partes:
            raise MetasInvalidas(f"{donde}: «{texto}» no es un número válido.")
        if len(partes[2] or "") > col.decimales:
            limite = f"hasta {col.decimales} decimales" if col.decimales else "sin decimales"
            raise MetasInvalidas(f"{donde}: «{texto}» debe ir {limite}.")
        numero = Decimal(limpio.replace(",", "."))
    if col.tipo == "pct" and numero > CIEN:
        raise MetasInvalidas(f"{donde}: {texto}% es mayor que 100%.")
    if col.positivo and numero <= 0:
        raise MetasInvalidas(f"{donde}: la meta debe ser mayor que 0.")
    return numero


def _clave(seccion: Seccion, fila: dict) -> tuple[str, ...]:
    """Identidad de la fila; la base no distingue mayusculas."""
    return tuple(clean(fila.get(c.campo)).lower() for c in seccion.claves)


def _nombre_fila(seccion: Seccion, fila: dict) -> str:
    partes = []
    for col in seccion.claves:
        valor = clean(fila.get(col.campo))
        if valor:
            partes.append(dict(col.opciones).get(valor, valor))
    return " · ".join(partes) or seccion.titulo


def _en_tabla(seccion: Seccion, col: Col, valor: object):
    """Valor ya validado, como va en la tabla."""
    if valor is None or valor == "":
        return None
    if col.es_numero:
        return valor * col.escala
    return valor


# ---------------------------------------------------------------- Lectura


def _negocio(codigo: str) -> Negocio:
    try:
        return NEGOCIOS[codigo]
    except KeyError as exc:
        raise MetasInvalidas("Negocio desconocido") from exc


def _mes(periodo: str) -> str:
    if not re.fullmatch(r"20\d{2}-(0[1-9]|1[0-2])", periodo or ""):
        raise MetasInvalidas("El mes debe venir como AAAA-MM")
    return periodo


def _select(seccion: Seccion, bloquear: bool = False) -> str:
    """Filas de la seccion en un mes. bloquear: nadie mas las cambia hasta terminar la transaccion."""
    campos = [c.campo for c in seccion.columnas]
    if seccion.con_activo:
        campos.append("activo")
    if seccion.protege:
        campos.append(seccion.protege)
    filtro = f" AND {seccion.filtro}" if seccion.filtro else ""
    return (
        f"SELECT {', '.join(campos)} FROM dbo.{seccion.tabla}{' WITH (UPDLOCK, HOLDLOCK)' if bloquear else ''} "
        f"WHERE periodo = ?{filtro}"
    )


def _activas(seccion: Seccion, filas: list[dict]) -> list[dict]:
    return [f for f in filas if f["activo"]] if seccion.con_activo else filas


def _version(negocio: Negocio, filas: dict[str, list[dict]]) -> str:
    """Huella de las metas del mes: si al guardar es otra, alguien las cambio mientras tanto."""
    contenido = [
        (s.codigo, sorted(tuple(_a_texto(c, f[c.campo]) for c in s.columnas) for f in _activas(s, filas[s.codigo])))
        for s in negocio.secciones
    ]
    return hashlib.sha1(repr(contenido).encode("utf-8")).hexdigest()


def _orden(seccion: Seccion, fila: dict) -> tuple:
    """Orden de las opciones declaradas; lo que no esta en ellas (nombres), alfabetico y con GRUPAL al final."""
    salida = []
    for col in seccion.claves:
        valor = clean(fila.get(col.campo))
        posiciones = {v.lower(): i for i, (v, _) in enumerate(col.opciones)}
        salida.append((posiciones.get(valor.lower(), 99), valor == proc.GRUPAL, valor.lower()))
    return tuple(salida)


def _filas_texto(seccion: Seccion, filas: list[dict]) -> list[dict]:
    return [
        {c.campo: _a_texto(c, f[c.campo]) for c in seccion.columnas}
        for f in sorted(_activas(seccion, filas), key=lambda f: _orden(seccion, f))
    ]


def _mes_anterior(seccion: Seccion, mes: str) -> str | None:
    """Ultimo mes anterior con metas en la seccion."""
    filtros = [f for f in (seccion.filtro, "activo = 1" if seccion.con_activo else "") if f]
    filas = run_query(
        f"SELECT MAX(periodo) AS periodo FROM dbo.{seccion.tabla} WHERE periodo < ?{''.join(f' AND {f}' for f in filtros)}",
        (seccion.periodo(mes),),
    )
    valor = filas[0]["periodo"] if filas else None
    return str(valor)[:7] if valor else None


def listar_estado(periodo: str) -> list[dict]:
    """Negocios con el estado de sus metas en el mes: cargado, hereda (rigen las de un mes anterior) o falta."""
    mes = _mes(periodo)
    salida = []
    for negocio in NEGOCIOS.values():
        obligatorias = [s for s in negocio.secciones if not s.opcional]
        faltan = [s for s in obligatorias if not _activas(s, run_query(_select(s), (s.periodo(mes),)))]
        estado, desde = "cargado", None
        if faltan:
            desde = _mes_anterior(faltan[0], mes)
            estado = "hereda" if negocio.hereda and desde else "falta"
        salida.append({"codigo": negocio.codigo, "titulo": negocio.titulo, "estado": estado, "desde": desde})
    return salida


def _columna_publica(col: Col) -> dict:
    return {
        "campo": col.campo,
        "titulo": col.titulo,
        "tipo": col.tipo,
        "clave": col.clave,
        "opciones": [{"value": v, "label": e} for v, e in col.opciones],
        "opcional": col.opcional,
        "compartido": col.compartido,
        "derivado": {"de": col.derivado[0], "valores": col.derivado[1]} if col.derivado else None,
        "ayuda": col.ayuda,
    }


def obtener(codigo: str, periodo: str) -> dict:
    """Metas del negocio en el mes, o las del ultimo mes anterior como propuesta (origen) si aun no tiene."""
    negocio, mes = _negocio(codigo), _mes(periodo)
    filas = {s.codigo: run_query(_select(s), (s.periodo(mes),)) for s in negocio.secciones}
    mes_vacio = not any(_activas(s, filas[s.codigo]) for s in negocio.secciones)

    secciones = []
    for s in negocio.secciones:
        propias, origen = filas[s.codigo], None
        # Una seccion opcional vacia en un mes ya ingresado esta vacia a proposito.
        if not _activas(s, propias) and s.copiar and (mes_vacio or not s.opcional):
            origen = _mes_anterior(s, mes)
            if origen and s.opcional and origen != _mes_anterior(negocio.secciones[0], mes):
                origen = None  # el ultimo mes ingresado ya no la tenia
            propias = run_query(_select(s), (s.periodo(origen),)) if origen else []
        secciones.append(
            {
                "codigo": s.codigo,
                "titulo": s.titulo,
                "descripcion": s.descripcion,
                "opcional": s.opcional,
                "unica": not s.claves,
                "columnas": [_columna_publica(c) for c in s.columnas],
                "filas": _filas_texto(s, propias),
                "origen": origen,
            }
        )
    return {
        "codigo": negocio.codigo,
        "titulo": negocio.titulo,
        "periodo": mes,
        "version": _version(negocio, filas),
        "hereda": negocio.hereda,
        "sugerencias": negocio.sugerencias(mes) if negocio.sugerencias else {},
        "secciones": secciones,
    }


# ---------------------------------------------------------------- Guardado


def _validar_fila(seccion: Seccion, cruda: dict, existentes: dict[str, set[str]]) -> dict:
    """Fila ingresada (textos) -> valores validados, en la unidad del formulario."""
    fila: dict[str, object] = {}
    donde = f"{seccion.titulo}, {_nombre_fila(seccion, cruda)}" if seccion.claves else seccion.titulo
    for col in seccion.columnas:
        if col.derivado:
            continue
        texto = clean(cruda.get(col.campo))
        if not texto:
            if not col.opcional:
                raise MetasInvalidas(f"{donde}: falta {col.titulo}.")
            fila[col.campo] = None
        elif col.es_numero:
            fila[col.campo] = _a_numero(col, texto, f"{donde}, {col.titulo}")
        elif col.tipo == "opcion":
            valor = next((v for v, _ in col.opciones if v.lower() == texto.lower()), None)
            if valor is None and texto.lower() not in existentes[col.campo]:
                raise MetasInvalidas(f"{donde}: «{texto}» no es una opción de {col.titulo}.")
            fila[col.campo] = valor or texto
        else:
            if len(texto) > col.largo:
                raise MetasInvalidas(f"{donde}: {col.titulo} admite hasta {col.largo} caracteres.")
            fila[col.campo] = texto
    return fila


def _validar(negocio: Negocio, secciones: dict[str, list[dict]], en_base: dict[str, list[dict]]) -> dict[str, list[dict]]:
    datos: dict[str, list[dict]] = {}
    errores: list[str] = []
    for s in negocio.secciones:
        crudas = secciones.get(s.codigo) or []
        existentes = {c.campo: {clean(f[c.campo]).lower() for f in en_base[s.codigo]} for c in s.columnas}
        actuales = {_clave(s, f): f for f in en_base[s.codigo]}
        datos[s.codigo], vistas = [], set()
        for cruda in crudas:
            try:
                fila = _validar_fila(s, cruda, existentes)
            except MetasInvalidas as exc:
                errores.append(str(exc))
                continue
            clave = _clave(s, fila)
            if clave in vistas:
                errores.append(f"{s.titulo}: {_nombre_fila(s, fila)} está repetida.")
            vistas.add(clave)
            for col in s.columnas:
                if col.derivado:
                    # Una fila que ya existe conserva el suyo; una nueva lo toma de su origen.
                    actual = actuales.get(clave)
                    fila[col.campo] = clean(actual[col.campo]) if actual else col.derivado[1].get(fila[col.derivado[0]], "")
            datos[s.codigo].append(fila)
        if not crudas and not s.opcional:
            errores.append(f"{s.titulo}: ingresa al menos una meta.")
        if s.claves == [] and len(crudas) > 1:
            errores.append(f"{s.titulo}: lleva una sola fila.")
    if errores:
        raise MetasInvalidas("\n".join(errores))
    return datos


def _avisos_generales(negocio: Negocio, mes: str, datos: dict[str, list[dict]], en_base: dict[str, list[dict]]) -> list[str]:
    """Mes ya terminado y metas que se pierden: las que se quitan del mes o, si es nuevo, las que tenia el anterior."""
    avisos = []
    if mes < date.today().isoformat()[:7]:
        avisos.append(f"{_mes_texto(mes).capitalize()} ya terminó: cambiar sus metas cambia cumplimientos ya informados.")
    for s in negocio.secciones:
        antes, anterior = _activas(s, en_base[s.codigo]), None
        if not antes and s.copiar and not s.opcional:
            anterior = _mes_anterior(s, mes)
            antes = _activas(s, run_query(_select(s), (s.periodo(anterior),))) if anterior else []
        ahora = {_clave(s, f) for f in datos[s.codigo]}
        faltan = [
            _nombre_fila(s, {c.campo: _a_texto(c, f[c.campo]) for c in s.columnas})
            for f in sorted(antes, key=lambda f: _orden(s, f))
            if _clave(s, f) not in ahora
        ]
        if faltan:
            que = f"Sin meta, aunque en {_mes_texto(anterior)} sí tenían" if anterior else "Se quitan las metas de"
            avisos.append(f"{que}: {', '.join(faltan)}.")
    return avisos


def _donde(seccion: Seccion, fila: dict) -> tuple[str, list]:
    """WHERE de una fila que ya esta en la tabla."""
    partes, params = [], []
    campos = {c.campo: fila[c.campo] for c in seccion.claves} | seccion.constantes
    for campo, valor in campos.items():
        if valor is None:
            partes.append(f"{campo} IS NULL")
        else:
            partes.append(f"{campo} = ?")
            params.append(valor)
    return "periodo = ? AND " + " AND ".join(partes), params


def _guardar_seccion(cur, s: Seccion, mes: str, en_base: list[dict], filas: list[dict]) -> dict[str, int]:
    periodo = s.periodo(mes)
    actuales = {_clave(s, f): f for f in en_base}
    cambios = {"agregadas": 0, "modificadas": 0, "quitadas": 0}

    for fila in filas:
        valores = {c.campo: _en_tabla(s, c, fila[c.campo]) for c in s.valores}
        actual = actuales.pop(_clave(s, fila), None)
        if actual is None:
            # Las filas nuevas nacen con activo = 1 (valor por defecto de la tabla).
            claves = {c.campo: _en_tabla(s, c, fila[c.campo]) for c in s.claves}
            derivados = {c.campo: fila[c.campo] for c in s.columnas if c.derivado}
            nueva = {"periodo": periodo, **s.constantes, **claves, **derivados, **valores}
            cur.execute(
                f"INSERT INTO dbo.{s.tabla} ({', '.join(nueva)}) VALUES ({', '.join('?' * len(nueva))})", list(nueva.values())
            )
            cambios["agregadas"] += 1
            continue
        inactiva = s.con_activo and not actual["activo"]
        if not inactiva and all(_a_texto(c, actual[c.campo]) == _a_texto(c, valores[c.campo]) for c in s.valores):
            continue
        donde, params = _donde(s, actual)
        sets = ", ".join(f"{campo} = ?" for campo in valores) + (", activo = 1" if s.con_activo else "")
        cur.execute(f"UPDATE dbo.{s.tabla} SET {sets} WHERE {donde}", [*valores.values(), periodo, *params])
        cambios["agregadas" if inactiva else "modificadas"] += 1

    for fila in _activas(s, list(actuales.values())):
        if s.protege and fila[s.protege] is not None:
            nombre = _nombre_fila(s, {c.campo: _a_texto(c, fila[c.campo]) for c in s.columnas})
            raise MetasInvalidas(f"{nombre} ya tiene un logro ingresado: bórralo primero en Procuradores para quitar la meta.")
        donde, params = _donde(s, fila)
        accion = f"UPDATE dbo.{s.tabla} SET activo = 0" if s.con_activo else f"DELETE FROM dbo.{s.tabla}"
        cur.execute(f"{accion} WHERE {donde}", [periodo, *params])
        cambios["quitadas"] += 1
    return cambios


def guardar(codigo: str, periodo: str, version: str, secciones: dict[str, list[dict]], confirmar: bool, user_id: int) -> dict:
    """Deja el mes del negocio igual a lo ingresado. Todo o nada. Con avisos y sin confirmar, no guarda: los devuelve."""
    negocio, mes = _negocio(codigo), _mes(periodo)

    en_base = {s.codigo: run_query(_select(s), (s.periodo(mes),)) for s in negocio.secciones}
    datos = _validar(negocio, secciones, en_base)
    errores, avisos = negocio.revisar(mes, datos)
    if errores:
        raise MetasInvalidas("\n".join(errores))
    avisos = _avisos_generales(negocio, mes, datos, en_base) + avisos
    if avisos and not confirmar:
        return {"guardado": False, "avisos": avisos, "cambios": None}

    total = {"agregadas": 0, "modificadas": 0, "quitadas": 0}
    with get_connection() as cn:
        cur = cn.cursor()
        try:
            for s in negocio.secciones:
                cur.execute(_select(s, bloquear=True), (s.periodo(mes),))
                columnas = [c[0] for c in cur.description]
                en_base[s.codigo] = [dict(zip(columnas, fila)) for fila in cur.fetchall()]
            if _version(negocio, en_base) != version:
                raise MetasCambiaron("Estas metas cambiaron en la base desde que las abriste. Recárgalas y vuelve a ingresar tu cambio.")
            for s in negocio.secciones:
                for tipo, n in _guardar_seccion(cur, s, mes, en_base[s.codigo], datos[s.codigo]).items():
                    total[tipo] += n
        except Exception:
            cn.rollback()
            raise
        cn.commit()
    cache.clear()
    logger.info("metas: usuario %s guardo %s %s %s", user_id, codigo, mes, total)
    return {"guardado": True, "avisos": avisos, "cambios": total}
