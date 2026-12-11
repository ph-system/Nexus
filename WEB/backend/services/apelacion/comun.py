"""Helpers comunes de las apelaciones: lectura de celdas del Excel del banco y del mes elegido."""
from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime


MAX_BYTES = 30 * 1024 * 1024


class ArchivoInvalido(ValueError):
    """El archivo o el mes no sirven: el router responde 400 con el mensaje."""


def parse_periodo(valor: str) -> date:
    """'YYYY-MM' (o 'YYYY-MM-DD') -> primer dia del mes."""
    texto = (valor or "").strip()
    m = re.fullmatch(r"(\d{4})-(\d{1,2})(?:-\d{1,2})?", texto)
    if not m or not 1 <= int(m.group(2)) <= 12:
        raise ArchivoInvalido("Mes inválido: use el formato AAAA-MM")
    return date(int(m.group(1)), int(m.group(2)), 1)


def fin_de_mes(periodo: date) -> date:
    siguiente = date(periodo.year + (periodo.month == 12), periodo.month % 12 + 1, 1)
    return date.fromordinal(siguiente.toordinal() - 1)


def periodo_txt(periodo: date) -> str:
    return periodo.strftime("%Y-%m")


def norm_header(valor) -> str:
    texto = unicodedata.normalize("NFKD", str(valor or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]+", "_", texto.upper()).strip("_")


def texto(valor) -> str | None:
    if valor is None:
        return None
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    out = str(valor).strip()
    return None if out == "" or out.upper() == "NULL" else out


def numero(valor) -> float | None:
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    out = str(valor).strip().replace(" ", "")
    if out == "" or out.upper() in ("NULL", "NAN", "NO APLICA", "-"):
        return None
    if "," in out and "." in out:
        out = out.replace(".", "").replace(",", ".")
    elif "," in out:
        out = out.replace(",", ".")
    try:
        return float(out)
    except ValueError:
        return None


def fecha(valor) -> date | None:
    """Fechas del banco: 20261102 (numero o texto), fecha de Excel o 'NO APLICA' (None)."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    digitos = re.sub(r"\D", "", texto(valor) or "")
    if len(digitos) == 8:
        try:
            return date(int(digitos[:4]), int(digitos[4:6]), int(digitos[6:]))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", texto(valor) or "")
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None
