"""Lectura local de informes de gastos y peticiones de fondos en español e inglés."""

from decimal import Decimal
from pathlib import Path
import re
import unicodedata


def _key(value):
    text = unicodedata.normalize("NFD", value.casefold())
    return " ".join("".join(c for c in text if not unicodedata.combining(c)).split())


_TITLES = {"informe de gastos": "Gastos", "expense report": "Gastos",
           "peticion de fondos": "Petición", "fund request": "Petición"}
_FIELDS = {"fecha": "fecha", "date": "fecha", "nombre": "nombre", "name": "nombre", "descripcion": "descripcion",
           "description": "descripcion", "forma de pago": "metodo", "payment method": "metodo",
           "factura": "factura", "invoice": "factura"}
_SUMMARY = {"total gastos": "gastos", "total expenses": "gastos",
            "total peticion": "peticion", "total request": "peticion",
            "provision de fondos": "anticipo", "fund provision": "anticipo",
            "cantidad a reembolsar": "reembolso", "amount to reimburse": "reembolso",
            "cantidad a devolver": "devolucion", "amount to return": "devolucion"}
_TRANSFERS = {"transferencia", "transferencia bancaria", "transferencia sepa",
              "bank transfer", "transfer", "wire transfer", "sepa", "sepa transfer"}
_MONEY = re.compile(
    r"(?P<sign>[-−]?)(?P<number>(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d{1,2})?|"
    r"\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+\.\d{1,2})\s*(?P<unit>[A-Z]{3}|€)",
    re.IGNORECASE,
)


def _money(value):
    """El generador indica la divisa en cada línea. Nunca inferir EUR si falta."""
    match = _MONEY.fullmatch(value.strip())
    if not match:
        raise ValueError("Importe o divisa ilegible")
    number = match["number"]
    if re.fullmatch(r"\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?", number):
        number = number.replace(",", "")
    elif "," in number or re.fullmatch(r"\d{1,3}(?:\.\d{3})+", number):
        number = number.replace(".", "").replace(",", ".")
    amount = Decimal(number)
    return (-amount if match["sign"] else amount), match["unit"].upper().replace("€", "EUR")


def _layout(page):
    """Identifica las celdas del generador. No mezcla notas ni descripciones con los totales."""
    cells = []

    def collect(text, _cm, tm, _font, size):
        if text.strip():
            cells.append((round(tm[4]), round(tm[5]), round(size, 1), text.strip()))

    text = page.extract_text(visitor_text=collect) or ""
    return text, cells


def _pairs(cells, label_x, value_x, font_size):
    values = {}
    for x, y, size, value in cells:
        if abs(x - value_x) <= 2 and size == font_size:
            # Dos datos superpuestos no se pueden interpretar de forma fiable.
            values[y] = value if y not in values else ""
    return [(_key(s.rstrip(":")), values.get(y, "")) for x, y, size, s in cells
            if abs(x - label_x) <= 2 and size == font_size and s.endswith(":")]


def _text_pairs(text):
    """Para documentos que conservan las etiquetas pero han perdido las coordenadas."""
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    result = []
    for index, line in enumerate(lines):
        label, colon, value = line.partition(":")
        if not colon:
            continue
        if not value.strip() and index + 1 < len(lines) and not lines[index + 1].endswith(":"):
            value = lines[index + 1]
        result.append((_key(label), value.strip()))
    return result


def _blocked(info, status, reason, *, confirmable=False):
    return {**info, "estado": status, "motivo": reason, "confirmable": confirmable}


def is_transfer(method):
    return _key(method or "") in _TRANSFERS


def other_method(method, filename):
    """Un prefijo de tarjeta prevalece incluso si hay otra etiqueta en el documento."""
    method = _key(method or "")
    prefix = _key(Path(filename).stem.split("_")[0])
    if prefix in ("visa", "card", "tarjeta") or re.search(r"\b(visa|card|tarjeta|mastercard|amex)\b", method):
        return "TARJETA", "Documento marcado como pago con tarjeta"
    if re.search(r"\b(cash|efectivo|cheque|check|metalico|bizum|paypal)\b", method):
        return "OTRO MEDIO", "La forma de pago no es una transferencia"
    return None


def restrict_legacy(report, filename, text):
    """No ofrecer la confirmación de un PDF o Excel antiguo con señales incompatibles."""
    fields = dict(_text_pairs(text))
    method = fields.get("forma de pago") or fields.get("payment method")
    if method:
        report["metodo"] = method
    issue = other_method(method, filename)
    if issue:
        report.update(estado=issue[0], motivo=issue[1], confirmable=False)
    elif re.search(r"(?:\b(?:USD|GBP|JPY|CAD|CHF|AUD|MXN|COP|PEN|BRL|CNY|INR|PLN|SEK|NOK|DKK)\b|[$£¥])",
                   text, re.IGNORECASE):
        report.update(estado="OTRA DIVISA", motivo="El documento tiene indicios de una divisa distinta del euro",
                      confirmable=False)


def evaluate_report(kind, fields, totals, filename):
    """Determina el saldo a pagar y conserva el motivo de cualquier exclusión."""
    info = {"tipo": kind, "importe": 0.0, "moneda": "", **fields}
    amounts = {}
    for key, raw in totals:
        if key not in _SUMMARY:
            continue
        label = _SUMMARY[key]
        if label in amounts:
            return _blocked(info, "REVISAR TOTAL", "Hay más de un resumen de importes")
        try:
            value, unit = _money(raw)
        except ValueError:
            return _blocked(info, "REVISAR TOTAL", "No se pudo leer el importe y su divisa")
        if info["moneda"] and info["moneda"] != unit:
            return _blocked(info, "DIVISAS", "El resumen contiene varias divisas")
        info["moneda"] = unit
        amounts[label] = value
        info[label] = float(value)
    if not amounts:
        return _blocked(info, "SIN RESUMEN", "No se encontró el resumen del informe")
    if info["moneda"] != "EUR":
        return _blocked(info, "OTRA DIVISA", f"El informe está en {info['moneda']}. SEPA requiere euros")
    if kind == "Petición":
        if set(amounts) != {"peticion"} or amounts["peticion"] <= 0:
            return _blocked(info, "REVISAR TOTAL", "Comprueba la cantidad solicitada")
        info["importe"] = info["peticion"]
        return _blocked(info, "PETICIÓN", "Petición de fondos. Se revisa por separado y no se incluye en SEPA")

    if "gastos" not in amounts or "peticion" in amounts:
        return _blocked(info, "REVISAR TOTAL", "Falta el total de gastos o hay datos incompatibles")
    net = amounts["gastos"]
    if "anticipo" in amounts:
        if amounts["anticipo"] < 0:
            return _blocked(info, "REVISAR TOTAL", "La provisión no puede ser negativa")
        net -= amounts["anticipo"]
        field = "devolucion" if net < 0 else "reembolso"
        if set(amounts) != {"gastos", "anticipo", field} or amounts[field] != abs(net):
            return _blocked(info, "REVISAR TOTAL", "El saldo no coincide con los gastos menos la provisión")
    elif set(amounts) != {"gastos"} or info.get("justifica"):
        return _blocked(info, "REVISAR TOTAL", "Falta la provisión de fondos. Comprueba el anticipo")
    if net < 0:
        return _blocked(info, "A DEVOLVER", "La persona debe devolver dinero. No procede transferirle fondos")
    if net == 0:
        return _blocked(info, "SALDADO", "No hay saldo a reembolsar")
    info["importe"] = float(net)
    if "factura" in info:
        return _blocked(info, "SIN FACTURA", "Factura pendiente. Usa el informe definitivo")
    issue = other_method(info.get("metodo"), filename)
    if issue:
        return _blocked(info, *issue)
    if not is_transfer(info.get("metodo")):
        return _blocked(info, "REVISAR PAGO", "Confirma en el detalle si corresponde transferir el saldo",
                        confirmable=True)
    return info


def read_report(pages, filename):
    """Devuelve metadatos de la aplicación o None para los PDF antiguos sin su cabecera."""
    first = pages[0]
    if not hasattr(first, "mediabox"):
        text, cells = first.extract_text() or "", []
    else:
        text, cells = _layout(first)
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    # pypdf 7 puede unir título y centro en una sola línea, pero mantiene las celdas.
    titles = [s for _, y, size, s in cells if size == 20 and y > 700] + lines[:4]
    title = next((_TITLES[_key(line)] for line in titles if _key(line) in _TITLES), None)
    if not title:
        heading = _key(" ".join(lines[:2]))
        title = next((kind for label, kind in _TITLES.items() if label in heading), None)
    header = _pairs(cells, 30, 130, 12) if cells else _text_pairs(text)
    totals = _pairs(cells, 315, 495, 11) if cells else _text_pairs(text)
    missing_title = not title
    if missing_title:
        # Si se perdió el título, un resumen de petición o de saldo nunca se debe
        # tratar como una factura antigua ni usar el importe más alto del PDF.
        labels = {_SUMMARY[key] for key, _ in totals + _text_pairs(text) if key in _SUMMARY}
        if not labels:
            if re.match(r"^PF(?:[_ -]|$)", Path(filename).stem, re.IGNORECASE):
                return _blocked({"tipo": "Petición", "importe": 0.0, "moneda": ""}, "REVISAR PDF",
                                "El nombre del archivo sugiere una petición de fondos. Comprueba el PDF original"), text
            return None, text
        title = "Petición" if "peticion" in labels else "Gastos"
    fields = {}
    for label, value in header:
        if label in _FIELDS:
            key = _FIELDS[label]
            if key in fields:
                return _blocked({"tipo": title, "importe": 0.0, "moneda": ""}, "REVISAR PDF",
                                "La cabecera tiene datos repetidos"), text
            fields[key] = value

    # El resumen está alineado a la derecha y se imprime completo en una misma página.
    # Una continuación auténtica arranca con una fila de la tabla a y=800 y letra de 9 pt.
    # Nunca se busca el mayor importe de una página anexa.
    if cells and not totals and title == "Gastos":
        for index in range(1, len(pages)):
            next_text, next_cells = _layout(pages[index])
            if not any(x == 535 and y == 800 and size == 9 for x, y, size, _ in next_cells):
                break
            text, cells = next_text, next_cells
            totals = _pairs(cells, 315, 495, 11)
            if totals:
                break
    lines = [value for x, _, size, value in cells if x == 30 and size == 9] if cells else text.splitlines()
    if any(_key(line).startswith(("justifica la peticion de fondos", "justifies the fund request")) for line in lines):
        fields["justifica"] = True
    report = evaluate_report(title, fields, totals, filename)
    if missing_title and not report.get("estado"):
        report = _blocked(report, "REVISAR PDF", "Falta el título del informe. Comprueba el documento", confirmable=True)
    return report, text
