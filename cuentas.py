"""Directorio local de cuentas. La revisión nunca escribe en el libro seleccionado."""

from collections import defaultdict
from contextlib import closing
import hashlib
from itertools import islice
import os
import re
import shutil
import tempfile
import unicodedata

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd

REQUIRED_DB_COLUMNS = {"NOMBRE", "IBAN"}
DB_COLUMNS = ("NOMBRE", "IBAN", "CONCEPTO_NORMA")


def normalize_text(text):
    """
    Normalize text:
    1. Lowercase
    2. Strip whitespace
    3. Remove accents (NFD normalization)
    """
    if not isinstance(text, str): return ""
    text = " ".join(text.lower().split())
    return ''.join(c for c in unicodedata.normalize('NFD', text) if unicodedata.category(c) != 'Mn')


def provider_key(name):
    """La búsqueda admite más variantes que la asignación de una cuenta. Peña y Pena son distintos."""
    if not isinstance(name, str):
        return ""
    name = unicodedata.normalize("NFC", " ".join(name.lower().split()))
    return name.translate(str.maketrans("áéíóú", "aeiou"))


# ── Validación de IBAN ────────────────────────────────────────────────────────
# Longitud oficial del IBAN por país (registro ISO 13616).
IBAN_COUNTRY_LENGTHS = {
    "AD": 24, "AE": 23, "AL": 28, "AT": 20, "AZ": 28, "BA": 20, "BE": 16, "BG": 22,
    "BH": 22, "BR": 29, "BY": 28, "CH": 21, "CR": 22, "CY": 28, "CZ": 24, "DE": 22,
    "DK": 18, "DO": 28, "EE": 20, "EG": 29, "ES": 24, "FI": 18, "FO": 18, "FR": 27,
    "GB": 22, "GE": 22, "GI": 23, "GL": 18, "GR": 27, "GT": 28, "HR": 21, "HU": 28,
    "IE": 22, "IL": 23, "IQ": 23, "IS": 26, "IT": 27, "JO": 30, "KW": 30, "KZ": 20,
    "LB": 28, "LC": 32, "LI": 21, "LT": 20, "LU": 20, "LV": 21, "LY": 25, "MC": 27,
    "MD": 24, "ME": 22, "MK": 19, "MR": 27, "MT": 31, "MU": 30, "NL": 18, "NO": 15,
    "PK": 24, "PL": 28, "PS": 29, "PT": 25, "QA": 29, "RO": 24, "RS": 22, "SA": 24,
    "SC": 31, "SE": 24, "SI": 19, "SK": 24, "SM": 27, "ST": 25, "SV": 28, "TL": 23,
    "TN": 24, "TR": 26, "UA": 29, "VA": 22, "VG": 24, "XK": 20,
}

# Marcadores que la aplicación escribe en la columna IBAN cuando no hay uno real
IBAN_PLACEHOLDERS = ("", "NO ENCONTRADO", "AMBIGUO")

_RE_IBAN_FORMAT = re.compile(r"^[A-Z]{2}[0-9]{2}[A-Z0-9]{10,30}$")


def normalize_iban(value):
    """Deja el IBAN en mayúsculas y sin espacios ni separadores."""
    if value is None:
        return ""
    return re.sub(r"[\s.\-]", "", str(value)).upper()


def _ccc_digit(block):
    """Control nacional español para entidad y oficina o para los diez dígitos de la cuenta."""
    weights = (1, 2, 4, 8, 5, 10, 9, 7, 3, 6)
    control = 11 - sum(int(n) * weight for n, weight in zip(block, weights)) % 11
    return str({11: 0, 10: 1}.get(control, control))


def iban_is_valid(value):
    return iban_error(value) is None


def iban_error(value):
    """Devuelve el motivo por el que un IBAN no es válido, o None si lo es."""
    iban = normalize_iban(value)
    if not iban or iban in IBAN_PLACEHOLDERS:
        return "falta el IBAN"
    if not _RE_IBAN_FORMAT.match(iban):
        return "el formato no es un IBAN (debe ser 2 letras + 2 dígitos + cuenta)"
    expected_length = IBAN_COUNTRY_LENGTHS.get(iban[:2])
    if expected_length is None:
        return f"no se reconoce el país {iban[:2]} en el catálogo de IBAN"
    if len(iban) != expected_length:
        return f"un IBAN de {iban[:2]} tiene {expected_length} caracteres y este tiene {len(iban)}"
    digits = "".join(str(int(char, 36)) for char in iban[4:] + iban[:4])
    if not 2 <= int(iban[2:4]) <= 98 or int(digits) % 97 != 1:
        return "el dígito de control no cuadra (suele ser una errata)"
    if iban.startswith("ES"):
        account = iban[4:]
        if not account.isdigit():
            return "la cuenta española debe tener 20 cifras después de ES y los dos dígitos de control"
        checks = _ccc_digit("00" + account[:8]) + _ccc_digit(account[10:])
        if account[8:10] != checks:
            return "no coinciden los dígitos de control de la cuenta española (CCC)"
    return None


def clean_db_value(value):
    """Convierte un valor de la BD en texto limpio ('' si está vacío o es NaN)."""
    if value is None:
        return ""
    text = str(value).strip()
    if not text or text.lower() in ("nan", "none", "nat"):
        return ""
    return text


class AccountIndex:
    """Busca por titular y también en sentido inverso para detectar cuentas compartidas."""

    def __init__(self, db):
        self.by_name = defaultdict(dict)
        self.by_iban = defaultdict(set)
        self.records = db.to_dict("records")
        self.numbers = db.attrs.get("excel_rows", range(2, len(self.records) + 2))
        self.duplicates = {}
        seen = {}
        for i, record in enumerate(self.records):
            name = clean_db_value(record.get("NOMBRE"))
            key = provider_key(name)
            iban = normalize_iban(clean_db_value(record.get("IBAN")))
            concept = clean_db_value(record.get("CONCEPTO_NORMA"))
            valid = iban_is_valid(iban)
            if valid:
                # Incluso una fila sin nombre impide dar por segura la titularidad.
                self.by_iban[iban].add(key)
            if not key:
                continue
            self.by_name[key].setdefault((iban, concept), i)
            if valid:
                # Para limpiar, conservar incluso diferencias de acentos en el nombre.
                exact = (unicodedata.normalize("NFC", " ".join(name.lower().split())), iban, concept)
                if exact in seen:
                    self.duplicates[i] = seen[exact]
                else:
                    seen[exact] = i

    def unique(self, name):
        matches = self.by_name.get(provider_key(name), {})
        if len(matches) != 1:
            return None
        ((iban, _), i), = matches.items()
        if len(self.by_iban.get(iban, ())) > 1:
            return None
        return self.records[i]

    def choices(self, names):
        keys = dict.fromkeys(provider_key(name) for name in names)
        return [(self.records[i]["NOMBRE"], iban, concept, self.numbers[i])
                for key in keys for (iban, concept), i in self.by_name.get(key, {}).items()]

    def row_number(self, name, iban, concept=""):
        """Fila de origen si la cuenta y, cuando haga falta, el concepto la identifican."""
        iban = normalize_iban(iban)
        if not iban_is_valid(iban):
            return None
        matches = {text: number for _, account, text, number in self.choices([name]) if account == iban}
        if len(matches) == 1:
            return next(iter(matches.values()))
        return matches.get(clean_db_value(concept))

    def warning(self, name, iban, report_name=None):
        """Razón y referencia a los datos que la persona tiene que comprobar."""
        key, iban = provider_key(name), normalize_iban(iban)
        if not key or iban_error(iban):
            return "", None
        accounts = self.by_name.get(key, {})
        owners = self.by_iban.get(iban, set())
        reasons = []
        if report_name is not None and provider_key(report_name) != key:
            reasons.append(f"En el informe figura «{report_name}»" if report_name else "Falta el nombre en el informe")
        if not any(account == iban for account, _ in accounts):
            reasons.append("El titular y el IBAN no coinciden con la base")
        if owners - {key}:
            reasons.append("El IBAN figura en otra fila con distinto titular o sin nombre")
        if len({account for account, _ in accounts}) > 1:
            reasons.append("Hay varias cuentas para este nombre")
        elif len(accounts) > 1:
            reasons.append("La cuenta tiene distintos conceptos")
        if not reasons:
            return "", None
        # Un cambio en las alternativas obliga a revisar de nuevo sin guardar otras cuentas.
        data = repr((key, iban, provider_key(report_name), sorted(accounts), sorted(owners))).encode("utf-8")
        return ". ".join(reasons), hashlib.sha256(data).hexdigest()


def write_clean_accounts(db, path):
    """Genera un libro operativo con los tres campos. No modifica ni sobrescribe archivos."""
    index = AccountIndex(db)
    if not index.duplicates:
        raise ValueError("No hay repeticiones idénticas que quitar.")
    rows = [record for i, record in enumerate(index.records) if i not in index.duplicates]
    create_accounts_template(path, rows)
    return len(index.duplicates)


def find_db_row(db_df, name):
    """No rellenar una cuenta si existen opciones contradictorias o titularidad compartida."""
    if db_df is None or not REQUIRED_DB_COLUMNS.issubset(db_df.columns):
        return None
    return AccountIndex(db_df).unique(name)


def save_provider_changes(path, changes):
    """Modifica solo los campos solicitados de la primera hoja, sin reconstruir el libro."""
    path = os.path.abspath(path)
    if not path.lower().endswith(".xlsx"):
        raise ValueError("Selecciona un archivo .xlsx para guardar los cambios.")
    original = os.stat(path)
    workbook = openpyxl.load_workbook(path)
    sheet = workbook.worksheets[0]
    columns = _columns(sheet[1])
    indices = {}
    for row in range(2, sheet.max_row + 1):
        key = provider_key(sheet.cell(row, columns["NOMBRE"]).value)
        if key:
            indices.setdefault(key, []).append(row)
    for name, field, previous, value in changes:
        if field not in ("IBAN", "CONCEPTO_NORMA") or (field == "IBAN" and iban_error(value)):
            raise ValueError("No se puede guardar este dato. Comprueba el IBAN y la columna.")
        key = provider_key(name)
        matches = indices.get(key, [])
        if field == "IBAN":
            for row in range(2, sheet.max_row + 1):
                if row not in matches and normalize_iban(sheet.cell(row, columns["IBAN"]).value) == normalize_iban(value):
                    raise ValueError(f"El IBAN ya está en la fila {row} con otro titular. Revisa el Excel antes de cambiarlo.")
        if not key or len(matches) > 1 or bool(matches) != (previous is not None):
            raise ValueError(f"Revisa el proveedor «{name}» en el Excel antes de actualizarlo.")
        if matches:
            row = matches[0]
        else:
            row = sheet.max_row + 1
            cell = sheet.cell(row, columns["NOMBRE"], name)
            cell.data_type = "s"
            indices[key] = [row]
        if field not in columns:
            columns[field] = sheet.max_column + 1
            sheet.cell(1, columns[field], field)
        cell = sheet.cell(row, columns[field])
        if cell.data_type == "f" or clean_db_value(cell.value) != (previous or ""):
            raise ValueError(f"El dato de «{name}» ha cambiado o contiene una fórmula. Revisa el Excel.")
        cell.value = value
        cell.data_type = "s"

    if sheet.auto_filter.ref:
        filtered = CellRange(sheet.auto_filter.ref)
        if filtered.min_row == 1 and filtered.max_row < sheet.max_row:
            filtered.max_row = sheet.max_row
            sheet.auto_filter.ref = str(filtered)

    with tempfile.TemporaryDirectory(dir=os.path.dirname(path)) as folder:
        temporary = os.path.join(folder, "proveedores.xlsx")
        workbook.save(temporary)
        refreshed = read_database(temporary)
        if os.stat(path).st_mtime_ns != original.st_mtime_ns:
            raise ValueError("La base ha cambiado durante el guardado. Vuelve a analizarla.")
        os.chmod(temporary, original.st_mode)
        os.replace(temporary, path)
    return refreshed


def _columns(header):
    positions = {}
    for number, cell in enumerate(header, 1):
        key = "_".join(str(cell.value or "").strip().upper().split())
        if key in DB_COLUMNS:
            if key in positions:
                raise ValueError(f"Se repite la columna {key}. Deja un solo encabezado en la primera fila.")
            positions[key] = number
    missing = REQUIRED_DB_COLUMNS - positions.keys()
    if missing:
        raise ValueError("Faltan columnas en la primera fila de la primera hoja: " + ", ".join(sorted(missing)))
    return positions


def _read_book(path):
    with closing(openpyxl.load_workbook(path, read_only=True, data_only=False)) as book:
        sheet = book.worksheets[0]
        rows = sheet.iter_rows()
        header = next(rows, ())
        columns = _columns(header)
        if "IMPORTE" in [str(cell.value).strip().upper() for cell in header] and sheet.title == "Remesa":
            raise ValueError("Este Excel parece una remesa de salida. Selecciona la base de proveedores.")
        records, row_numbers = [], []
        for number, row in enumerate(rows, 2):
            record = {}
            for key, col in columns.items():
                if col > len(row):
                    record[key] = ""
                    continue
                cell = row[col - 1]
                if cell.data_type in ("f", "e"):
                    raise ValueError(f"Fila {number}, {key}: escribe el valor como texto, sin fórmulas ni errores.")
                record[key] = clean_db_value(cell.value)
            if any(record.values()):
                row_numbers.append(number)
                records.append(record)
        db = pd.DataFrame(records, columns=columns.keys())
        db.attrs["sheet"] = sheet.title
        db.attrs["excel_rows"] = row_numbers
        return db


def read_database(db_path):
    try:
        return _read_book(db_path)
    except PermissionError:
        with tempfile.TemporaryDirectory() as directory:
            copy = shutil.copyfile(db_path, os.path.join(directory, "proveedores.xlsx"))
            return _read_book(copy)


def account_review(db):
    """Una línea por fila, con el IBAN enmascarado y las filas relacionadas."""
    records = db.to_dict("records")
    numbers = db.attrs.get("excel_rows", range(2, len(records) + 2))
    names = defaultdict(lambda: defaultdict(list))
    concepts = defaultdict(lambda: defaultdict(list))
    accounts = defaultdict(lambda: defaultdict(list))
    for i, record in enumerate(records):
        key = provider_key(clean_db_value(record["NOMBRE"]))
        iban = normalize_iban(clean_db_value(record["IBAN"]))
        concept = clean_db_value(record.get("CONCEPTO_NORMA"))
        if key:
            names[key][iban].append(i)
            concepts[key, iban][concept].append(i)
        if iban and not iban_error(iban):
            accounts[iban][key].append(i)

    def related(groups, exclude=None, current=None):
        indices = (i for group, members in groups.items() if group != exclude for i in members if i != current)
        others = [str(numbers[i]) for i in islice(indices, 5)]
        return ", ".join(others[:4]) + ("…" if len(others) > 4 else "")

    review = []
    for i, record in enumerate(records):
        name = clean_db_value(record["NOMBRE"])
        key = provider_key(name)
        iban = normalize_iban(clean_db_value(record["IBAN"]))
        concept = clean_db_value(record.get("CONCEPTO_NORMA"))
        problems, warnings = [], []
        if not key:
            problems.append("Falta el nombre")
        reason = iban_error(iban)
        if reason:
            problems.append(reason[0].upper() + reason[1:])
        if key:
            if len(names[key]) > 1:
                problems.append(f"Mismo nombre con otra cuenta · filas {related(names[key], iban)}")
            options = concepts[key, iban]
            if len(options) > 1:
                problems.append(f"Conceptos distintos para la cuenta · filas {related(options, concept)}")
            if len(options[concept]) > 1:
                repeated = related({concept: options[concept]}, current=i)
                warnings.append(f"Nombre y cuenta repetidos · filas {repeated}")
        if len(accounts.get(iban, {})) > 1:
            warnings.append(f"Cuenta compartida con otro nombre · filas {related(accounts[iban], key)}")
        if len(concept) > 140:
            warnings.append("El concepto se recortará a 140 caracteres")
        status = "Error" if problems else "Aviso" if warnings else "Correcto"
        visible = "•••• " + iban[-4:] if len(iban) >= 8 else "—"
        review.append((numbers[i], name or "—", visible, status, " / ".join(problems + warnings) or "Sin incidencias"))
    return review


REVIEW_SHEET = "Revisión de cuentas"


def export_account_issues(review, path):
    """Copia solo los avisos visibles en el diagnóstico, sin los números de cuenta completos."""
    issues = [row for row in review if row[3] != "Correcto"]
    if not issues:
        raise ValueError("No hay incidencias que guardar.")
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = REVIEW_SHEET
    sheet.freeze_panes = "B2"
    sheet.sheet_view.showGridLines = False
    sheet.append(["Fila del Excel", "Proveedor", "Final del IBAN", "Estado", "Incidencias y filas relacionadas"])
    sheet.row_dimensions[1].height = 30
    for cell, width in zip(sheet[1], (18, 38, 20, 15, 74)):
        sheet.column_dimensions[cell.column_letter].width = width
        cell.fill = PatternFill("solid", fgColor="112940")
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        cell.alignment = Alignment(vertical="center", indent=1)
    colors = {"Aviso": ("FFF8E6", "835008"), "Error": ("FFF1EF", "992F26")}
    for i, row in enumerate(issues, 2):
        bg, fg = colors[row[3]]
        sheet.row_dimensions[i].height = 17 * max(2, len(row[1]) // 30 + 1, len(row[4]) // 55 + 1)
        for j, value in enumerate(row, 1):
            cell = sheet.cell(i, j, value)
            if isinstance(value, str):
                cell.data_type = "s"
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
            cell.fill = PatternFill("solid", fgColor=bg)
            cell.font = Font(name="Calibri", size=11, bold=j in (1, 4), color=fg if j == 4 else "18344D")
    sheet.auto_filter.ref = sheet.dimensions
    sheet.print_title_rows = "1:1"
    sheet.page_setup.orientation = "landscape"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    with open(path, "xb") as file:
        book.save(file)
    return len(issues)


def create_accounts_template(path, records=()):
    """Plantilla sin beneficiarios de ejemplo en la hoja utilizada para pagar."""
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Cuentas"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.sheet_view.showGridLines = True
    sheet.freeze_panes = "B2"
    sheet.sheet_properties.tabColor = "006C65"
    sheet.append(DB_COLUMNS)
    sheet.row_dimensions[1].height = 30
    for cell, width in zip(sheet[1], (38, 42, 60)):
        cell.fill = PatternFill("solid", fgColor="112940")
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF", size=12)
        cell.alignment = Alignment(vertical="center", indent=1)
        sheet.column_dimensions[cell.column_letter].width = width
        sheet.column_dimensions[cell.column_letter].number_format = "@"
    # No formatear filas vacías: Excel las contaría y las altas irían al final.
    for col, prompt in [
        ("A", "Usa el nombre completo tal como aparece en el informe."),
        ("B", "Pega el IBAN como texto. Compruébalo con Revisar cuentas en RemesaPro."),
        ("C", "Opcional. En blanco se usa el concepto configurado en RemesaPro."),
    ]:
        tip = DataValidation(type="textLength", operator="lessThanOrEqual",
                             formula1="140" if col == "C" else "255", showInputMessage=True,
                             showErrorMessage=False)
        tip.promptTitle = "RemesaPro"
        tip.prompt = prompt
        sheet.add_data_validation(tip)
        tip.add(f"{col}2:{col}1048576")

    # Avisos de entrada en Excel. La comprobación de toda la hoja (incluidas
    # las variantes de espacios y guiones) se hace en RemesaPro.
    warning = PatternFill("solid", fgColor="FFF1C7")
    error = PatternFill("solid", fgColor="FFE2DE")
    last = max(10001, len(records) + 1)
    for col in ("A", "B"):
        cells = f"{col}2:{col}{last}"
        sheet.conditional_formatting.add(cells, FormulaRule(
            formula=[f'AND(COUNTA($A2:$C2)>0,LEN(TRIM({col}2))=0)'], fill=error, stopIfTrue=True))
        sheet.conditional_formatting.add(cells, FormulaRule(
            formula=[f'AND({col}2<>"",COUNTIF(${col}$2:${col}${last},{col}2)>1)'], fill=warning))
    sheet.conditional_formatting.add(f"C2:C{last}", FormulaRule(formula=["LEN(C2)>140"], fill=warning))

    guide = book.create_sheet("Guía")
    guide.sheet_view.showGridLines = False
    guide.sheet_properties.tabColor = "52677E"
    guide.column_dimensions["A"].width = 28
    guide.column_dimensions["B"].width = 84
    lines = [
        ("RemesaPro", "Directorio de cuentas · Guía de uso"),
        ("1   Cuentas", "Rellena la primera hoja desde la fila 2. Usa una fila por titular y cuenta. Respeta los encabezados de la fila 1."),
        ("NOMBRE", "Obligatorio. Copia el nombre completo del informe. Los nombres parecidos requieren elegir el titular en RemesaPro."),
        ("IBAN", "Obligatorio. Escribe el IBAN completo, con o sin espacios, como texto. Verifica la titularidad por un canal de confianza."),
        ("CONCEPTO_NORMA", "Opcional. Concepto habitual del titular, hasta 140 caracteres. Déjalo vacío para usar el texto configurado y la descripción del informe."),
        ("Avisos en Excel", "Rojo indica un campo obligatorio vacío. Ámbar señala texto repetido en NOMBRE o IBAN, o un concepto de más de 140 caracteres. Avisos para las primeras 10.000 filas de datos."),
        ("2   Revisión", "Guarda este libro como .xlsx y abre Revisar cuentas en RemesaPro. El diagnóstico no modifica el libro."),
        ("Duplicados", "Revisa las filas repetidas, los titulares con varias cuentas y las cuentas compartidas. Un IBAN válido no acredita la titularidad."),
        ("3   Seguridad", "Guarda el archivo en una carpeta de acceso restringido. No mezcles el directorio con las remesas de salida ni con la cuenta del ordenante."),
    ]
    for index, values in enumerate(lines, 1):
        guide.append(values)
        guide.row_dimensions[index].height = 50 if index > 1 else 38
        for cell in guide[index]:
            cell.font = Font(name="Calibri", size=14 if index == 1 else 11,
                             bold=index == 1 or cell.column == 1,
                             color="FFFFFF" if index == 1 else "006C65" if cell.column == 1 else "18344D")
            cell.fill = PatternFill("solid", fgColor="112940" if index == 1 else "EDF5F8" if index % 2 == 0 else "FFFFFF")
            cell.alignment = Alignment(vertical="center", horizontal="left", indent=1, wrap_text=True)
    for number, record in enumerate(records, 2):
        for col, key in enumerate(DB_COLUMNS, 1):
            cell = sheet.cell(number, col, clean_db_value(record.get(key)))
            cell.number_format = "@"
            cell.data_type = "s"
    if records:
        sheet.auto_filter.ref = sheet.dimensions
    with open(path, "xb") as file:
        book.save(file)
