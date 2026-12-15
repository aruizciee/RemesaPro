import pandas as pd
import pypdf
import os
import re
import difflib
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime
from openpyxl.styles import PatternFill, Font
import threading
import queue
import math
import openpyxl
import tempfile
from decimal import Decimal
import sys
import json
import unicodedata
import platform
import subprocess
from urllib import request as urllib_request
from xml.etree.ElementTree import Element, SubElement, tostring, fromstring, indent
import ssl

from informes_gastos import is_transfer, other_method, read_report, restrict_legacy
from cuentas import (
    AccountIndex, account_review, clean_db_value, create_accounts_template, find_db_row, write_clean_accounts,
    export_account_issues, REVIEW_SHEET,
    iban_error, iban_is_valid, normalize_iban, normalize_text, provider_key, read_database,
    save_provider_changes,
)

# Pre-compiled regex patterns
# Importe con decimales: "1.234,56" / "1,234.56" / "28,92".
# Los límites (?<![\d.,]) y (?!\d) evitan cortar un número por la mitad:
# sin ellos "1.998 €" (mil novecientos noventa y ocho) se leía como "1.99".
_RE_DECIMAL_AMOUNT = re.compile(r"(?<![\d.,])(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})(?!\d)")
# Solo miles, sin parte decimal: "1.256" → 1256. El (?![.,]?\d) evita que
# "1.234,56" genere además un candidato erróneo de 1234.
_RE_THOUSANDS_NODEC = re.compile(r"(?<![\d.,])(\d{1,3}(?:\.\d{3})+)(?![.,]?\d)")
_PDF_AMOUNT = r"(?:\d{1,3}(?:\.\d{3})+(?:,\d{2})?|\d{1,3}(?:,\d{3})+(?:\.\d{2})?|\d+(?:[.,]\d{2})?)"
_RE_CURRENCY_AMOUNT = re.compile(
    rf"(?<![\w.,+−-])({_PDF_AMOUNT})\s*(?:€|EUR\b)", re.IGNORECASE
)
_RE_TOTAL_AMOUNT = re.compile(
    rf"\b(?:total\s+gastos|cantidad\s+total|total)\b\s*:?\s*"
    rf"({_PDF_AMOUNT})(?![\w.,])(?:\s*(?:€|EUR\b))?", re.IGNORECASE
)
_RE_NOMBRE = re.compile(r"[Nn]ombre:\s*(.+)")

APP_VERSION = 7  # Matches GitHub build number

# Configuration defaults
DEFAULT_DB_FILE = "Base datos IBAN proveedores.xlsx"
TEMPLATE_FILE = "FA25_REMESA PAGOS SANTANDER_.xlsx"
OUTPUT_PREFIX = "REMESA_GENERADA_"
DEFAULT_CONCEPT = "NOTA DE GASTOS"  # texto fijo del concepto si la BD no tiene uno
CONCEPT_DEFAULTS = {
    "concepto_defecto": DEFAULT_CONCEPT,          # texto fijo configurable
    "concepto_incluir_descripcion": True,         # añadir la descripción del archivo
}

# De dónde viene el concepto de cada línea: solo los escritos a mano se
# proponen para guardar en la base de datos al generar la remesa.
CONCEPT_FROM_DB = "bd"
CONCEPT_AUTO = "auto"
CONCEPT_MANUAL = "manual"
CONFIG_FILE = "remesa_config.json"
SESSION_FILE = "remesa_session.json"
LOGO_FILE = "ciee logo.png"
ICON_ICO  = "icon.ico"
ICON_PNG  = "icon.png"

# SEPA debtor fields (values loaded from local remesa_config.json, never from code)
SEPA_DEFAULTS = {
    "sepa_nombre": "",
    "sepa_cif": "",
    "sepa_iban": "",
    "sepa_bic": "",
    "sepa_direccion": "",
    "sepa_cp": "",
    "sepa_ciudad": "",
    "sepa_provincia": "",
    "sepa_pais": "ES",
}

def parse_amount(value):
    """
    Parse a numeric value from Excel cell or PDF text string.
    Handles all separator combinations:
      - 28.92      → 28.92   (punto = decimal, 2 dígitos)
      - 28,92      → 28.92   (coma = decimal)
      - 1.256      → 1256.0  (punto = miles, exactamente 3 dígitos tras él)
      - 1.234,56   → 1234.56 (punto = miles, coma = decimal)
      - 1,234.56   → 1234.56 (coma = miles, punto = decimal)
    """
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(' ', '').replace('€', '').replace('$', '')
    if not s:
        return 0.0
    has_comma = ',' in s
    has_dot   = '.' in s
    if has_comma and has_dot:
        # Both present: rightmost separator is the decimal
        if s.rfind(',') > s.rfind('.'):
            # European: 1.234,56
            return float(s.replace('.', '').replace(',', '.'))
        else:
            # US: 1,234.56
            return float(s.replace(',', ''))
    elif has_comma:
        # Only comma: decimal if ≤2 digits follow it, thousands otherwise
        after_comma = s.split(',')[-1]
        if len(after_comma) <= 2:
            return float(s.replace(',', '.'))   # 28,92 → 28.92
        else:
            return float(s.replace(',', ''))    # 1,234 → 1234
    elif has_dot:
        # Only dot: thousands separator if ALL groups after dots are exactly 3 digits
        # e.g. "1.256" → 1256, "1.256.789" → 1256789, but "28.92" → 28.92
        parts = s.split('.')
        if all(len(p) == 3 for p in parts[1:]):
            return float(s.replace('.', ''))    # 1.256 → 1256
        return float(s)                         # 28.92 → 28.92
    else:
        return float(s)


# ── Juego de caracteres admitido por SEPA ─────────────────────────────────────
# Los bancos rechazan caracteres fuera del subconjunto latino básico de SEPA.
SEPA_ALLOWED_CHARS = set(
    "abcdefghijklmnopqrstuvwxyz"
    "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    "0123456789"
    "/-?:().,'+ "
)
SEPA_CHAR_REPLACEMENTS = {
    "&": "y", "€": "EUR", "$": "USD", "%": "por ciento", "@": "(at)",
    "_": "-", "\\": "/", "|": "/", "*": "-", "#": "-", "=": "-",
    "\"": "'", "«": "'", "»": "'", "“": "'", "”": "'", "‘": "'", "’": "'",
    "–": "-", "—": "-", "º": "o", "ª": "a", "ß": "ss", "æ": "ae", "Æ": "AE",
    "ø": "o", "Ø": "O", "å": "a", "Å": "A", "œ": "oe", "Œ": "OE",
}


def sepa_text(value, max_length, fallback=""):
    """Adapta un texto al juego de caracteres SEPA (sin acentos ni símbolos raros)."""
    text = "" if value is None else str(value)
    # Se separan los acentos y se descartan: á→a, ñ→n, ç→c…
    text = "".join(
        char for char in unicodedata.normalize('NFD', text)
        if unicodedata.category(char) != 'Mn'
    )
    converted = []
    for char in text:
        if char in SEPA_ALLOWED_CHARS:
            converted.append(char)
        elif char in SEPA_CHAR_REPLACEMENTS:
            converted.append(SEPA_CHAR_REPLACEMENTS[char])
        else:
            converted.append(" ")
    cleaned = re.sub(r"\s+", " ", "".join(converted)).strip()
    if not cleaned:
        cleaned = fallback
    return cleaned[:max_length].strip()


# ── Estado de cada línea de la remesa ─────────────────────────────────────────
# (estado, color de la fila, es un problema, motivo)
def format_euros(amount):
    return f"{amount:,.2f}".translate(str.maketrans(",.", ".,"))


def payment_total(payments):
    """Suma exactamente las cantidades de dos decimales que recibe el banco."""
    return sum((Decimal(f"{r['IMPORTE']:.2f}") for r in payments), Decimal("0.00"))


def manual_amount(text):
    if not re.fullmatch(r"[+-]?(?:\d+(?:[.,]\d{1,2})?|\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|"
                        r"\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?)",
                        text.strip().removesuffix("€").strip()):
        raise ValueError("Introduce un importe como 1234,56 o 1.234,56.")
    amount = parse_amount(text)
    if not math.isfinite(amount):
        raise ValueError("Importe fuera de rango.")
    return amount


def is_request(record):
    return (record.get("INFORME") or {}).get("tipo") == "Petición"


def review_only(report):
    """Los documentos excluidos en origen no necesitan datos del directorio bancario."""
    return bool(report and (report.get("tipo") == "Petición" or
                            (report.get("estado") and not report.get("confirmable"))))


def reported_name(row):
    """Nombre de origen, independiente del proveedor que se elija en la tabla."""
    report = row.get("INFORME") or {}
    return report.get("nombre", "" if report.get("tipo") == "Gastos" else None)


def review_account(row, index):
    """Mantiene el aviso hasta verificar explícitamente este titular y esta cuenta."""
    if review_only(row.get("INFORME")):
        return
    row["FILA_CUENTA"] = index.row_number(row.get("NOMBRE"), row.get("IBAN"), row.get("CONCEPTO_NORMA"))
    reason, reference = index.warning(row.get("NOMBRE"), row.get("IBAN"), reported_name(row))
    if reference:
        row["CUENTA_PENDIENTE"] = reason
        row["REFERENCIA_CUENTA"] = reference
    else:
        row.pop("CUENTA_PENDIENTE", None)
        row.pop("REFERENCIA_CUENTA", None)
    if not reference or reference != row.get("CUENTA_VERIFICADA"):
        row.pop("CUENTA_VERIFICADA", None)


def confirmed_payment(record):
    """Ligar la revisión manual al titular, cuenta y saldo que se confirmaron."""
    return [provider_key(record.get("NOMBRE")), normalize_iban(record.get("IBAN")), record.get("IMPORTE")]


def payment_issue(record):
    """Clasifica una línea: OK, o el problema que impide pagarla."""
    name = str(record.get('NOMBRE', ''))
    iban = str(record.get('IBAN', ''))
    try:
        amount = float(record.get('IMPORTE', 0) or 0)
    except (TypeError, ValueError):
        amount = 0.0

    report = record.get("INFORME") or {}
    if is_request(record):
        return ("PETICIÓN", "warn", True, "se revisa por separado, fuera de la remesa SEPA")
    if report.get("moneda") and report["moneda"] != "EUR":
        return ("OTRA DIVISA", "warn", True, "SEPA solo admite euros")
    confirmable = report.get("confirmable") and report.get("estado") in {"REVISAR PAGO", "REVISAR PDF"}
    if report.get("estado") and not confirmable:
        return (report["estado"], "warn", True, report.get("motivo"))
    if report.get("tipo") == "Gastos":
        if report.get("moneda") != "EUR":
            return ("REVISAR TOTAL", "warn", True, "no se ha podido confirmar que el saldo esté en euros")
        issue = other_method(report.get("metodo"), record.get("FILENAME", ""))
        if issue:
            return (issue[0], "warn", True, issue[1])
        if not confirmable and not is_transfer(report.get("metodo")):
            return ("REVISAR PAGO", "warn", True, "falta confirmar la forma de pago")
    if record.get("CUENTA_PENDIENTE") and (not record.get("REFERENCIA_CUENTA") or
            record.get("CUENTA_VERIFICADA") != record.get("REFERENCIA_CUENTA")):
        return ("REVISAR CUENTA", "warn", True, record["CUENTA_PENDIENTE"])
    if "ERROR" in name or normalize_iban(iban) == "NOENCONTRADO" or not iban.strip():
        return ("ERROR", "error", True, "no se encontró el proveedor en la base de datos")
    if iban.strip().upper() == "AMBIGUO":
        return ("AMBIGUO", "warn", True, "comprueba el titular y elige una cuenta en el detalle")

    reason = iban_error(iban)
    if reason:
        return ("IBAN NO VÁLIDO", "error", True, f"IBAN incorrecto: {reason}")
    if not clean_db_value(record.get("NOMBRE")) or not sepa_text(name, 70):
        return ("ERROR", "error", True, "falta el nombre del proveedor")
    if name.startswith(("REVISAR:", "AMBIGUO:", "NO NAME (")):
        return ("AMBIGUO", "warn", True, "confirma el nombre del proveedor")
    if confirmable and record.get("PAGO_CONFIRMADO") != confirmed_payment(record):
        return (report["estado"], "warn", True, report["motivo"])
    if report and amount != report.get("importe"):
        return ("REVISAR TOTAL", "warn", True, "el importe no coincide con el saldo del informe")
    if amount >= 1e16:
        return ("ERROR", "error", True, "el importe excede la precisión admitida en el XML")
    if not math.isfinite(amount) or round(amount, 2) <= 0:
        return ("SIN IMPORTE", "warn", True, "el importe debe ser válido y mayor que cero")
    return ("OK", "ok", False, None)


def is_payable(record):
    """True si la línea puede incluirse en el fichero SEPA."""
    return not payment_issue(record)[2]


def find_duplicate_payments(results):
    """Agrupa pagos que se repiten (mismo IBAN e importe) para avisar de dobles pagos."""
    groups = {}
    for record in results:
        if not is_payable(record):
            continue
        key = (normalize_iban(record.get('IBAN')), round(float(record.get('IMPORTE', 0)), 2))
        groups.setdefault(key, []).append(record)
    return [(key, rows) for key, rows in groups.items() if len(rows) > 1]


# ── Datos del ordenante ───────────────────────────────────────────────────────
SEPA_REQUIRED_FIELDS = {
    "sepa_nombre": "Nombre de la empresa",
    "sepa_cif": "CIF/NIF",
    "sepa_iban": "IBAN de la empresa",
}
_RE_BIC = re.compile(r"^[A-Z]{6}[A-Z2-9][A-NP-Z0-9]([A-Z0-9]{3})?$")


def sepa_config_errors(config):
    """Comprueba los datos del ordenante. Devuelve la lista de problemas encontrados."""
    cfg = {**SEPA_DEFAULTS, **{k: v for k, v in (config or {}).items() if k.startswith("sepa_")}}
    errors = []
    for key, label in SEPA_REQUIRED_FIELDS.items():
        if not str(cfg.get(key, "")).strip():
            errors.append(f"Falta «{label}».")
    if cfg["sepa_nombre"] and not sepa_text(cfg["sepa_nombre"], 70):
        errors.append("El nombre de la empresa debe contener caracteres admitidos por SEPA.")
    if len(cfg["sepa_cif"].strip()) > 35:
        errors.append("El CIF/NIF no puede superar los 35 caracteres.")
    debtor_iban = cfg.get("sepa_iban", "")
    if str(debtor_iban).strip():
        reason = iban_error(debtor_iban)
        if reason:
            errors.append(f"El IBAN de la empresa no es válido: {reason}.")
    bic = normalize_iban(cfg.get("sepa_bic", ""))
    if bic and not _RE_BIC.match(bic):
        errors.append("Comprueba el BIC/SWIFT de 8 u 11 caracteres (p. ej. BSCHESMMXXX).")
    pais = str(cfg.get("sepa_pais", "")).strip().upper()
    if pais and not re.fullmatch(r"[A-Z]{2}", pais):
        errors.append("El país debe ser el código ISO de 2 letras (p. ej. ES).")
    return errors


def concept_settings(config):
    """Texto fijo y opciones del concepto por defecto, siempre con valores válidos."""
    config = config or {}
    base = clean_db_value(config.get("concepto_defecto")) or DEFAULT_CONCEPT
    include_description = config.get("concepto_incluir_descripcion",
                                     CONCEPT_DEFAULTS["concepto_incluir_descripcion"])
    return base, bool(include_description)


def description_from_filename(filename):
    """Tramo descriptivo de 'FA26_PROVEEDOR_DESCRIPCION.pdf' → 'DESCRIPCION'.

    Devuelve '' si el archivo no sigue ese patrón, para no colar el nombre del
    proveedor ni el ejercicio en el concepto que ve el banco.
    """
    stem = os.path.splitext(os.path.basename(str(filename)))[0]
    parts = [p.strip() for p in stem.split("_")]
    if len(parts) < 3:
        return ""
    description = " ".join(p for p in parts[2:] if p)
    return re.sub(r"\s+", " ", description).strip()


def build_default_concept(filename, config=None):
    """Concepto de una línea cuando el proveedor no tiene CONCEPTO_NORMA en la BD."""
    base, include_description = concept_settings(config)
    if not include_description:
        return base
    description = description_from_filename(filename)
    return f"{base} {description}".strip() if description else base


class AutocompleteEntry(tk.Entry):
    """Entry con lista desplegable de proveedores.

    Al escribir se muestran los nombres de la base de datos: primero los que
    empiezan por el texto escrito y después los que lo contienen, ignorando
    mayúsculas y acentos. Cuantas más letras se escriben, menos candidatos
    quedan. Flechas ↑/↓ para navegar, Enter para elegir y Esc para cerrar.
    """

    MAX_VISIBLE_ROWS = 10
    _IGNORED_KEYS = {
        "Up", "Down", "Left", "Right", "Return", "KP_Enter", "Escape", "Tab",
        "ISO_Left_Tab", "Shift_L", "Shift_R", "Control_L", "Control_R",
        "Alt_L", "Alt_R", "Caps_Lock", "Home", "End", "Prior", "Next",
    }

    def __init__(self, master, values=None, on_select=None, on_commit=None,
                 on_cancel=None, on_tab=None, on_focus_out=None,
                 max_results=300, **kwargs):
        super().__init__(master, **kwargs)
        self.on_select = on_select        # se eligió un proveedor de la lista
        self.on_commit = on_commit        # Enter sin lista desplegada
        self.on_cancel = on_cancel        # Esc sin lista desplegada
        self.on_tab = on_tab              # Tab (recibe shift: True/False)
        self.on_focus_out = on_focus_out  # el foco salió del campo
        self.max_results = max_results
        self._popup = None
        self._focus_timer = None
        self._listbox = None
        self.set_values(values or [])

        self.bind("<KeyRelease>", self._on_key_release)
        self.bind("<Down>", self._on_down)
        self.bind("<Up>", self._on_up)
        self.bind("<Return>", self._on_return)
        self.bind("<KP_Enter>", self._on_return)
        self.bind("<Tab>", lambda e: self._on_tab(e, shift=False))
        self.bind("<Shift-Tab>", lambda e: self._on_tab(e, shift=True))
        self.bind("<ISO_Left_Tab>", lambda e: self._on_tab(e, shift=True))
        self.bind("<Escape>", self._on_escape)
        self.bind("<FocusOut>", self._on_focus_out_event)
        self.bind("<Destroy>", lambda e: self._destroy_popup())

    # ── Datos ────────────────────────────────────────────────────────────
    def set_values(self, values):
        seen = set()
        clean = []
        for value in values or []:
            text = str(value).strip()
            key = provider_key(text)
            if text and key not in seen:
                seen.add(key)
                clean.append(text)
        clean.sort(key=normalize_text)
        self._values = clean
        self._normalized = [(normalize_text(v), v) for v in clean]

    def matches(self, text):
        """Coincidencias ordenadas: por prefijo, por inicio de palabra y por contenido."""
        target = normalize_text(text)
        if not target:
            return self._values[:self.max_results]
        starts, word_starts, contains = [], [], []
        for norm, original in self._normalized:
            if norm.startswith(target):
                starts.append(original)
            elif any(word.startswith(target) for word in norm.split()):
                word_starts.append(original)
            elif target in norm:
                contains.append(original)
        if len(target) < 2:
            # Con una sola letra se listan solo los que empiezan por ella
            # (nombre o apellido); si no, saldría casi toda la base de datos.
            return (starts + word_starts)[:self.max_results]
        return (starts + word_starts + contains)[:self.max_results]

    # ── Lista desplegable ────────────────────────────────────────────────
    def _popup_alive(self):
        return self._popup is not None and self._popup.winfo_exists()

    def _list_visible(self):
        return self._popup_alive() and self._popup.winfo_viewable()

    def _ensure_popup(self):
        if self._popup_alive():
            return
        self._popup = tk.Toplevel(self)
        self._popup.wm_overrideredirect(True)
        try:
            self._popup.attributes("-topmost", True)
        except tk.TclError:
            pass
        border = tk.Frame(self._popup, bd=1, relief=tk.SOLID, bg="#9e9e9e")
        border.pack(fill=tk.BOTH, expand=True)
        self._listbox = tk.Listbox(
            border, activestyle="none", exportselection=False,
            highlightthickness=0, bd=0,
            selectbackground="#2c7be5", selectforeground="white",
        )
        scrollbar = ttk.Scrollbar(border, orient="vertical", command=self._listbox.yview)
        self._listbox.configure(yscrollcommand=scrollbar.set)
        self._listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self._listbox.bind("<ButtonRelease-1>", lambda e: self._accept_selection())

    def show_list(self, matches=None):
        if matches is None:
            matches = self.matches(self.get())
        if not matches:
            self.hide_list()
            return
        self._ensure_popup()
        self._listbox.delete(0, tk.END)
        for name in matches:
            self._listbox.insert(tk.END, name)
        self._listbox.selection_clear(0, tk.END)
        # Tabulador solo puede aceptar el nombre escrito o una elección explícita.
        key = provider_key(self.get())
        exact = next((i for i, name in enumerate(matches) if provider_key(name) == key), None)
        if exact is not None:
            self._listbox.selection_set(exact)
            self._listbox.activate(exact)
            self._listbox.see(exact)
        self._listbox.configure(height=min(len(matches), self.MAX_VISIBLE_ROWS))

        self._popup.update_idletasks()
        width = max(self.winfo_width(), 280)
        height = self._popup.winfo_reqheight()
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        if y + height > self.winfo_screenheight() and self.winfo_rooty() - height > 0:
            y = self.winfo_rooty() - height
        self._popup.wm_geometry(f"{width}x{height}+{x}+{y}")
        self._popup.deiconify()
        self._popup.lift()

    def hide_list(self):
        if self._popup_alive():
            self._popup.withdraw()

    def _destroy_popup(self):
        if self._focus_timer is not None:
            self.after_cancel(self._focus_timer)
            self._focus_timer = None
        if self._popup_alive():
            try:
                self._popup.destroy()
            except tk.TclError:
                pass
        self._popup = None
        self._listbox = None

    def _move_selection(self, delta):
        if not self._list_visible():
            self.show_list()
            if not self._list_visible():
                return
        size = self._listbox.size()
        if not size:
            return
        current = self._listbox.curselection()
        index = current[0] + delta if current else (0 if delta > 0 else size - 1)
        index = max(0, min(size - 1, index))
        self._listbox.selection_clear(0, tk.END)
        self._listbox.selection_set(index)
        self._listbox.activate(index)
        self._listbox.see(index)

    def _accept_selection(self):
        if not self._list_visible():
            return "break"
        selection = self._listbox.curselection()
        if not selection:
            return "break"
        value = self._listbox.get(selection[0])
        self.delete(0, tk.END)
        self.insert(0, value)
        self.icursor(tk.END)
        self.hide_list()
        if self.on_select:
            self.on_select(value)
        return "break"

    # ── Eventos ──────────────────────────────────────────────────────────
    def _on_key_release(self, event):
        if event.keysym in self._IGNORED_KEYS:
            return
        if event.state & 0x4 and len(event.keysym) == 1:   # Ctrl+letra
            return
        self.show_list()

    def _on_down(self, event):
        self._move_selection(1)
        return "break"

    def _on_up(self, event):
        self._move_selection(-1)
        return "break"

    def _on_return(self, event):
        if self._list_visible():
            if self._listbox.curselection():
                return self._accept_selection()
            self.hide_list()
        if self.on_commit:
            self.on_commit()
            return "break"
        return None

    def _on_tab(self, event, shift=False):
        if self._list_visible():
            if self._listbox.curselection():
                return self._accept_selection()
            self.hide_list()
        if self.on_tab:
            self.on_tab(shift)
            return "break"
        return None

    def _on_escape(self, event):
        if self._list_visible():
            self.hide_list()
            return "break"
        if self.on_cancel:
            self.on_cancel()
            return "break"
        return None

    def _on_focus_out_event(self, event):
        # Se retrasa para que un clic sobre la lista llegue a procesarse.
        if self._focus_timer is not None:
            self.after_cancel(self._focus_timer)
        self._focus_timer = self.after(150, self._close_after_focus_out)

    def _close_after_focus_out(self):
        self._focus_timer = None
        if self._pointer_over_popup():
            return
        self.hide_list()
        if self.on_focus_out:
            self.on_focus_out()

    def _pointer_over_popup(self):
        if not self._list_visible():
            return False
        try:
            x, y = self._popup.winfo_pointerxy()
            left, top = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            return (left <= x <= left + self._popup.winfo_width()
                    and top <= y <= top + self._popup.winfo_height())
        except tk.TclError:
            return False


def dialog_header(window, title):
    tk.Label(window, text=title, bg="#112940", fg="white", font=("Helvetica", 13, "bold"),
             anchor="w", padx=20, pady=14, wraplength=600).pack(fill="x", pady=(0, 10))


class AmbiguityResolverDialog(tk.Toplevel):
    """La persona elige expresamente una fila del directorio. Nunca se presupone la primera."""

    def __init__(self, parent, options, callback, manual_edit_callback, *, explanation, warnings):
        super().__init__(parent)
        self.transient(parent)
        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()
        self.title("Seleccionar proveedor")
        self.geometry(f"{min(1000, parent.winfo_screenwidth()-60)}x{min(440, parent.winfo_screenheight()-90)}")
        self.minsize(700, 365)
        self.callback = callback
        self.options = options
        self.warnings = warnings
        dialog_header(self, "Selecciona la cuenta del proveedor")
        tk.Label(self, text=explanation, wraplength=800, justify="left", anchor="w").pack(
            fill="x", padx=20, pady=(4, 12))

        def edit():
            self.destroy()
            manual_edit_callback()

        actions = tk.Frame(self)
        actions.pack(side="bottom", fill="x", padx=20, pady=14)
        self.use = ttk.Button(actions, text="Usar esta cuenta", command=self.select,
                              style="Main.TButton", state="disabled")
        self.use.pack(side="right")
        ttk.Button(actions, text="Cancelar", command=self.destroy, style="Soft.TButton").pack(side="right", padx=8)
        ttk.Button(actions, text="Editar manualmente", command=edit, style="Soft.TButton").pack(side="left")
        self.notice = tk.Label(self, bg="#fff8e6", fg="#835008", anchor="w", wraplength=800, justify="left",
                               padx=12, pady=10)
        self.notice.pack(side="bottom", fill="x", padx=20, pady=(8, 0))

        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=20)
        columns = ("Fila", "Proveedor", "IBAN", "Concepto")
        self.table = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        for col, width in zip(columns, (65, 225, 305, 230)):
            self.table.heading(col, text=col, anchor="w")
            self.table.column(col, width=width, minwidth=width, stretch=col != "Fila")
        for i, (name, iban, concept, number) in enumerate(options):
            tags = ("error",) if iban_error(iban) else ("stripe",) if i % 2 else ()
            self.table.insert("", "end", iid=str(i), values=(number, name, iban or "Falta el IBAN",
                                                             concept or "Concepto por defecto"), tags=tags)
        self.table.tag_configure("error", foreground="#992f26", background="#fff1ef")
        self.table.tag_configure("stripe", background="#f2f6fa")
        attach_scrollbars(frame, self.table)
        self.table.bind("<<TreeviewSelect>>", self.show_detail)
        self.table.bind("<Return>", lambda _: self.select())
        self.show_detail()

    def show_detail(self, _event=None):
        selected = self.table.selection()
        if not selected:
            self.notice.config(text="Selecciona una fila y comprueba el titular, el IBAN y el concepto antes de continuar.")
            self.use.configure(state="disabled")
            return
        i = int(selected[0])
        name, iban, concept, number = self.options[i]
        reason = iban_error(iban)
        detail = f"Fila {number}  ·  {name}  ·  {iban or 'Sin IBAN'}  ·  {concept or 'Concepto por defecto'}"
        warning = reason or self.warnings[i] or "Verifica la titularidad antes de utilizar esta cuenta."
        self.notice.config(text=detail + "\n" + warning)
        self.use.configure(state="disabled" if reason else "normal")

    def select(self):
        selected = self.table.selection()
        if not selected:
            return
        option = self.options[int(selected[0])]
        if iban_error(option[1]):
            return
        self.callback(*option)
        self.destroy()


class SepaConfigDialog(tk.Toplevel):
    """Dialog to configure SEPA debtor (ordenante) details and the default concept."""
    def __init__(self, parent, config, save_callback):
        super().__init__(parent)
        self.transient(parent)
        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()
        self.title("Configuración · Ordenante SEPA y concepto")
        self.resizable(True, False)
        self.save_callback = save_callback

        dialog_header(self, "Datos del ordenante SEPA")

        form = tk.Frame(self)
        form.pack(fill=tk.X, padx=20, pady=5)
        form.columnconfigure(1, weight=1)

        fields = [
            ("Nombre empresa:", "sepa_nombre"),
            ("CIF/NIF:", "sepa_cif"),
            ("IBAN:", "sepa_iban"),
            ("BIC/SWIFT:", "sepa_bic"),
            ("Dirección:", "sepa_direccion"),
            ("Código Postal:", "sepa_cp"),
            ("Ciudad:", "sepa_ciudad"),
            ("Provincia:", "sepa_provincia"),
            ("País (ISO):", "sepa_pais"),
        ]

        self.vars = {}
        for i, (label, key) in enumerate(fields):
            tk.Label(form, text=label, anchor="w").grid(row=i, column=0, sticky="w", pady=3)
            var = tk.StringVar(value=config.get(key, SEPA_DEFAULTS.get(key, "")))
            ttk.Entry(form, textvariable=var, style="Form.TEntry", width=50).grid(
                row=i, column=1, sticky="ew", pady=2, padx=5)
            self.vars[key] = var

        ttk.Separator(self, orient="horizontal").pack(fill=tk.X, padx=20, pady=10)

        tk.Label(self, text="Concepto de los pagos", font=("Helvetica", 12, "bold")).pack(anchor="w", padx=20)

        concept_frame = tk.Frame(self)
        concept_frame.pack(fill=tk.X, padx=20, pady=5)

        tk.Label(concept_frame, text="Concepto por defecto:", anchor="w").grid(row=0, column=0, sticky="w", pady=3)
        base_concept, include_description = concept_settings(config)
        self.concept_var = tk.StringVar(value=base_concept)
        concept_frame.columnconfigure(1, weight=1)
        ttk.Entry(concept_frame, textvariable=self.concept_var, style="Form.TEntry", width=44).grid(
            row=0, column=1, sticky="ew", pady=3, padx=5)

        self.concept_desc_var = tk.BooleanVar(value=include_description)
        tk.Checkbutton(concept_frame, text="Añadir al concepto la descripción del nombre de archivo", highlightthickness=0,
                       variable=self.concept_desc_var,
                       command=self._update_concept_preview).grid(row=1, column=0, columnspan=2, sticky="w", pady=3)

        self.lbl_concept_preview = tk.Label(concept_frame, text="", fg="#006c65", anchor="w", justify="left", wraplength=560)
        self.lbl_concept_preview.grid(row=2, column=0, columnspan=2, sticky="w")

        tk.Label(concept_frame,
                 text="Solo se usa cuando el proveedor no tiene concepto en la base de datos.",
                 fg="#50677e", anchor="w", justify="left").grid(row=3, column=0, columnspan=2, sticky="w", pady=(3, 0))

        self.concept_var.trace_add("write", lambda *_: self._update_concept_preview())
        self._update_concept_preview()

        btn_frame = tk.Frame(self)
        btn_frame.pack(pady=15)
        ttk.Button(btn_frame, text="Guardar", command=self.save, style="Main.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancelar", command=self.destroy, style="Soft.TButton").pack(side=tk.LEFT, padx=5)

    # Ejemplo real con el patrón de nombre de archivo que usa administración
    PREVIEW_FILENAME = "FA26_ALBERTO RUIZ_Taxi inauguracion.pdf"

    def _update_concept_preview(self):
        """Muestra cómo quedará el concepto que verá el proveedor en su extracto."""
        preview = build_default_concept(self.PREVIEW_FILENAME, {
            "concepto_defecto": self.concept_var.get(),
            "concepto_incluir_descripcion": self.concept_desc_var.get(),
        })
        self.lbl_concept_preview.config(text=f"Ejemplo: «{preview}»")

    def save(self):
        result = {key: var.get().strip() for key, var in self.vars.items()}
        result["concepto_defecto"] = clean_db_value(self.concept_var.get()) or DEFAULT_CONCEPT
        result["concepto_incluir_descripcion"] = bool(self.concept_desc_var.get())
        if self.save_callback:
            self.save_callback(result)
        self.destroy()


class SepaConfigError(ValueError):
    """Los datos del ordenante están incompletos o son incorrectos."""


def build_sepa_xml(results, config, exec_date=None):
    """Generate SEPA Credit Transfer XML (pain.001.001.03) from remesa results."""
    # Sin unos datos del ordenante correctos el banco rechaza el fichero entero
    config_errors = sepa_config_errors(config)
    if config_errors:
        raise SepaConfigError("\n".join(config_errors))

    # Solo se pagan las líneas con IBAN válido (dígito de control) e importe positivo
    valid = [r for r in results if is_payable(r)]

    if not valid:
        return None

    now = datetime.now()
    msg_id = now.strftime("%Y%m%d%H%M%S%f")
    nb_txs = str(len(valid))
    ctrl_sum = f"{payment_total(valid):.2f}"

    # Get config values with defaults
    cfg = {**SEPA_DEFAULTS, **{k: v for k, v in config.items() if k.startswith("sepa_")}}
    base_concept, _ = concept_settings(config)

    ns = "urn:iso:std:iso:20022:tech:xsd:pain.001.001.03"
    doc = Element("Document", xmlns=ns)
    root = SubElement(doc, "CstmrCdtTrfInitn")

    # --- Group Header ---
    grp = SubElement(root, "GrpHdr")
    SubElement(grp, "MsgId").text = msg_id
    SubElement(grp, "CreDtTm").text = now.strftime("%Y-%m-%dT%H:%M:%S")
    SubElement(grp, "NbOfTxs").text = nb_txs
    SubElement(grp, "CtrlSum").text = ctrl_sum
    initg = SubElement(grp, "InitgPty")
    SubElement(initg, "Nm").text = sepa_text(cfg["sepa_nombre"], 70)
    org_id = SubElement(SubElement(SubElement(initg, "Id"), "OrgId"), "Othr")
    SubElement(org_id, "Id").text = cfg["sepa_cif"]

    # --- Payment Information ---
    pmt = SubElement(root, "PmtInf")
    SubElement(pmt, "PmtInfId").text = f"{msg_id}-1"
    SubElement(pmt, "PmtMtd").text = "TRF"
    SubElement(pmt, "BtchBookg").text = "false"
    SubElement(pmt, "NbOfTxs").text = nb_txs
    SubElement(pmt, "CtrlSum").text = ctrl_sum

    svc = SubElement(SubElement(pmt, "PmtTpInf"), "SvcLvl")
    SubElement(svc, "Cd").text = "SEPA"

    if exec_date is not None:
        exec_date = datetime.strptime(exec_date, "%Y-%m-%d").date().isoformat()
    SubElement(pmt, "ReqdExctnDt").text = exec_date or now.date().isoformat()

    # Debtor
    dbtr = SubElement(pmt, "Dbtr")
    SubElement(dbtr, "Nm").text = sepa_text(cfg["sepa_nombre"], 70)
    address = [
        ("PstCd", sepa_text(cfg["sepa_cp"], 16)),
        ("TwnNm", sepa_text(cfg["sepa_ciudad"], 35)),
        ("CtrySubDvsn", sepa_text(cfg["sepa_provincia"], 35)),
        ("Ctry", cfg["sepa_pais"].strip().upper()),
        ("AdrLine", sepa_text(cfg["sepa_direccion"], 70)),
    ]
    if any(value for _, value in address):
        addr = SubElement(dbtr, "PstlAdr")
        for tag, value in address:
            if value:
                SubElement(addr, tag).text = value
    dbtr_org = SubElement(SubElement(SubElement(dbtr, "Id"), "OrgId"), "Othr")
    SubElement(dbtr_org, "Id").text = cfg["sepa_cif"]

    # Debtor Account
    dbtr_acct = SubElement(pmt, "DbtrAcct")
    SubElement(SubElement(dbtr_acct, "Id"), "IBAN").text = normalize_iban(cfg["sepa_iban"])
    SubElement(dbtr_acct, "Ccy").text = "EUR"

    # Debtor Agent (Bank)
    dbtr_agt = SubElement(pmt, "DbtrAgt")
    institution = SubElement(dbtr_agt, "FinInstnId")
    bic = normalize_iban(cfg["sepa_bic"])
    if bic:
        SubElement(institution, "BIC").text = bic
    else:
        SubElement(SubElement(institution, "Othr"), "Id").text = "NOTPROVIDED"

    SubElement(pmt, "ChrgBr").text = "SLEV"

    # --- Credit Transfer Transactions ---
    for i, r in enumerate(valid, 1):
        tx = SubElement(pmt, "CdtTrfTxInf")

        pmt_id = SubElement(tx, "PmtId")
        end2end = f"{msg_id}{i:02d}"
        SubElement(pmt_id, "InstrId").text = end2end
        SubElement(pmt_id, "EndToEndId").text = end2end

        amt = SubElement(tx, "Amt")
        instd = SubElement(amt, "InstdAmt", Ccy="EUR")
        instd.text = f"{r['IMPORTE']:.2f}"

        cdtr = SubElement(tx, "Cdtr")
        # Clean name: remove prefixes like "REVISAR: AMBIGUO: ..."
        clean_name = r['NOMBRE']
        for prefix in ("REVISAR: ", "AMBIGUO: "):
            if clean_name.startswith(prefix):
                clean_name = clean_name[len(prefix):]
        # Máximo 70 caracteres y solo el juego de caracteres admitido por SEPA
        SubElement(cdtr, "Nm").text = sepa_text(clean_name, 70, fallback="BENEFICIARIO")

        cdtr_addr = SubElement(cdtr, "PstlAdr")
        # Derive country from IBAN prefix (first 2 chars)
        iban = normalize_iban(r['IBAN'])
        country = iban[:2] if len(iban) >= 2 else cfg["sepa_pais"]
        SubElement(cdtr_addr, "Ctry").text = country

        cdtr_acct = SubElement(tx, "CdtrAcct")
        SubElement(SubElement(cdtr_acct, "Id"), "IBAN").text = iban

        rmt = SubElement(tx, "RmtInf")
        concept = clean_db_value(r.get('CONCEPTO_NORMA')) or base_concept
        # Máximo 140 caracteres, nunca vacío y sin caracteres que el banco rechace
        SubElement(rmt, "Ustrd").text = sepa_text(concept, 140, fallback=base_concept)

    indent(doc, space="  ")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
            + tostring(doc, encoding="unicode"))


def generate_sepa_xml(results, config, output_path=None, exec_date=None):
    content = build_sepa_xml(results, config, exec_date)
    if not content:
        return None
    if output_path is None:
        output_path = f"REMESA_SEPA_{datetime.now():%Y%m%d_%H%M%S_%f}.xml"
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(content)
    return output_path


def describe_report(report):
    """Resumen del origen y del saldo antes de cualquier edición manual."""
    parts = [report["tipo"], report.get("metodo") or "Sin forma de pago indicada"]
    for field, label in [("gastos", "Total"), ("anticipo", "Anticipo"), ("reembolso", "A reembolsar"),
                         ("devolucion", "A devolver"), ("peticion", "Solicitado")]:
        if field in report:
            parts.append(f"{label} {format_euros(report[field])} {report['moneda']}")
    summary = "  ·  ".join(parts[:2])
    if len(parts) > 2:
        summary += "\n" + "  ·  ".join(parts[2:])
    if report.get("nombre"):
        summary = "Titular del informe  ·  " + report["nombre"] + "\n" + summary
    if report.get("motivo"):
        summary += "\n" + report["motivo"]
    return summary


def open_original(parent, path):
    try:
        if not path or not os.path.isfile(path) or not path.lower().endswith((".pdf", ".xlsx")):
            raise ValueError("No se encuentra el PDF o el Excel original.")
        if platform.system() == "Windows":
            os.startfile(path)
        else:
            subprocess.Popen(["open" if platform.system() == "Darwin" else "xdg-open", path])
    except Exception as exc:
        messagebox.showerror("No se pudo abrir el archivo", str(exc), parent=parent)


class ReadOnlyDialog(tk.Toplevel):
    def __init__(self, parent, row):
        super().__init__(parent)
        self.transient(parent)
        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()
        report = row["INFORME"]
        if is_request(row):
            self.title("Revisar petición de fondos")
            dialog_header(self, "Petición de fondos · Fuera de SEPA")
            amount = (f"{format_euros(report['peticion'])} {report['moneda']}"
                      if "peticion" in report else "Importe no disponible")
            details = [("Solicitante", report.get("nombre")), ("Fecha", report.get("fecha")),
                       ("Descripción", report.get("descripcion")), ("Solicitado", amount)]
            reason = report.get("motivo")
        else:
            self.title("Revisar documento")
            dialog_header(self, report["estado"] + " · Fuera de SEPA")
            details = [("Archivo", row["FILENAME"]), ("Fecha", report.get("fecha")),
                       ("Descripción", report.get("descripcion"))]
            reason = describe_report(report)
        for text, value in details:
            tk.Label(self, text=f"{text}   ·   {value or '—'}", wraplength=500, justify="left").pack(
                anchor="w", padx=20, pady=5)
        tk.Label(self, text=reason, wraplength=480, fg="#50677e", justify="left").pack(padx=20, pady=12)
        ttk.Button(self, text="Abrir PDF" if is_request(row) else "Abrir archivo original", style="Main.TButton",
                   command=lambda: open_original(self, row.get("FULLPATH"))).pack(side="left", padx=20, pady=15)
        ttk.Button(self, text="Cerrar", style="Soft.TButton", command=self.destroy).pack(side="right", padx=20)


class EditDialog(tk.Toplevel):
    def __init__(self, parent, result_data, db_df, save_callback, *, directory=None):
        super().__init__(parent)
        self.transient(parent)
        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()
        self.title("Editar pago")
        self.resizable(True, False)
        self.result_data = result_data.copy()
        self.db_df = db_df
        self.save_callback = save_callback
        self.original = result_data
        
        PADDING = 20
        
        # Current Info
        dialog_header(self, result_data["FILENAME"])
        
        # Form
        input_frame = tk.Frame(self)
        input_frame.pack(fill=tk.X, padx=PADDING)
        input_frame.columnconfigure(1, weight=1)
        
        tk.Label(input_frame, text="Nombre:").grid(row=0, column=0, sticky="w")
        self.name_var = tk.StringVar(value=result_data['NOMBRE'])
        self.name_entry = AutocompleteEntry(
            input_frame, values=self._db_names(), textvariable=self.name_var,
            on_select=self._on_provider_selected, width=48, relief="flat", highlightthickness=1,
            highlightbackground="#bfceda", highlightcolor="#006c65"
        )
        self.name_entry.grid(row=0, column=1, sticky="ew", pady=5, ipady=4)

        tk.Label(input_frame, text="IBAN:").grid(row=1, column=0, sticky="w")
        self.iban_var = tk.StringVar(value=result_data['IBAN'])
        ttk.Entry(input_frame, textvariable=self.iban_var, style="Input.TEntry").grid(
            row=1, column=1, sticky="ew", pady=5)
        
        tk.Label(input_frame, text="Importe:").grid(row=2, column=0, sticky="w")
        self.amount_var = tk.StringVar(value=format_euros(result_data["IMPORTE"]))
        ttk.Entry(input_frame, textvariable=self.amount_var, style="Input.TEntry",
                  state="readonly" if result_data.get("INFORME") else "normal").grid(
            row=2, column=1, sticky="ew", pady=5)

        tk.Label(input_frame, text="Concepto:").grid(row=3, column=0, sticky="w")
        self.concepto_var = tk.StringVar(value=result_data.get('CONCEPTO_NORMA', ''))
        ttk.Entry(input_frame, textvariable=self.concepto_var, style="Input.TEntry").grid(
            row=3, column=1, sticky="ew", pady=5)

        report = result_data.get("INFORME") or {}
        self.account_check = tk.BooleanVar(value=False)
        self.index = directory or (AccountIndex(db_df) if db_df is not None else None)
        self.confirm_var = tk.BooleanVar(value=result_data.get("PAGO_CONFIRMADO") == confirmed_payment(result_data))
        for var in (self.name_var, self.iban_var):
            var.trace_add("write", lambda *_: self.confirm_var.set(False))
        if report:
            summary = describe_report(report)
            tk.Label(self, text=summary, bg="#f2f6fa", fg="#18344d", wraplength=520,
                     anchor="w", justify="left", padx=12, pady=9).pack(fill="x", padx=PADDING, pady=5)
            if report.get("confirmable"):
                tk.Checkbutton(self, text="Confirmo que es un reembolso en euros por transferencia",
                               variable=self.confirm_var, highlightthickness=0).pack(anchor="w", padx=PADDING)
        self.account_note = tk.Label(self, text="", fg="#835008", wraplength=500, justify="left")
        self.account_control = tk.Checkbutton(self, text="He verificado el titular y el IBAN de este pago",
                                              variable=self.account_check, highlightthickness=0)
        # Actions
        btn_frame = tk.Frame(self)
        btn_frame.pack(fill=tk.X, pady=20, padx=PADDING)
        
        def update_account(*_):
            if self.index is None:
                return
            reason, ref = self.index.warning(self.name_var.get(), self.iban_var.get(), reported_name(result_data))
            self.account_check.set(bool(ref and ref == result_data.get("CUENTA_VERIFICADA")))
            number = self.index.row_number(self.name_var.get(), self.iban_var.get(), self.concepto_var.get())
            if reason:
                self.account_note.config(text=reason)
                self.account_note.config(fg="#835008")
                self.account_note.pack(anchor="w", padx=PADDING, before=btn_frame)
                self.account_control.pack(anchor="w", padx=PADDING, before=btn_frame)
            else:
                self.account_control.pack_forget()
                if number:
                    self.account_note.configure(text=f"Base de proveedores  ·  Fila {number}", fg="#006c65")
                    self.account_note.pack(anchor="w", padx=PADDING, before=btn_frame)
                else:
                    self.account_note.pack_forget()
        for var in (self.name_var, self.iban_var):
            var.trace_add("write", update_account)
        update_account()

        # 1. Open PDF
        ttk.Button(btn_frame, text="Abrir archivo original", command=self.open_pdf, style="Soft.TButton").pack(fill=tk.X, pady=5)
        
        # 2. Add to DB Checkbox
        self.add_db_var = tk.BooleanVar(value=False)
        self.chk_db = tk.Checkbutton(btn_frame, text="Guardar nombre e IBAN en la base de proveedores",
                                     highlightthickness=0, variable=self.add_db_var)
        self.chk_db.pack(anchor="w", pady=10)
        if self.db_df is None:
            self.chk_db.configure(state="disabled")
        
        # Save Buttons
        ttk.Button(btn_frame, text="Guardar cambios", command=self.save, style="Main.TButton").pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="Cancelar", command=self.destroy, style="Soft.TButton").pack(side=tk.RIGHT)

    def _db_names(self):
        """Nombres de proveedor disponibles en la base de datos."""
        if self.db_df is None or 'NOMBRE' not in getattr(self.db_df, 'columns', []):
            return []
        return [str(n).strip() for n in self.db_df['NOMBRE'].dropna().tolist() if str(n).strip()]

    def _on_provider_selected(self, name):
        """Al elegir un proveedor se rellenan IBAN y concepto desde la BD."""
        row = self.index.unique(name) if self.index else None
        if row is None:
            self.iban_var.set("")
            return
        self.iban_var.set(clean_db_value(row.get("IBAN")))
        concepto = clean_db_value(row.get('CONCEPTO_NORMA'))
        if concepto or self.original.get("CONCEPTO_ORIGEN") == CONCEPT_FROM_DB:
            self.concepto_var.set(concepto)

    def open_pdf(self):
        open_original(self, self.result_data.get("FULLPATH"))

    def save(self):
        try:
            amount = manual_amount(self.amount_var.get())
        except ValueError as exc:
            messagebox.showerror("Importe no válido", str(exc), parent=self)
            return
        if (provider_key(self.name_var.get()) != provider_key(self.result_data["NOMBRE"])
                and normalize_iban(self.iban_var.get()) == normalize_iban(self.result_data["IBAN"])
                and iban_is_valid(self.iban_var.get()) and not messagebox.askyesno(
                    "Confirmar cuenta", "Has cambiado de proveedor. ¿Mantener el mismo IBAN?", parent=self)):
            return
        if self.result_data.get("INFORME") and amount != self.result_data["INFORME"].get("importe"):
            messagebox.showerror("Saldo del informe", "El importe debe coincidir con el saldo del informe.", parent=self)
            return
        report = self.result_data.get("INFORME") or {}
        name, iban = self.name_var.get().strip(), self.iban_var.get().strip()
        if (self.add_db_var.get() and self.index is not None
                and self.index.warning(name, iban, reported_name(self.result_data))[0] and not self.account_check.get()):
            messagebox.showwarning("Verificar cuenta", "Verifica el titular y el IBAN antes de guardarlos en la base.",
                                   parent=self)
            return
        self.result_data["AMBIGUOUS_CANDIDATES"] = None
        self.result_data["NOMBRE"] = name
        self.result_data["IBAN"] = iban
        if self.index and not iban and self.index.unique(name) is None:
            choices = self.index.choices([name])
            if choices:
                self.result_data["AMBIGUOUS_CANDIDATES"] = list(dict.fromkeys((n, i) for n, i, _, _ in choices))
                self.result_data["IBAN"] = "AMBIGUO"
        if self.index is not None:
            review_account(self.result_data, self.index)
            if self.account_check.get() and self.result_data.get("REFERENCIA_CUENTA"):
                self.result_data["CUENTA_VERIFICADA"] = self.result_data["REFERENCIA_CUENTA"]
            else:
                self.result_data.pop("CUENTA_VERIFICADA", None)
        self.result_data['IMPORTE'] = amount
        if report.get("confirmable"):
            self.result_data["PAGO_CONFIRMADO"] = confirmed_payment(self.result_data) if self.confirm_var.get() else None
        concepto = self.concepto_var.get()
        if concepto != self.result_data.get('CONCEPTO_NORMA', ''):
            self.result_data['CONCEPTO_ORIGEN'] = CONCEPT_MANUAL
        self.result_data['CONCEPTO_NORMA'] = concepto
        
        # Callback to update Treeview
        if self.save_callback:
            self.save_callback(self.original, self.result_data, self.add_db_var.get())
        
        self.destroy()


# ── Auto-update ───────────────────────────────────────────────────────────────────────────
GITHUB_REPO = "aruizciee/RemesaPro"
GITHUB_API_LATEST = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"


def _get_ssl_context():
    """Get SSL context — handles macOS PyInstaller certificate issues."""
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        pass
    return ssl.create_default_context()


def check_for_updates():
    """Check GitHub for a newer release. Returns (new_version, download_url, asset_name) or error string."""
    try:
        ctx = _get_ssl_context()
        req = urllib_request.Request(GITHUB_API_LATEST, headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": "RemesaPro-Updater"
        })
        with urllib_request.urlopen(req, timeout=10, context=ctx) as resp:
            data = json.loads(resp.read().decode())
        tag = data.get("tag_name", "")  # e.g. "build-8"
        remote_version = int(tag.replace("build-", "")) if tag.startswith("build-") else 0
        print(f"[Updater] Local: v{APP_VERSION}, Remote: v{remote_version} (tag: {tag})")
        if remote_version <= APP_VERSION:
            return None
        # Pick the right asset for this OS
        is_mac = platform.system() == "Darwin"
        suffix = "macOS.zip" if is_mac else ".exe"
        for asset in data.get("assets", []):
            if asset["name"].endswith(suffix):
                return (remote_version, asset["browser_download_url"], asset["name"])
        return f"ERROR: No se encontró asset para {'macOS' if is_mac else 'Windows'}"
    except Exception as e:
        return f"ERROR: {e}"


def download_and_apply_update(download_url, asset_name, status_callback=None):
    """Download the new version and replace the current executable."""
    if not getattr(sys, "frozen", False) or platform.system() not in ("Windows", "Darwin"):
        return False
    try:
        if status_callback:
            status_callback("Descargando actualización...")

        # Download to temp location
        tmp_dir = tempfile.mkdtemp()
        tmp_file = os.path.join(tmp_dir, asset_name)
        ctx = _get_ssl_context()
        req = urllib_request.Request(download_url, headers={"User-Agent": "RemesaPro-Updater"})
        with urllib_request.urlopen(req, timeout=60, context=ctx) as resp:
            with open(tmp_file, 'wb') as f:
                f.write(resp.read())

        current_exe = sys.executable  # Path of the running .exe / binary
        is_mac = platform.system() == "Darwin"

        if is_mac:
            # macOS: unzip and replace the .app or binary
            import zipfile
            with zipfile.ZipFile(tmp_file, 'r') as zf:
                zf.extractall(tmp_dir)
            # Find the extracted binary
            extracted = os.path.join(tmp_dir, "RemesaPro")
            if not os.path.exists(extracted):
                # Look for it inside .app bundle
                app_binary = os.path.join(tmp_dir, "RemesaPro.app", "Contents", "MacOS", "RemesaPro")
                if os.path.exists(app_binary):
                    extracted = app_binary
            if os.path.exists(extracted):
                os.chmod(extracted, 0o755)
                backup = current_exe + ".old"
                if os.path.exists(backup):
                    os.remove(backup)
                os.rename(current_exe, backup)
                import shutil
                shutil.copy2(extracted, current_exe)
                os.chmod(current_exe, 0o755)
        else:
            # Windows: rename current exe, move new one in place
            backup = current_exe + ".old"
            if os.path.exists(backup):
                os.remove(backup)
            os.rename(current_exe, backup)
            import shutil
            shutil.copy2(tmp_file, current_exe)

        # Clean up temp
        import shutil
        shutil.rmtree(tmp_dir, ignore_errors=True)

        if status_callback:
            status_callback("Actualización completada")
        return True
    except Exception as e:
        if status_callback:
            status_callback(f"Error al actualizar: {e}")
        return False


def attach_scrollbars(frame, widget):
    """Reserva espacio para las barras solo cuando hay contenido fuera de vista."""
    def scrollbar(orientation, row, column, command, sticky):
        bar = ttk.Scrollbar(frame, orient=orientation, command=command)
        bar.grid(row=row, column=column, sticky=sticky)

        def update(first, last):
            if float(first) <= 0 and float(last) >= 1:
                bar.grid_remove()
            else:
                bar.grid()
            bar.set(first, last)
        return update

    widget.grid(row=0, column=0, sticky="nsew")
    frame.grid_columnconfigure(0, weight=1)
    frame.grid_rowconfigure(0, weight=1)
    widget.configure(yscrollcommand=scrollbar("vertical", 0, 1, widget.yview, "ns"),
                     xscrollcommand=scrollbar("horizontal", 1, 0, widget.xview, "ew"))


class SepaPreviewDialog(tk.Toplevel):
    """El resumen se lee del propio XML para mostrar los datos que verá el banco."""
    def __init__(self, parent, xml_content):
        super().__init__(parent)
        self.transient(parent)
        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()
        self.title("Vista previa SEPA")
        self.geometry(f"{min(1080, parent.winfo_screenwidth()-60)}x{min(630, parent.winfo_screenheight()-100)}")
        self.configure(bg="white")

        payment = fromstring(xml_content).find(".//{*}PmtInf")
        date = datetime.strptime(payment.findtext("{*}ReqdExctnDt"), "%Y-%m-%d")
        total = format_euros(Decimal(payment.findtext("{*}CtrlSum")))
        count = payment.findtext("{*}NbOfTxs")
        title = f"Total SEPA   {total} €     ·     Pagos   {count}     ·     Ejecución   {date:%d/%m/%Y}"
        tk.Label(self, text=title, bg="#112940", fg="white", font=("Helvetica", 13, "bold"),
                 anchor="w", padx=18, pady=16).pack(fill="x")
        ttk.Button(self, text="Cerrar", style="Main.TButton", command=self.destroy).pack(
            side="bottom", anchor="e", padx=16, pady=12)
        tabs = ttk.Notebook(self)
        tabs.pack(fill="both", expand=True, padx=16, pady=(16, 0))

        def add_tab(title, widget, **options):
            frame = ttk.Frame(tabs)
            tabs.add(frame, text=title)
            view = widget(frame, **options)
            attach_scrollbars(frame, view)
            return view

        columns = ("Beneficiario", "IBAN", "Importe (€)", "Concepto")
        self.table = add_tab("  Transferencias  ", ttk.Treeview, columns=columns, show="headings")
        for col, width in zip(columns, (190, 250, 120, 240)):
            width = int(width * max(1.0, self.winfo_fpixels("1i") / 100))
            anchor = "e" if col == "Importe (€)" else "w"
            self.table.heading(col, text=col, anchor=anchor)
            self.table.column(col, width=width, minwidth=width, anchor=anchor)
        self.table.tag_configure("stripe", background="#f2f6fa")
        for i, tx in enumerate(payment.findall("{*}CdtTrfTxInf")):
            values = (tx.findtext("{*}Cdtr/{*}Nm"), tx.findtext("{*}CdtrAcct/{*}Id/{*}IBAN"),
                      format_euros(Decimal(tx.findtext("{*}Amt/{*}InstdAmt"))), tx.findtext("{*}RmtInf/{*}Ustrd"))
            self.table.insert("", "end", values=values, tags=("stripe",) if i % 2 else ())
        raw = add_tab("  Código XML  ", tk.Text, wrap="none", font="TkFixedFont", padx=12, pady=12)
        raw.insert("1.0", xml_content)
        raw.config(state="disabled")


def account_differences(rows, database, *, index=None):
    """Revisar tanto los cambios de IBAN como nuevos homónimos y cuentas compartidas."""
    index = index or AccountIndex(database)
    alerts = []
    for row in rows:
        if is_payable(row):
            reason, ref = index.warning(row["NOMBRE"], row["IBAN"], reported_name(row))
            if ref and ref != row.get("CUENTA_VERIFICADA"):
                alerts.append(f"{row['NOMBRE']} · cuenta terminada en {normalize_iban(row['IBAN'])[-4:]} · {reason}")
    return alerts


class AccountsDialog(tk.Toplevel):
    """Diagnóstico de solo lectura, independiente de la remesa que esté en pantalla."""

    def __init__(self, parent, path, select):
        super().__init__(parent)
        self.title("Revisar cuentas · RemesaPro")
        self.transient(parent)
        self.grab_set()
        self.bind("<Escape>", lambda _: self.destroy())
        self.geometry(f"{min(1080, parent.winfo_screenwidth()-60)}x{min(665, parent.winfo_screenheight()-90)}")
        self.minsize(790, 390)
        self.select = select
        self.path = ""
        self.rows = []
        dialog_header(self, "Cuentas de proveedores")
        tools = tk.Frame(self)
        tools.pack(fill="x", padx=20, pady=5)
        ttk.Button(tools, text="Elegir Excel", style="Main.TButton", command=self.choose).pack(side="left")
        ttk.Button(tools, text="Crear plantilla", style="Soft.TButton", command=self.create).pack(side="left", padx=8)
        self.clean_button = ttk.Button(tools, text="Copia sin duplicados", style="Soft.TButton",
                                       state="disabled", command=self.copy_clean)
        self.clean_button.pack(side="left", padx=(0, 8))
        self.book = tk.Label(tools, text="Selecciona un archivo .xlsx", anchor="w", fg="#50677e")
        self.book.pack(side="left", padx=5, fill="x", expand=True)
        self.recheck = ttk.Button(tools, text="Volver a revisar", style="Soft.TButton",
                                  command=lambda: self.review(self.path), state="disabled")
        self.recheck.pack(side="right", before=self.book)

        summary = tk.Frame(self, bg="#edf5f8", padx=12, pady=8)
        summary.pack(fill="x", padx=20, pady=(8, 12))
        self.stats = tk.Label(summary, fg="#123950", bg="#edf5f8", anchor="w", font=("Helvetica", 11, "bold"))
        self.stats.pack(side="left", fill="x", expand=True)
        search_bar = tk.Frame(self)
        search_bar.pack(fill="x", padx=20, pady=(0, 10))
        tk.Label(search_bar, text="Buscar nombre, fila o final del IBAN", fg="#50677e").pack(side="left")
        self.export_button = ttk.Button(search_bar, text="Guardar incidencias", command=self.export_issues,
                                        style="Soft.TButton", state="disabled")
        self.export_button.pack(side="right", padx=(10, 0))
        self.query = tk.StringVar()
        search = ttk.Entry(search_bar, textvariable=self.query, style="Form.TEntry")
        search.pack(side="left", padx=10, expand=True, fill="x")
        self.bind("<Control-f>", lambda _: search.focus_set())
        self.matches = tk.Label(search_bar, fg="#50677e")
        self.matches.pack(side="right")
        self.only_issues = tk.BooleanVar(value=False)
        tk.Checkbutton(summary, text="Solo incidencias", bg="#edf5f8", highlightthickness=0,
                       variable=self.only_issues, command=self.render).pack(side="right")
        footer = tk.Frame(self)
        footer.pack(side="bottom", fill="x", padx=20, pady=(10, 15))
        self.use_button = ttk.Button(footer, text="Usar este Excel", style="Main.TButton",
                                     command=self.use_book, state="disabled")
        self.use_button.pack(side="right")
        ttk.Button(footer, text="Cerrar", style="Soft.TButton", command=self.destroy).pack(side="right", padx=8)
        tk.Label(footer, text="Revisión de solo lectura. Comprueba la titularidad por separado.",
                 fg="#50677e", wraplength=460, justify="left").pack(side="left")
        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=20)
        columns = ("Fila", "Nombre", "IBAN", "Estado", "Detalle")
        self.table = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        for col, width in zip(columns, (55, 190, 110, 108, 420)):
            self.table.heading(col, text=col, anchor="w")
            self.table.column(col, width=width, minwidth=width, stretch=col in ("Nombre", "Detalle"))
        self.table.tag_configure("Error", foreground="#992f26", background="#fff1ef")
        self.table.tag_configure("Aviso", foreground="#835008", background="#fff8e6")
        self.table.tag_configure("Correcto", foreground="#006c65")
        attach_scrollbars(frame, self.table)
        self.detail = tk.Label(self, text="Selecciona una fila para leer el detalle completo.", fg="#50677e",
                               anchor="w", justify="left", wraplength=740)
        self.detail.pack(side="bottom", fill="x", padx=20, pady=5, before=frame)
        self.table.bind("<<TreeviewSelect>>", self.show_detail)
        self.notice = tk.Label(self.table, text="", wraplength=600, bg="white", fg="#50677e", justify="center")
        self.stats.config(text="La primera hoja necesita NOMBRE e IBAN")
        self.query.trace_add("write", lambda *_: self.render())
        if path:
            self.review(path)
        else:
            self.render()

    def choose(self):
        path = filedialog.askopenfilename(parent=self, title="Elegir base de proveedores", filetypes=[("Excel", "*.xlsx")])
        if path:
            self.review(path)

    def create(self):
        path = filedialog.asksaveasfilename(parent=self, title="Crear una plantilla vacía",
                                            initialfile=DEFAULT_DB_FILE, defaultextension=".xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            create_accounts_template(path)
        except FileExistsError:
            messagebox.showwarning("El archivo ya existe", "Elige un nombre nuevo para conservar el original.", parent=self)
            return
        except Exception as exc:
            messagebox.showerror("No se pudo crear la plantilla", str(exc), parent=self)
            return
        self.review(path)
        messagebox.showinfo("Plantilla creada", "Rellena la primera hoja y guarda el libro. "
                            "Después pulsa «Volver a revisar».", parent=self)

    def export_issues(self):
        path = filedialog.asksaveasfilename(parent=self, title="Guardar todas las incidencias de la revisión",
                                            initialfile="Incidencias de cuentas.xlsx", defaultextension=".xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            count = export_account_issues(self.rows, path)
        except FileExistsError:
            messagebox.showwarning("El archivo ya existe", "Elige un nombre nuevo para conservar el original.", parent=self)
            return
        except Exception as exc:
            messagebox.showerror("No se pudieron guardar las incidencias", str(exc), parent=self)
            return
        messagebox.showinfo("Incidencias guardadas", f"Se han guardado {count} filas con avisos o errores. "
                            "El informe contiene nombres e IBAN enmascarados. Guárdalo en una carpeta privada.",
                            parent=self)

    def copy_clean(self):
        try:
            db = read_database(self.path)
            index = AccountIndex(db)
            duplicates = index.duplicates
            if not duplicates:
                self.review(self.path)
                messagebox.showinfo("Sin repeticiones", "Ya no hay filas idénticas que quitar.", parent=self)
                return
            examples = "\n".join(f"Fila {index.numbers[src]} · se conserva la fila {index.numbers[dest]}"
                                 for src, dest in list(duplicates.items())[:6])
            if not messagebox.askyesno(
                    "Crear copia de cuentas",
                    f"Se omitirán {len(duplicates)} repeticiones de nombre, IBAN válido y concepto.\n{examples}\n\n"
                    "La copia solo contendrá NOMBRE, IBAN y CONCEPTO_NORMA, además de la hoja de ayuda. "
                    "Las cuentas o conceptos distintos se conservan. El Excel original queda intacto.\n\n"
                    "¿Crear la copia?", parent=self):
                return
            path = filedialog.asksaveasfilename(parent=self, title="Guardar base depurada",
                                                initialfile="Cuentas revisadas.xlsx", defaultextension=".xlsx",
                                                filetypes=[("Excel", "*.xlsx")])
            if not path:
                return
            write_clean_accounts(db, path)
        except FileExistsError:
            messagebox.showwarning("El archivo ya existe", "Elige un nombre nuevo. No se ha sobrescrito ningún libro.",
                                   parent=self)
            return
        except Exception as exc:
            messagebox.showerror("No se pudo crear la copia", str(exc), parent=self)
            return
        self.review(path)
        messagebox.showinfo("Copia creada", "Comprueba las incidencias restantes en la copia. "
                            "Pulsa «Usar este Excel» si quieres seleccionarla para el próximo análisis.", parent=self)

    def review(self, path):
        if path != self.path:
            self.query.set("")
            self.only_issues.set(False)
        self.path = path
        self.rows = []
        self.error = ""
        self.use_button.config(state="disabled")
        self.export_button.config(state="disabled")
        self.clean_button.config(state="disabled", text="Copia sin duplicados")
        self.recheck.config(state="normal")
        self.book.config(text=os.path.basename(path))
        try:
            db = read_database(path)
            self.rows = account_review(db)
            duplicates = len(AccountIndex(db).duplicates)
        except Exception as exc:
            self.stats.config(text="No se pudo leer el directorio")
            self.error = str(exc)
            self.render()
            return
        self.book.config(text=f"{os.path.basename(path)}  ·  {db.attrs['sheet']}")
        errors = sum(r[3] == "Error" for r in self.rows)
        warnings = sum(r[3] == "Aviso" for r in self.rows)
        if errors or warnings:
            self.export_button.config(state="normal")
        self.stats.config(text=f"Filas   {len(self.rows)}      Correctas   {len(self.rows) - errors - warnings}"
                               f"      Con errores   {errors}      Con avisos   {warnings}")
        if duplicates:
            self.clean_button.config(text=f"Copia sin duplicados ({duplicates})", state="normal")
        else:
            self.clean_button.config(text="Copia sin duplicados")
        if self.rows:
            self.use_button.config(state="normal")
        self.render()

    def show_detail(self, _event):
        selected = self.table.selection()
        if selected:
            row = self.table.item(selected[0], "values")
            self.detail.configure(text=f"Fila {row[0]} · {row[1]} · {row[4]}")

    def render(self):
        message = getattr(self, "error", "")
        self.detail.configure(text="Selecciona una fila para leer el detalle completo." if self.rows else "")
        self.table.delete(*self.table.get_children())
        query = normalize_text(self.query.get())
        for row in self.rows:
            if self.only_issues.get() and row[3] == "Correcto":
                continue
            if query and query != str(row[0]) and query not in normalize_text(row[1] + " " + row[2]):
                continue
            self.table.insert("", "end", values=row, tags=(row[3],))
        visible = len(self.table.get_children())
        self.matches.configure(text=f"{visible} de {len(self.rows)} filas")
        if visible:
            self.notice.place_forget()
            return
        if not message:
            if self.rows and query:
                message = "Sin coincidencias. Comprueba la búsqueda y el filtro de incidencias."
            elif self.rows:
                message = "No hay incidencias en las cuentas revisadas."
            elif self.path:
                message = "El libro está vacío. Añade un titular por fila a partir de la fila 2."
            else:
                message = ("Elige tu Excel o crea una plantilla vacía.\n"
                           "La primera fila debe contener NOMBRE e IBAN. CONCEPTO_NORMA es opcional.")
        self.notice.config(text=message)
        self.notice.place(relx=.5, rely=.55, anchor="center")

    def use_book(self):
        self.select(self.path)
        self.destroy()


class RemesaApp:
    # Columnas que se pueden editar directamente en la tabla
    EDITABLE_COLUMNS = ("nombre_db", "iban", "importe", "concepto")

    @property
    def loaded_db_df(self):
        return self._database

    @loaded_db_df.setter
    def loaded_db_df(self, database):
        # La aplicación reemplaza la base completa al cargarla o guardar cambios.
        self._database = database
        self.directory = AccountIndex(database) if database is not None else None

    def __init__(self, root):
        self.root = root
        self.root.title("RemesaPro · CIEE")
        width, height = root.winfo_screenwidth(), root.winfo_screenheight()
        # En pantallas con ampliación, reservar espacio para acciones y columnas.
        available_w, available_h = width - 48, height - 90
        scale = max(1.0, root.winfo_fpixels("1i") / 101)
        scale = min(scale, max(1, available_w / 980), max(1, available_h / 590))
        if root.winfo_fpixels("1i") > scale * 102:
            root.tk.call("tk", "scaling", scale * 100 / 72)
        self.root.geometry(f"{min(int(1320*scale), available_w)}x{min(int(800*scale), available_h)}")
        self.root.minsize(min(int(980*scale), available_w), min(int(540*scale), available_h))

        # App icon
        self.base_path = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
        try:
            if platform.system() == "Windows":
                ico_path = os.path.join(self.base_path, ICON_ICO)
                if not os.path.exists(ico_path):
                    ico_path = ICON_ICO
                if os.path.exists(ico_path):
                    self.root.iconbitmap(ico_path)
            else:
                png_path = os.path.join(self.base_path, ICON_PNG)
                if not os.path.exists(png_path):
                    png_path = ICON_PNG
                if os.path.exists(png_path):
                    img = tk.PhotoImage(file=png_path)
                    self.root.iconphoto(True, img)
        except Exception:
            pass


        # Load Config
        self.config = self.load_config()

        self.busy = False
        self.undo_state = None
        self.source = None
        tree_frame = self._build_workspace()

        # Add hidden index column for proper mapping when filtered
        columns = ("idx", "archivo", "nombre_db", "iban", "importe", "concepto", "estado")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="extended")

        # Hide the index column
        self.tree.column("idx", width=0, minwidth=0, stretch=False)
        self.tree.heading("idx", text="")

        self._sort_col = None
        self._sort_reverse = False
        self._update_headings()
        for col, width in zip(columns[1:], (126, 128, 226, 110, 125, 165)):
            width = int(width * scale)
            self.tree.column(col, width=width, minwidth=width, anchor="e" if col == "importe" else "w")

        attach_scrollbars(tree_frame, self.tree)

        self.tree.tag_configure("stripe", background="#f7fafc")
        self.tree.tag_configure("error", background="#fff1ef", foreground="#992f26")
        self.tree.tag_configure("warn", background="#fff8e6", foreground="#835008")
        self.empty = tk.Frame(self.tree, bg="white")
        symbol = tk.Canvas(self.empty, width=58, height=50, bg="white", highlightthickness=0)
        symbol.pack(pady=(0, 12))
        symbol.create_oval(5, 1, 54, 49, fill="#d4f3ec", outline="")
        symbol.create_rectangle(18, 12, 40, 37, fill="white", outline="#006c65", width=2)
        for y in (19, 25, 31):
            symbol.create_line(23, y, 35, y, fill="#006c65", width=2)
        self.empty_title = tk.Label(self.empty, bg="white", fg="#18344d", font=("Helvetica", 15, "bold"))
        self.empty_title.pack()
        self.empty_detail = tk.Label(self.empty, bg="white", fg="#50677e", font=("Helvetica", 10))
        self.empty_detail.pack(pady=(6, 0))

        # Doble clic: edita la celda; en Archivo/Estado abre la ventana de detalle
        self.tree.bind("<Double-1>", self.on_tree_double_click)
        self.tree.bind("<Button-1>", self._on_tree_click, add="+")
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select, add="+")

        # Menú contextual y teclas
        self.tree.bind("<Button-3>", self._show_context_menu)
        self.tree.bind("<Control-z>", self.undo)
        if platform.system() == "Darwin":
            self.tree.bind("<Command-z>", self.undo)
        self.tree.bind("<Delete>", lambda e: self._delete_selected_row())
        self.tree.bind("<F2>", lambda e: (self._edit_focused_cell(), "break")[1])
        self.tree.bind("<Return>", lambda e: (self._edit_focused_cell(), "break")[1])
        self.tree.bind("<Control-c>", self._copy_cells)
        self.tree.bind("<Control-v>", self._paste_cells)
        self.tree.bind("<Control-C>", self._copy_provider)
        self.tree.bind("<Control-V>", self._paste_provider)
        self.tree.bind("<Control-Shift-C>", self._copy_provider)
        self.tree.bind("<Control-Shift-V>", self._paste_provider)

        self._context_menu = tk.Menu(self.root, tearoff=0)
        self._context_menu.add_command(label="Editar celda (F2)", command=self._edit_focused_cell)
        self._context_menu.add_command(label="Editar en ventana…", command=self._edit_selected_row)
        self._context_menu.add_separator()
        self._context_menu.add_command(label="Copiar proveedor (Ctrl+Mayús+C)", command=self._copy_provider)
        self._context_menu.add_command(label="Pegar proveedor (Ctrl+Mayús+V)", command=self._paste_provider)
        self._context_menu.add_separator()
        self._context_menu.add_command(label="Eliminar de la remesa", command=self._delete_selected_row)

        self.current_results = []
        self.loaded_db_df = None

        # Estado de edición en línea y portapapeles
        self._item_by_index = {}
        self._focus_column = "nombre_db"
        self._provider_clipboard = None
        self._editor = None
        self._editor_item = None
        self._editor_column = None
        self._editor_index = None
        self._committing = False

        self.refresh_table(persist=False)

        # Restore previous session if available
        self.root.after_idle(self.load_session)

        # Check for updates on startup (in background thread)
        if getattr(sys, "frozen", False):
            threading.Thread(target=self._auto_check_updates, daemon=True).start()

    def _build_workspace(self):
        """Construye la pantalla de revisión. Los filtros nunca limitan la exportación."""
        root = self.root
        navy, ink, muted = "#112940", "#18344d", "#50677e"
        accent, line, canvas = "#006c65", "#d9e3eb", "#f2f6fa"
        family = {"Windows": "Segoe UI", "Darwin": "Helvetica Neue"}.get(platform.system(), "DejaVu Sans")
        normal, bold = (family, 10), (family, 10, "bold")
        style = ttk.Style(root)
        style.theme_use("clam")
        root.configure(bg=canvas)
        for key, bg, fg, hover in [
            ("Soft", "#eaf0f6", ink, "#dce7f1"), ("Main", accent, "white", "#00564f"),
            ("Nav", "#223e56", "white", "#30516c"), ("Active", "#d4f3ec", "#005e57", "#bdebe2"),
        ]:
            name = key + ".TButton"
            style.configure(name, background=bg, foreground=fg, font=bold, padding=(12, 8),
                            borderwidth=0, relief="flat", anchor="center", focuscolor=fg)
            style.map(name, background=[("disabled", "#edf1f5"), ("active", hover)],
                      foreground=[("disabled", "#738397")])
        for kind in ("Vertical.TScrollbar", "Horizontal.TScrollbar"):
            style.configure(kind, background="#c6d6e0", troughcolor=canvas, bordercolor=canvas,
                            arrowcolor=muted, lightcolor=canvas, darkcolor=canvas)
        style.configure("TNotebook", background="white", borderwidth=0)
        style.configure("TNotebook.Tab", font=bold, background=canvas, padding=(12, 8))
        style.map("TNotebook.Tab", background=[("selected", "#d4f3ec")], foreground=[("selected", accent)])
        for widget in ("Toplevel", "Frame", "Label", "Checkbutton"):
            root.option_add(f"*{widget}.background", "white")
        for widget in ("Label", "Checkbutton", "Entry"):
            root.option_add(f"*{widget}.foreground", ink)
            root.option_add(f"*{widget}.font", normal)
        for name, padding in (("Input.TEntry", 7), ("Form.TEntry", 3)):
            style.configure(name, padding=padding, bordercolor="#bfceda",
                            fieldbackground="white", lightcolor="white", darkcolor="white")
            style.map(name, bordercolor=[("focus", accent)])
        style.configure("Treeview", font=normal, rowheight=max(36, int(root.winfo_fpixels("26p"))),
                        background="white", fieldbackground="white", foreground=ink, borderwidth=0, bordercolor="white", relief="flat")
        style.configure("Treeview.Heading", font=(family, 9, "bold"), padding=(5, 9),
                        background="#e8eff5", foreground="#405870", relief="flat")
        style.map("Treeview", background=[("selected", "#245780")], foreground=[("selected", "white")])
        style.configure("Run.Horizontal.TProgressbar", background=accent, troughcolor=line, borderwidth=0)

        def label(parent, text, font=normal, color=ink):
            return tk.Label(parent, text=text, font=font, bg=parent["bg"], fg=color, anchor="w", bd=0)

        def button(parent, text, command, kind="Soft"):
            return ttk.Button(parent, text=text, command=command, style=kind + ".TButton", width=0, cursor="hand2")

        def panel():
            frame = tk.Frame(root, bg="white", highlightbackground=line, highlightthickness=1)
            frame.pack(fill="x", padx=20, pady=(14, 0))
            return frame

        header = tk.Frame(root, bg=navy, padx=20, pady=12)
        header.pack(fill="x")
        mark = tk.Canvas(header, width=36, height=34, bg=navy, highlightthickness=0)
        mark.pack(side="left", padx=(0, 10))
        for y, color in [(17, "#30b6ac"), (7, "#78ebd7")]:
            mark.create_polygon(0, y, 23, y, 23, y-5, 35, y+5, 23, y+15, 23, y+10, 0, y+10,
                                fill=color)
        label(header, "RemesaPro", (family, 16, "bold"), "white").pack(side="left")
        version = f"v{APP_VERSION}" if getattr(sys, "frozen", False) else "Edición local"
        self.version_label = label(header, f"CIEE   /   {version}", (family, 9), "#b0c9df")
        self.version_label.pack(side="left", padx=16)
        self.settings = button(header, "Configuración", self.open_sepa_config, "Nav")
        self.settings.pack(side="right")
        self.btn_accounts = button(header, "Revisar cuentas", self.open_accounts, "Nav")
        self.btn_accounts.pack(side="right", padx=(8, 8))
        self.btn_update = button(header, "Actualizaciones", self.check_updates_manual, "Nav")
        self.btn_update.pack(side="right", padx=8)

        inputs = panel()
        self.folder_var = tk.StringVar(value=self.config.get("last_folder", ""))
        self.db_var = tk.StringVar(value=self.config.get("last_db", ""))
        self.sepa_date_var = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        self.input_controls = [self.settings, self.btn_update, self.btn_accounts]
        self.path_entries = []
        for col, (title, var, action) in enumerate([
            ("Carpeta de gastos · PDF y Excel", self.folder_var, self.select_folder),
            ("Base de proveedores · Excel", self.db_var, self.select_db),
            ("Fecha SEPA · dd/mm/aaaa", self.sepa_date_var, None),
        ]):
            inputs.columnconfigure(col, weight=int(action is not None))
            field = tk.Frame(inputs, bg="white")
            field.grid(row=0, column=col, sticky="ew", padx=(16, 0), pady=14)
            label(field, title, (family, 9, "bold"), muted).pack(anchor="w", pady=(0, 6))
            entry = ttk.Entry(field, textvariable=var, font=normal, style="Input.TEntry", width=10)
            entry.pack(side="left", fill="x", expand=True)
            self.input_controls.append(entry)
            if action:
                self.path_entries.append(entry)
                var.trace_add("write", self._source_notice)
                browse = button(field, "Elegir", action)
                browse.pack(side="right", padx=(5, 0), before=entry)
                self.input_controls.append(browse)
                entry.xview_moveto(1)
            else:
                self.date_entry = entry
        self.btn_process = button(inputs, "Analizar archivos", self.start_processing_thread, "Main")
        self.btn_process.grid(row=0, column=3, sticky="s", padx=16, pady=14)
        self.progress_var = tk.IntVar()
        self.progressbar = ttk.Progressbar(inputs, variable=self.progress_var, style="Run.Horizontal.TProgressbar")
        self.progressbar.grid(row=1, column=0, columnspan=4, sticky="ew")
        self.progressbar.grid_remove()

        self.source_note = tk.Label(inputs, bg="#fff8e6", fg="#835008", anchor="w", padx=15, pady=5,
                                    text="Rutas modificadas. La tabla y las exportaciones siguen usando el análisis anterior.")
        self.source_note.grid(row=2, column=0, columnspan=4, sticky="ew")
        self.source_note.grid_remove()

        footer = tk.Frame(root, bg="white", padx=20, pady=14)
        footer.pack(side="bottom", fill="x")
        self.total_label = label(footer, "", (family, 16, "bold"), accent)
        self.total_label.pack(side="left")
        self.count_label = label(footer, "", (family, 9), muted)
        self.count_label.pack(side="left", padx=12)
        self.btn_sepa = button(footer, "Generar SEPA XML", self.generate_sepa, "Main")
        self.btn_sepa_preview = button(footer, "Vista previa XML", self.preview_sepa)
        self.btn_save = button(footer, "Guardar Excel", self.save_results)
        for btn in (self.btn_sepa, self.btn_sepa_preview, self.btn_save):
            btn.pack(side="right", padx=(8, 0), before=self.count_label)

        body = panel()
        body.pack_configure(fill="both", expand=True, pady=14)
        bar = tk.Frame(body, bg="white", padx=14, pady=12)
        bar.pack(fill="x")
        self.view = "all"
        self.filters = {}
        for key in ("all", "paid", "issues", "duplicates", "requests"):
            btn = button(bar, "", lambda k=key: self._filter(k))
            btn.pack(side="left", padx=(0, 5))
            self.filters[key] = btn
        self.search_var = tk.StringVar()
        label(bar, "Buscar", color=muted).pack(side="left", padx=(6, 0))
        self.clear = button(bar, "Limpiar", self._reset_view)
        self.clear.pack(side="right")
        self.search_entry = ttk.Entry(bar, textvariable=self.search_var, width=12, font=normal, style="Input.TEntry")
        self.search_entry.pack(side="right", fill="x", expand=True, padx=7)
        self.search_var.trace_add("write", lambda *_: self.refresh_table(persist=False))
        root.bind("<Control-f>", self._focus_search)
        if platform.system() == "Darwin":
            root.bind("<Command-f>", self._focus_search)
        self.search_entry.bind("<Escape>", lambda _: self._reset_view())
        info = tk.Frame(body, bg="white", padx=14, pady=10)
        info.pack(side="bottom", fill="x")
        self.undo_button = button(info, "Deshacer", self.undo)
        self.undo_button.pack(side="left", padx=(0, 12))
        self.lbl_status = label(info, "", (family, 9), muted)
        self.lbl_status.pack(side="left")
        self.HINT_TEXT = "Doble clic para editar   ·   Ctrl+F para buscar   ·   Ctrl+Z para deshacer"
        self.lbl_hint = label(info, self.HINT_TEXT, (family, 9), muted)
        self.lbl_hint.pack(side="right")
        tree_frame = ttk.Frame(body)
        tree_frame.pack(fill="both", expand=True)
        return tree_frame

    def _source_notice(self, *_):
        paths = (self.folder_var.get().strip(), self.db_var.get().strip())
        if self.source and self.source != paths and self.current_results and not self.busy:
            self.source_note.grid()
        else:
            self.source_note.grid_remove()

    def _focus_search(self, event):
        self._commit_edit()
        self.search_entry.focus_set()
        self.search_entry.selection_range(0, "end")
        return "break"

    def _filter(self, key):
        self._commit_edit()
        self.view = key
        self.refresh_table(persist=False)

    def _reset_view(self):
        self._commit_edit()
        only_requests = self.current_results and all(is_request(r) for r in self.current_results)
        self.view = "requests" if only_requests else "all"
        self.search_var.set("")

    def _sort_table(self, col):
        if self.busy:
            return
        self._commit_edit()
        selected = {id(self.current_results[i]) for i in self._selected_indices()}
        col_key = {
            "archivo":    lambda r: r['FILENAME'].lower(),
            "nombre_db":  lambda r: r['NOMBRE'].lower(),
            "iban":       lambda r: r["INFORME"].get("fecha", "") if is_request(r) else r["IBAN"].lower(),
            "importe":    lambda r: r['IMPORTE'],
            "concepto":   lambda r: clean_db_value(r.get('CONCEPTO_NORMA')).lower(),
            "estado":     lambda r: r["INFORME"].get("estado", "") if is_request(r) else payment_issue(r)[0],
        }
        if self._sort_col == col:
            self._sort_reverse = not self._sort_reverse
        else:
            self._sort_col = col
            self._sort_reverse = False

        self.current_results.sort(key=col_key[col], reverse=self._sort_reverse)

        self._update_headings()
        self.refresh_table(selected=[i for i, row in enumerate(self.current_results) if id(row) in selected])

    def _update_headings(self):
        labels = (("Archivo", "Solicitante", "Fecha", "Solicitado", "Descripción", "Estado")
                  if self.view == "requests" else ("Archivo", "Proveedor", "IBAN", "Importe (€)", "Concepto", "Estado"))
        for c, label in zip(self.tree["columns"][1:], labels):
            arrow = (" ▼" if self._sort_reverse else " ▲") if c == self._sort_col else ""
            self.tree.heading(c, text=label + arrow, anchor="e" if c == "importe" else "w",
                              command=lambda key=c: self._sort_table(key))

    def _auto_check_updates(self):
        """Background check on startup — non-intrusive."""
        result = check_for_updates()
        if result and isinstance(result, tuple):
            new_ver, url, name = result
            self.root.after(0, lambda: self._prompt_update(new_ver, url, name))

    def _prompt_update(self, new_ver, url, name):
        """Show update dialog."""
        if not getattr(sys, "frozen", False):
            messagebox.showinfo("Actualización disponible",
                                f"Hay una versión publicada (v{new_ver}). Las actualizaciones automáticas "
                                "solo se aplican al ejecutable instalado.", parent=self.root)
            return
        self.version_label.config(text=f"v{APP_VERSION} (nueva: v{new_ver})", foreground="#ffda91")
        resp = messagebox.askyesno(
            "Actualización disponible",
            f"Hay una nueva versión de RemesaPro (v{new_ver}).\n"
            f"Tu versión actual es v{APP_VERSION}.\n\n"
            f"¿Deseas actualizar ahora?",
            parent=self.root
        )
        if resp:
            self._do_update(url, name, new_ver)

    def check_updates_manual(self):
        """Manual check triggered by button click."""
        self.lbl_status.config(text="Comprobando actualizaciones...")
        self.root.update()
        try:
            result = check_for_updates()
            if isinstance(result, str) and result.startswith("ERROR"):
                # Error message returned
                self.lbl_status.config(text="Error al comprobar")
                messagebox.showerror("Error de actualización",
                                     f"{result}\n\nAPI: {GITHUB_API_LATEST}",
                                     parent=self.root)
            elif result and isinstance(result, tuple):
                new_ver, url, name = result
                self._prompt_update(new_ver, url, name)
            else:
                self.lbl_status.config(text="Listo")
                messagebox.showinfo("Sin actualizaciones",
                                    f"Ya tienes la última versión (v{APP_VERSION}).",
                                    parent=self.root)
        except Exception as e:
            self.lbl_status.config(text="Error al comprobar")
            messagebox.showerror("Error", f"No se pudo comprobar actualizaciones:\n{e}",
                                 parent=self.root)

    def _do_update(self, url, name, new_ver):
        """Download and apply the update."""
        def status_cb(msg):
            self.root.after(0, lambda: self.lbl_status.config(text=msg))

        def run():
            success = download_and_apply_update(url, name, status_cb)
            if success:
                self.root.after(0, lambda: self._restart_after_update(new_ver))
            else:
                self.root.after(0, lambda: messagebox.showerror(
                    "Error", "No se pudo actualizar. Inténtalo de nuevo.", parent=self.root))

        threading.Thread(target=run, daemon=True).start()

    def _restart_after_update(self, new_ver):
        """Prompt user to restart the app after successful update."""
        self.version_label.config(text=f"v{new_ver}", foreground="#78ebd7")
        resp = messagebox.askyesno(
            "Actualización completada",
            f"RemesaPro se ha actualizado a v{new_ver}.\n"
            f"¿Reiniciar ahora?",
            parent=self.root
        )
        if resp:
            # Restart the application
            exe = sys.executable
            if getattr(sys, 'frozen', False):
                # PyInstaller frozen app
                os.execv(exe, [exe])
            else:
                os.execv(sys.executable, [sys.executable] + sys.argv)

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, 'r') as f: return json.load(f)
            except (json.JSONDecodeError, IOError):
                pass
        return {}

    def save_config(self):
        self.config["last_folder"] = self.folder_var.get()
        self.config["last_db"] = self.db_var.get()
        try:
            with open(CONFIG_FILE, 'w') as f: json.dump(self.config, f)
        except IOError:
            pass

    def save_session(self):
        try:
            serializable = []
            for r in self.current_results:
                entry = dict(r)
                # Las cuentas sugeridas se leen de nuevo al restaurar la sesión.
                if entry.get('AMBIGUOUS_CANDIDATES'):
                    names = dict.fromkeys(c[0] for c in entry['AMBIGUOUS_CANDIDATES'])
                    entry['AMBIGUOUS_CANDIDATES'] = [[name, ""] for name in names]
                serializable.append(entry)
            session = {
                'saved_at': datetime.now().strftime("%d/%m/%Y %H:%M"),
                'folder': self.source[0] if self.source else self.folder_var.get(),
                'db': self.source[1] if self.source else self.db_var.get(),
                'results': serializable,
            }
            with tempfile.TemporaryDirectory(dir=os.path.abspath(os.path.dirname(SESSION_FILE))) as folder:
                path = os.path.join(folder, "session.json")
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(session, f, ensure_ascii=False, indent=2)
                os.replace(path, SESSION_FILE)
        except (OSError, ValueError, TypeError):
            self.lbl_status.config(text="No se pudo guardar la sesión. Guarda una copia en Excel.")

    def load_session(self):
        if self.busy or self.current_results or not os.path.exists(SESSION_FILE):
            return
        try:
            with open(SESSION_FILE, 'r', encoding='utf-8') as f:
                session = json.load(f)
        except (json.JSONDecodeError, IOError):
            return

        results = session.get('results', [])
        if not results:
            return

        saved_at = session.get('saved_at', 'desconocido')
        folder = session.get('folder', '')
        resp = messagebox.askyesno(
            "Sesión anterior encontrada",
            f"Se encontró una sesión guardada el {saved_at}.\n"
            f"Carpeta: {os.path.basename(folder) or folder}\n"
            f"Registros: {len(results)}\n\n"
            "¿Restaurar la sesión anterior?",
            parent=self.root
        )
        if not resp:
            return

        # Restore folder/db fields
        if folder:
            self.folder_var.set(folder)
        db = session.get('db', '')
        if db:
            self.db_var.set(db)

        for entry in self.path_entries:
            entry.xview_moveto(1)

        # Restore results (convert AMBIGUOUS_CANDIDATES back to list of tuples)
        for r in results:
            if not r.get("INFORME") and r.get("FILENAME", "").lower().endswith((".pdf", ".xlsx")):
                r["INFORME"] = {"tipo": "Sesión anterior", "estado": "REANALIZAR",
                                "importe": r.get("IMPORTE", 0.0),
                                "motivo": "Vuelve a analizar el documento para comprobar el saldo"}
            if r.get('AMBIGUOUS_CANDIDATES'):
                r['AMBIGUOUS_CANDIDATES'] = [tuple(c) for c in r['AMBIGUOUS_CANDIDATES']]
        self.current_results = results
        if results and all(is_request(r) for r in results):
            self.view = "requests"
        self.source = (folder, db)

        # Try to reload the DB so edits/additions still work
        if db and os.path.exists(db):
            self.loaded_db_df = load_database(db)

        self.refresh_table(persist=False)

    def select_folder(self):
        f = filedialog.askdirectory(title="Selecciona la carpeta de gastos", initialdir=self.config.get("last_folder", "."))
        if f:
            self.folder_var.set(f)
            self.path_entries[0].xview_moveto(1)

    def open_accounts(self):
        def select(path):
            self.db_var.set(path)
            self.path_entries[1].xview_moveto(1)
        AccountsDialog(self.root, self.db_var.get().strip(), select)

    def select_db(self):
        f = filedialog.askopenfilename(title="Selecciona Base de Datos", filetypes=[("Excel Files", "*.xlsx")], initialdir=os.path.dirname(self.config.get("last_db", ".")))
        if f:
            self.db_var.set(f)
            self.path_entries[1].xview_moveto(1)

    def _show_context_menu(self, event):
        item_id = self.tree.identify_row(event.y)
        if not item_id:
            return
        if self.view == "requests":
            self._open_row_dialog(self._row_index(item_id))
            return "break"
        if item_id not in self.tree.selection():
            self.tree.selection_set(item_id)
        self.tree.focus(item_id)
        column_name = self._column_name(self.tree.identify_column(event.x))
        if column_name in self.EDITABLE_COLUMNS:
            self._focus_column = column_name
        self._context_menu.tk_popup(event.x_root, event.y_root)

    def _edit_selected_row(self):
        items = self._selected_items()
        index = self._row_index(items[0]) if items else None
        if index is None:
            return
        self._open_row_dialog(index)

    def _open_row_dialog(self, index):
        result_item = self.current_results[index]
        if review_only(result_item.get("INFORME")):
            ReadOnlyDialog(self.root, result_item)
        elif result_item.get('AMBIGUOUS_CANDIDATES'):
            self.show_ambiguity_resolver(result_item)
        else:
            EditDialog(self.root, result_item, self.loaded_db_df, self.on_edit_save, directory=self.directory)

    def _snapshot(self):
        # Los candidatos son de solo lectura y se sustituyen al resolver una fila.
        return [r.copy() for r in self.current_results]

    def undo(self, event=None):
        """Restaura la última edición local, sin tocar el libro ni archivos exportados."""
        if self.busy or self.undo_state is None or self.view == "requests":
            return "break"
        self._close_editor()
        self.current_results, self.undo_state = self.undo_state, None
        self._sort_col = None
        self._update_headings()
        self.tree.delete(*self.tree.get_children())
        self._reset_view()
        self.save_session()
        self.lbl_status.config(text="Último cambio deshecho en la remesa")
        return "break"

    def _delete_selected_row(self):
        if self.view == "requests":
            return
        indices = sorted(set(self._selected_indices()), reverse=True)
        if not indices:
            return
        if len(indices) == 1:
            question = (f"¿Eliminar '{self.current_results[indices[0]]['FILENAME']}' de la remesa?"
                        "\n\nNo se borrará el archivo original.")
        else:
            question = (f"¿Eliminar {len(indices)} registros de la remesa?"
                        "\n\nNo se borrarán los archivos originales.")
        if not messagebox.askyesno("Eliminar registros", question, parent=self.root):
            return
        self.undo_state = self._snapshot()
        for index in indices:
            del self.current_results[index]
        self.refresh_table(selected=[])

    def on_tree_double_click(self, event):
        item_id = self.tree.identify_row(event.y)
        if not item_id:
            return "break"
        column_name = self._column_name(self.tree.identify_column(event.x))

        # Doble clic en Nombre/IBAN/Importe/Concepto → edición directa en la tabla
        if self.view != "requests" and column_name in self.EDITABLE_COLUMNS:
            self.tree.selection_set(item_id)
            self.tree.focus(item_id)
            self._focus_column = column_name
            self._begin_edit(item_id, column_name)
            return "break"

        # Doble clic en Archivo/Estado → ventana de detalle (o resolver ambigüedad)
        index = self._row_index(item_id)
        if index is not None:
            self._open_row_dialog(index)
        return "break"

    
    def show_ambiguity_resolver(self, result_item):
        candidates = result_item["AMBIGUOUS_CANDIDATES"]
        directory = self.directory
        options = directory.choices(name for name, _ in candidates) if directory else []
        if not options:
            EditDialog(self.root, result_item, self.loaded_db_df, self.on_edit_save, directory=self.directory)
            return

        def on_select(name, iban, concept, number):
            self.undo_state = self._snapshot()
            result_item.update(NOMBRE=name, IBAN=iban, AMBIGUOUS_CANDIDATES=None, FILA_CUENTA=number)
            if concept:
                result_item["CONCEPTO_NORMA"] = concept
                result_item["CONCEPTO_ORIGEN"] = CONCEPT_FROM_DB
            elif result_item.get("CONCEPTO_ORIGEN") == CONCEPT_FROM_DB:
                result_item["CONCEPTO_NORMA"] = default_for_record(result_item, self.config)
                result_item["CONCEPTO_ORIGEN"] = CONCEPT_AUTO
            review_account(result_item, directory)
            if result_item.get("REFERENCIA_CUENTA"):
                result_item["CUENTA_VERIFICADA"] = result_item["REFERENCIA_CUENTA"]
            self.refresh_table()

        def on_manual_edit():
            EditDialog(self.root, result_item, self.loaded_db_df, self.on_edit_save, directory=self.directory)

        warnings = []
        for name, iban, _, _ in options:
            owners = directory.by_iban.get(iban, set()) - {provider_key(name)}
            if owners:
                others = [n for n, other, _, _ in directory.choices(sorted(owners)) if other == iban]
                if "" in owners:
                    others.append("una fila sin nombre")
                shared = ", ".join(dict.fromkeys(others[:4]))
                warnings.append("Cuenta compartida. También figura con " + shared + ". Verifica la titularidad.")
            else:
                warnings.append("")
        original = reported_name(result_item) or result_item["NOMBRE"].removeprefix("REVISAR: ")
        detail = f"{result_item['FILENAME']}  ·  Nombre de origen  ·  {original}"
        if any(warnings):
            detail += "\nHay una cuenta compartida con otro titular. Compruébala antes de elegir."
        AmbiguityResolverDialog(self.root, options, on_select, on_manual_edit, explanation=detail, warnings=warnings)

    def on_edit_save(self, original, updated_item, add_to_db):
        if original != updated_item:
            self.undo_state = self._snapshot()
            original.clear()
            original.update(updated_item)
        if add_to_db and self.loaded_db_df is not None:
            self.save_new_db_entry(updated_item['NOMBRE'], updated_item['IBAN'])

        # Refresh GUI
        self.refresh_table()

    def _warn_invalid_db_ibans(self):
        """Avisa (sin bloquear) de los IBAN incorrectos que haya en la base de datos."""
        if self.loaded_db_df is None:
            return
        issues = [r for r in account_review(self.loaded_db_df) if r[3] != "Correcto"]
        if not issues:
            return
        detail = "\n".join(f"Fila {r[0]} · {r[4]}" for r in issues[:5])
        messagebox.showwarning(
            "Revisar cuentas",
            f"Hay {len(issues)} fila(s) con incidencias en la base de proveedores.\n\n{detail}\n\n"
            "Pulsa «Revisar cuentas» para ver el detalle. Las cuentas en conflicto requieren selección manual.",
            parent=self.root)

    def save_new_db_entry(self, name, iban):
        reason = iban_error(iban)
        if reason or not name.strip():
            messagebox.showerror("Cuenta no guardada", reason or "Falta el nombre del proveedor.", parent=self.root)
            return
        existing = self.directory.unique(name) if self.directory else None
        previous = None if existing is None else clean_db_value(existing.get("IBAN"))
        if previous is not None:
            if normalize_iban(previous) == normalize_iban(iban):
                return
            if not messagebox.askyesno("Cambiar cuenta del proveedor",
                                       f"¿Cambiar el IBAN de {name} en la base de proveedores?\n\n"
                                       f"Actual: {previous}\nNuevo: {iban}", parent=self.root):
                return
        try:
            path = self.source[1] if self.source else self.db_var.get()
            self.loaded_db_df = save_provider_changes(path, [(name, "IBAN", previous, iban)])
            messagebox.showinfo("Base de proveedores", f"Se ha guardado «{name}».")
        except Exception as exc:
            messagebox.showerror("No se pudo guardar el proveedor", str(exc), parent=self.root)

    # ── Conceptos escritos a mano → base de datos ────────────────────────
    def _pending_concept_updates(self):
        """Conceptos escritos a mano que todavía no están en la base de datos.

        Devuelve [(nombre_en_bd, concepto_nuevo, concepto_actual)]. Los conceptos
        automáticos no entran: solo se guarda lo que ha escrito el usuario.
        """
        if self.loaded_db_df is None or 'NOMBRE' not in getattr(self.loaded_db_df, 'columns', []):
            return []

        updates = {}
        conflicting = set()
        for r in self.current_results:
            if not is_payable(r) or r.get('CONCEPTO_ORIGEN') != CONCEPT_MANUAL:
                continue
            concepto = clean_db_value(r.get('CONCEPTO_NORMA'))
            nombre = clean_db_value(r.get('NOMBRE'))
            if not concepto or not nombre:
                continue
            row = self.directory.unique(nombre)
            if row is None or normalize_iban(row.get("IBAN")) != normalize_iban(r.get("IBAN")):
                continue  # proveedor que no está en la BD: se añade desde el diálogo de edición
            actual = clean_db_value(row.get('CONCEPTO_NORMA'))
            if actual == concepto:
                continue
            key = provider_key(nombre)
            if key in updates and updates[key][1] != concepto:
                conflicting.add(key)
            updates[key] = (clean_db_value(row.get('NOMBRE')), concepto, actual)
        # Conceptos particulares diferentes para el mismo proveedor no cambian su valor habitual.
        return [change for key, change in updates.items() if key not in conflicting]

    def _confirm_concept_updates(self, updates):
        detail = "\n".join(
            f"• {nombre}: {actual or '(vacío)'} → {concepto}"
            for nombre, concepto, actual in updates[:12]
        )
        if len(updates) > 12:
            detail += f"\n… y {len(updates) - 12} más"
        return messagebox.askyesno(
            "Guardar conceptos en la base de datos",
            f"Has escrito el concepto de {len(updates)} proveedor(es).\n\n{detail}\n\n"
            "¿Guardarlos en la base de datos para usarlos en las próximas remesas?",
            parent=self.root)

    def _write_concepts_to_db(self, updates):
        """Escribe CONCEPTO_NORMA en el Excel de la BD. Devuelve True si se guardó."""
        db_path = self.source[1] if self.source else self.db_var.get()
        try:
            changes = [(name, "CONCEPTO_NORMA", old, new) for name, new, old in updates]
            self.loaded_db_df = save_provider_changes(db_path, changes)
            return True
        except PermissionError:
            messagebox.showwarning(
                "Base de datos abierta",
                "No se han podido guardar los conceptos porque el Excel de la base de datos "
                "está abierto. Ciérralo y vuelve a generar la remesa si quieres guardarlos.",
                parent=self.root)
        except Exception as e:
            messagebox.showerror("Error BD", f"Error al guardar los conceptos en la BD: {e}",
                                 parent=self.root)
        return False

    def store_manual_concepts(self):
        """Tras generar el SEPA, ofrece guardar los conceptos escritos a mano."""
        updates = self._pending_concept_updates()
        if not updates:
            return
        if not self._confirm_concept_updates(updates):
            return
        if not self._write_concepts_to_db(updates):
            return

        guardados = {provider_key(nombre) for nombre, _c, _a in updates}
        for r in self.current_results:
            if provider_key(clean_db_value(r.get('NOMBRE'))) in guardados:
                r['CONCEPTO_ORIGEN'] = CONCEPT_FROM_DB
        self.save_session()
        self.lbl_status.config(text=f"{len(updates)} concepto(s) guardado(s) en la base de datos.")

    def start_processing_thread(self):
        if self.busy or self._commit_edit() is False:
            return
        folder, db = self.folder_var.get().strip(), self.db_var.get().strip()
        if not os.path.isdir(folder):
            messagebox.showerror("Carpeta de gastos", "Elige una carpeta válida con archivos PDF o Excel.")
            return
        if not os.path.isfile(db):
            messagebox.showerror("Base de proveedores", "Elige un archivo Excel válido.")
            return
        if self.current_results and not messagebox.askyesno(
                "Nuevo análisis", "Si el análisis encuentra archivos, sustituirá la remesa actual "
                "y sus cambios manuales. ¿Continuar?", parent=self.root):
            return
        self.busy = True
        self.cancelled = threading.Event()
        self.btn_process.config(text="Cancelar análisis", command=self._cancel_analysis)
        self.progressbar.grid()
        self.progress_var.set(0)
        self.refresh_table(persist=False)
        self.events = queue.SimpleQueue()
        threading.Thread(target=self.run_process, args=(folder, db, self.config.copy()), daemon=True).start()
        self.root.after(50, self._poll_analysis)

    def _cancel_analysis(self):
        self.cancelled.set()
        self.btn_process.config(state="disabled", text="Cancelando…")
        self.empty_detail.config(text="Terminando la lectura del archivo actual…")

    def run_process(self, folder, db, config):
        """El hilo de lectura no accede a Tk ni modifica la remesa activa."""
        try:
            database = read_database(db)

            def progress(current, total):
                if self.cancelled.is_set():
                    raise InterruptedError
                self.events.put(("progress", (current, total)))
            rows = generate_remesa_data(folder, database, progress, config, db_path=db)
            self.events.put(("done", (folder, db, database, rows)))
        except Exception as error:
            self.events.put(("error", str(error)))

    def _poll_analysis(self):
        while not self.events.empty():
            kind, data = self.events.get()
            if kind == "progress":
                current, total = data
                self.progress_var.set(int(current * 100 / total))
                self.lbl_status.config(text=f"Analizando {current} de {total} archivos")
                continue
            self.busy = False
            self.btn_process.config(text="Analizar archivos", state="normal", command=self.start_processing_thread)
            self.progressbar.grid_remove()
            if self.cancelled.is_set():
                self.refresh_table(persist=False)
                self.lbl_status.config(text="Análisis cancelado")
                return
            if kind == "error" or not data[3]:
                self.refresh_table(persist=False)
                if kind == "error":
                    messagebox.showerror("No se pudo analizar", data, parent=self.root)
                else:
                    messagebox.showinfo("Carpeta vacía", "No se encontraron notas de gasto PDF o Excel.", parent=self.root)
                return
            folder, db, self.loaded_db_df, self.current_results = data
            self.source = (folder, db)
            self.undo_state = None
            self._provider_clipboard = None
            self.tree.delete(*self.tree.get_children())
            self._sort_col = None
            self._update_headings()
            self._reset_view()
            self.save_config()
            self.save_session()
            self._warn_invalid_db_ibans()
            return
        self.root.after(50, self._poll_analysis)

    def refresh_table(self, persist=True, selected=None):
        previous_selection = self._selected_indices() if selected is None else selected
        self._close_editor()
        self.tree.delete(*self.tree.get_children())
        self._item_by_index = {}
        self._update_headings()
        self.lbl_hint.config(text=self.HINT_TEXT, foreground="#50677e")
        rows = [] if self.busy else self.current_results
        if self.directory is not None and rows:
            for record in rows:
                review_account(record, self.directory)
        duplicates = {id(r) for _, group in find_duplicate_payments(rows) for r in group}
        search = normalize_text(self.search_var.get())
        requests = sum(1 for r in rows if is_request(r))
        expenses = len(rows) - requests
        paid = []
        for idx, r in enumerate(rows):
            status, tag, problem, _ = payment_issue(r)
            duplicate = id(r) in duplicates
            if not problem:
                paid.append(r)
            if (self.view == "requests") != is_request(r):
                continue
            if ((self.view == "issues" and not problem) or
                    (self.view == "paid" and problem) or
                    (self.view == "duplicates" and not duplicate)):
                continue
            if duplicate:
                status, tag = "POSIBLE DUPLICADO", "warn"
            amount = format_euros(r["IMPORTE"])
            report = r.get("INFORME") or {}
            if report.get("estado") and not report.get("confirmable"):
                amount = "—"
            if is_request(r):
                amount = (f"{format_euros(report['peticion'])} {report['moneda']}"
                          if "peticion" in report else "—")
                values = (r["FILENAME"], report.get("nombre", ""), report.get("fecha", ""), amount,
                          report.get("descripcion", ""), report.get("estado", "PETICIÓN"))
                tag = "ok" if report.get("estado") == "PETICIÓN" else "warn"
            else:
                values = (r["FILENAME"], r["NOMBRE"], r["IBAN"], amount, r.get("CONCEPTO_NORMA", ""), status)
            if search:
                haystack = normalize_text(" ".join(map(str, values)))
                if (search not in haystack and search not in f"{r['IMPORTE']:.2f}"
                        and search not in amount.replace(".", "")
                        and search.replace(" ", "") not in normalize_text(r["IBAN"]).replace(" ", "")):
                    continue
            if tag == "ok" and len(self._item_by_index) % 2:
                tag = "stripe"
            self._item_by_index[idx] = self.tree.insert("", "end", values=(idx, *values), tags=(tag,))

        self._source_notice()
        self.duplicate_ids = duplicates
        self._select_indices(previous_selection)
        for key, title, count in [
            ("all", "Gastos", expenses), ("paid", "En SEPA", len(paid)),
            ("issues", "Incidencias", expenses - len(paid)),
            ("duplicates", "Duplicados", len(duplicates)), ("requests", "Peticiones", requests),
        ]:
            self.filters[key].configure(text=f"{title}  {count}",
                                        style="Active.TButton" if self.view == key else "Soft.TButton")
        for control in [*self.input_controls, *self.filters.values(), self.search_entry, self.clear]:
            control.configure(state="disabled" if self.busy else "normal")
        can_undo = self.view != "requests" and not self.busy and self.undo_state is not None
        self.undo_button.configure(state="normal" if can_undo else "disabled")
        if self.view == "requests":
            self.lbl_hint.config(text="Solo consulta   ·   Doble clic para ver la petición")
        self.btn_save.configure(state="normal" if rows else "disabled")
        for btn in (self.btn_sepa, self.btn_sepa_preview):
            btn.configure(state="normal" if paid and self.view != "requests" else "disabled")
        self.total_label.config(text=f"{format_euros(payment_total(paid))} €")
        self.count_label.config(text=f"Total SEPA  ·  {len(paid)} transferencia{'s' if len(paid) != 1 else ''}")
        visible = len(self._item_by_index)
        size = requests if self.view == "requests" else expenses
        status = f"{visible} de {size} registros"
        if self.view == "requests":
            status += "   ·   Fuera de la remesa SEPA"
        elif visible < size:
            status += "   ·   El filtro no limita la exportación"
        self.lbl_status.config(text="Analizando archivos…" if self.busy else status)
        if visible:
            self.empty.place_forget()
        else:
            title, detail = ("Sin coincidencias", "Pulsa Limpiar para volver a la lista de gastos.")
            if self.view == "requests" and not requests:
                title, detail = ("Sin peticiones de fondos", "Las solicitudes de anticipos se revisan aquí por separado.")
            if not rows:
                title, detail = ("Prepara tu remesa", "Elige la carpeta de gastos y la base de proveedores. Después, pulsa Analizar archivos.")
            if self.busy:
                title, detail = ("Analizando archivos…", "Estamos comprobando proveedores, cuentas e importes.")
            self.empty_title.config(text=title)
            self.empty_detail.config(text=detail)
            self.empty.place(relx=.5, rely=.59, anchor="center")
        if persist and not self.busy:
            self.save_config()
            self.save_session()

    # ── Utilidades de tabla ──────────────────────────────────────────────
    def _column_name(self, column_id):
        """'#3' → 'nombre_db'."""
        try:
            position = int(str(column_id).replace("#", "")) - 1
        except (TypeError, ValueError):
            return None
        columns = list(self.tree["columns"])
        return columns[position] if 0 <= position < len(columns) else None

    def _column_id(self, column_name):
        """'nombre_db' → '#3'."""
        columns = list(self.tree["columns"])
        return f"#{columns.index(column_name) + 1}"

    def _row_index(self, item_id):
        """Índice real en current_results de una fila de la tabla."""
        if not item_id:
            return None
        values = self.tree.item(item_id, 'values')
        if not values:
            return None
        try:
            return int(values[0])
        except (TypeError, ValueError):
            return None

    def _selected_items(self):
        items = list(self.tree.selection())
        if not items:
            focused = self.tree.focus()
            items = [focused] if focused else []
        return sorted(items, key=self.tree.index)

    def _selected_indices(self):
        return [i for i in (self._row_index(item) for item in self._selected_items()) if i is not None]

    def _select_indices(self, indices):
        items = [self._item_by_index[i] for i in indices if i in self._item_by_index]
        if not items:
            return
        self.tree.selection_set(items)
        self.tree.focus(items[0])
        self.tree.see(items[0])

    def _on_tree_select(self, event=None):
        """Explica junto a la búsqueda por qué la línea seleccionada no se puede pagar."""
        indices = self._selected_indices()
        if self.view == "requests":
            self.lbl_hint.config(text="Solo consulta   ·   Doble clic para ver la petición", foreground="#50677e")
            return
        if len(indices) == 1:
            _status, _tag, is_problem, reason = payment_issue(self.current_results[indices[0]])
            report = self.current_results[indices[0]].get("INFORME")
            if (report and not is_problem and report.get("reembolso") is not None
                    and id(self.current_results[indices[0]]) not in self.duplicate_ids):
                self.lbl_hint.config(text=f"Gastos {format_euros(report['gastos'])} €  ·  "
                                          f"Anticipo {format_euros(report['anticipo'])} €  ·  "
                                          f"Reembolso {format_euros(report['reembolso'])} €", foreground="#006c65")
                return
            if id(self.current_results[indices[0]]) in self.duplicate_ids:
                self.lbl_hint.config(text="Mismo IBAN e importe. Cada fila se pagará por separado.", foreground="#835008")
                return
            if is_problem and reason:
                self.lbl_hint.config(text=reason[0].upper() + reason[1:], foreground="#c0392b")
                return
        self.lbl_hint.config(text=self.HINT_TEXT, foreground="#50677e")

    def _on_tree_click(self, event):
        """Recuerda la columna pulsada para copiar/pegar y editar con F2."""
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        column_name = self._column_name(self.tree.identify_column(event.x))
        if column_name in self.EDITABLE_COLUMNS:
            self._focus_column = column_name

    # ── Datos de la base de datos ────────────────────────────────────────
    def _db_names(self):
        """Lista de proveedores de la BD para el autocompletado."""
        if self.loaded_db_df is None or 'NOMBRE' not in getattr(self.loaded_db_df, 'columns', []):
            return []
        return [str(n).strip() for n in self.loaded_db_df['NOMBRE'].dropna().tolist() if str(n).strip()]

    def _fill_from_db(self, record, name):
        """Rellena IBAN y concepto si el nombre existe tal cual en la BD."""
        row = self.directory.unique(name) if self.directory else None
        if row is None:
            if self.loaded_db_df is not None:
                choices = self.directory.choices([name])
                if choices:
                    record["AMBIGUOUS_CANDIDATES"] = list(dict.fromkeys((n, iban) for n, iban, _, _ in choices))
                    record["IBAN"] = "AMBIGUO"
            return False
        record["IBAN"] = clean_db_value(row.get("IBAN"))
        concepto = clean_db_value(row.get('CONCEPTO_NORMA'))
        if concepto:
            record['CONCEPTO_NORMA'] = concepto
            record['CONCEPTO_ORIGEN'] = CONCEPT_FROM_DB
        return True

    # ── Edición en línea ─────────────────────────────────────────────────
    def _cell_text(self, record, column_name):
        if column_name == "nombre_db":
            return record['NOMBRE']
        if column_name == "iban":
            return record['IBAN']
        if column_name == "importe":
            return f"{record['IMPORTE']:.2f}"
        if column_name == "concepto":
            return record.get('CONCEPTO_NORMA', '')
        return ""

    def _apply_cell_value(self, index, column_name, value):
        """Escribe el valor de una celda en current_results. Devuelve True si cambió."""
        if not (0 <= index < len(self.current_results)):
            return False
        record = self.current_results[index]
        if review_only(record.get("INFORME")):
            return False
        value = str(value).strip()

        if column_name == "nombre_db":
            if not value or value == record['NOMBRE']:
                return False
            if provider_key(value) != provider_key(record["NOMBRE"]):
                record["IBAN"] = ""
                if record.get("CONCEPTO_ORIGEN") == CONCEPT_FROM_DB:
                    record["CONCEPTO_NORMA"] = default_for_record(record, self.config)
                    record["CONCEPTO_ORIGEN"] = CONCEPT_AUTO
            record['NOMBRE'] = value
            record['AMBIGUOUS_CANDIDATES'] = None
            self._fill_from_db(record, value)
            return True

        if column_name == "iban":
            iban = value.upper().replace(" ", "")
            if iban == record['IBAN']:
                return False
            record['IBAN'] = iban
            if iban != "AMBIGUO":
                record["AMBIGUOUS_CANDIDATES"] = None
            return True

        if column_name == "importe":
            try:
                amount = manual_amount(value)
            except (ValueError, TypeError):
                self.lbl_status.config(text=f"Importe no válido: {value}")
                return False
            if record.get("INFORME") and amount != record["INFORME"].get("importe"):
                self.lbl_status.configure(text="El importe debe coincidir con el saldo del informe.")
                return False
            if amount == record['IMPORTE']:
                return False
            record['IMPORTE'] = amount
            return True

        if column_name == "concepto":
            if value == record.get('CONCEPTO_NORMA', ''):
                return False
            record['CONCEPTO_NORMA'] = value
            record['CONCEPTO_ORIGEN'] = CONCEPT_MANUAL
            return True

        return False

    def _begin_edit(self, item_id, column_name):
        """Abre un editor encima de la celda, sin ventanas emergentes."""
        if not item_id or column_name not in self.EDITABLE_COLUMNS:
            return
        index = self._row_index(item_id)
        if index is None:
            return
        self._close_editor()
        report = self.current_results[index].get("INFORME")
        if review_only(report) or (column_name == "importe" and report):
            self._open_row_dialog(index)
            return

        self.tree.see(item_id)
        self.tree.update_idletasks()
        bbox = self.tree.bbox(item_id, self._column_id(column_name))
        if not bbox:
            return
        x, y, width, height = bbox
        record = self.current_results[index]

        if column_name == "nombre_db":
            editor = AutocompleteEntry(self.tree, values=self._db_names(), bd=1, relief=tk.SOLID)
            # Los callbacks llevan el editor concreto: si entretanto se abrió otro,
            # una llamada retrasada (p. ej. el FocusOut) no debe afectarle.
            editor.on_select = lambda name: self.root.after(1, lambda: self._commit_edit(source=editor))
            editor.on_commit = lambda: self._commit_edit(source=editor)
            editor.on_cancel = lambda: self._close_editor(source=editor)
            editor.on_tab = lambda shift: self._commit_edit(move=-1 if shift else 1, source=editor)
            editor.on_focus_out = lambda: self._commit_edit(source=editor)
        else:
            editor = tk.Entry(self.tree, bd=1, relief=tk.SOLID)

            def commit(move=0):
                self._commit_edit(move=move, source=editor)
                return "break"

            editor.bind("<Return>", lambda e: commit())
            editor.bind("<KP_Enter>", lambda e: commit())
            editor.bind("<Tab>", lambda e: commit(1))
            editor.bind("<Shift-Tab>", lambda e: commit(-1))
            editor.bind("<ISO_Left_Tab>", lambda e: commit(-1))
            editor.bind("<Escape>", lambda e: (self._close_editor(source=editor), "break")[1])
            editor.bind("<FocusOut>", lambda e: self._commit_edit(source=editor))

        editor.insert(0, self._cell_text(record, column_name))
        editor.select_range(0, tk.END)
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        self._editor = editor
        self._editor_item = item_id
        self._editor_column = column_name
        self._editor_index = index

    def _close_editor(self, source=None):
        if source is not None and source is not self._editor:
            return
        if self._editor is not None:
            try:
                self._editor.destroy()
            except tk.TclError:
                pass
        self._editor = None
        self._editor_item = None
        self._editor_column = None
        self._editor_index = None

    def _commit_edit(self, move=0, source=None):
        """Guarda la celda en edición y, si procede, salta a la siguiente."""
        if self._editor is None or self._committing:
            return
        if source is not None and source is not self._editor:
            return  # el editor ya se cerró o fue reemplazado por otro
        self._committing = True
        try:
            value = self._editor.get()
            column_name = self._editor_column
            index = self._editor_index
            self._close_editor()
            if column_name == "importe":
                try:
                    manual_amount(value)
                except ValueError as exc:
                    messagebox.showerror("Importe no válido", f"{exc} Se mantiene el importe anterior.", parent=self.root)
                    return False
            before = self._snapshot()
            if self._apply_cell_value(index, column_name, value):
                self.undo_state = before
            self.refresh_table()
            self._select_indices([index])
            if move:
                self._edit_neighbour(index, column_name, move)
        finally:
            self._committing = False

    def _edit_neighbour(self, index, column_name, step):
        """Salta a la celda editable anterior/siguiente de la misma fila."""
        columns = list(self.EDITABLE_COLUMNS)
        if self.current_results[index].get("INFORME"):
            columns.remove("importe")
        position = columns.index(column_name) + step
        if not (0 <= position < len(columns)):
            return
        item_id = self._item_by_index.get(index)
        if item_id:
            self._focus_column = columns[position]
            self.root.after(1, lambda: self._begin_edit(item_id, columns[position]))

    def _edit_focused_cell(self):
        """F2 / Enter: edita la celda activa de la fila seleccionada."""
        item_id = self.tree.focus() or (self._selected_items() or [None])[0]
        if item_id:
            self._begin_edit(item_id, self._focus_column)

    # ── Portapapeles ─────────────────────────────────────────────────────
    def _clipboard_set(self, text):
        self.root.clipboard_clear()
        self.root.clipboard_append(text)

    def _clipboard_get(self):
        try:
            return self.root.clipboard_get()
        except tk.TclError:
            return ""

    def _copy_cells(self, event=None):
        """Ctrl+C: copia la columna activa de las filas seleccionadas (compatible con Excel)."""
        items = self._selected_items()
        if not items:
            return "break"
        column_name = self._focus_column if self._focus_column in self.EDITABLE_COLUMNS else "nombre_db"
        position = list(self.tree["columns"]).index(column_name)
        lines = []
        for item in items:
            values = self.tree.item(item, 'values')
            if values:
                lines.append(str(values[position]))
        if not lines:
            return "break"
        self._clipboard_set("\n".join(lines))
        self.lbl_status.config(text=f"Copiado ({column_name}): {len(lines)} celda(s)")
        return "break"

    def _paste_cells(self, event=None):
        """Ctrl+V: pega en la columna activa; admite varias filas/columnas desde Excel."""
        if self.view == "requests":
            return "break"
        text = self._clipboard_get()
        if not text:
            return "break"
        items = self._selected_items()
        if not items:
            return "break"

        lines = [l for l in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
        while lines and not lines[-1].strip():
            lines.pop()
        if not lines:
            return "break"

        # Un solo valor y varias filas seleccionadas → se replica en todas
        if len(lines) == 1 and "\t" not in lines[0] and len(items) > 1:
            lines = lines * len(items)

        targets = items[:len(lines)] if len(lines) <= len(items) else self._rows_from(items[0], len(lines))
        if (len(targets) < len(lines) or
                any(review_only(self.current_results[self._row_index(item)].get("INFORME")) for item in targets)):
            messagebox.showwarning("No se ha pegado ningún cambio",
                                   "Comprueba el número de filas y selecciona solo gastos editables.", parent=self.root)
            return "break"
        columns = list(self.tree["columns"])
        start = columns.index(self._focus_column if self._focus_column in self.EDITABLE_COLUMNS else "nombre_db")

        before = self._snapshot()
        changed = 0
        for line, item in zip(lines, targets):
            index = self._row_index(item)
            if index is None:
                continue
            for offset, cell in enumerate(line.split("\t")):
                position = start + offset
                if position >= len(columns):
                    break
                column_name = columns[position]
                if column_name == "importe":
                    try:
                        amount = manual_amount(cell)
                        report = self.current_results[index].get("INFORME")
                        if report and amount != report.get("importe"):
                            raise ValueError("El importe debe coincidir con el saldo del informe.")
                    except ValueError as exc:
                        self.current_results = before
                        self.refresh_table(persist=False)
                        messagebox.showerror("No se ha pegado ningún cambio", str(exc), parent=self.root)
                        return "break"
                if column_name in self.EDITABLE_COLUMNS and self._apply_cell_value(index, column_name, cell):
                    changed += 1
        if changed:
            self.undo_state = before
            indices = [self._row_index(i) for i in targets]
            self.refresh_table()
            self._select_indices([i for i in indices if i is not None])
        self.lbl_status.config(text=f"Pegado: {changed} celda(s) actualizada(s)")
        return "break"

    def _rows_from(self, item_id, count):
        """Devuelve 'count' filas visibles a partir de item_id (incluida)."""
        children = list(self.tree.get_children())
        try:
            start = children.index(item_id)
        except ValueError:
            start = 0
        return children[start:start + count]

    def _copy_provider(self, event=None):
        """Ctrl+Mayús+C: copia el proveedor completo (nombre + IBAN + concepto)."""
        if self.view == "requests":
            return "break"
        items = self._selected_items()
        index = self._row_index(items[0]) if items else None
        if index is None:
            return "break"
        record = self.current_results[index]
        self._provider_clipboard = {
            'NOMBRE': record['NOMBRE'],
            'IBAN': record['IBAN'],
            'CONCEPTO_NORMA': record.get('CONCEPTO_NORMA', ''),
            'CONCEPTO_ORIGEN': record.get('CONCEPTO_ORIGEN', CONCEPT_AUTO),
        }
        self._clipboard_set("\t".join([
            self._provider_clipboard['NOMBRE'],
            self._provider_clipboard['IBAN'],
            self._provider_clipboard['CONCEPTO_NORMA'],
        ]))
        self.lbl_status.config(text=f"Proveedor copiado: {record['NOMBRE']}")
        return "break"

    def _paste_provider(self, event=None):
        """Ctrl+Mayús+V: aplica el proveedor copiado a todas las filas seleccionadas."""
        if self.view == "requests":
            return "break"
        # No reutilizar un proveedor anterior si se ha copiado otro dato desde Excel.
        lines = self._clipboard_get().rstrip("\r\n").splitlines()
        parts = [part.strip() for part in lines[0].split("\t")] if len(lines) == 1 else []
        if len(parts) not in (2, 3) or not parts[0] or iban_error(parts[1]):
            self.lbl_status.config(text="Copia una sola fila con nombre, IBAN válido y concepto opcional.")
            return "break"
        provider = {"NOMBRE": parts[0], "IBAN": parts[1], "CONCEPTO_NORMA": parts[2] if len(parts) == 3 else ""}
        if self._provider_clipboard and all(self._provider_clipboard.get(k) == v for k, v in provider.items()):
            provider = self._provider_clipboard

        indices = self._selected_indices()
        if not indices:
            return "break"
        if any(review_only(self.current_results[i].get("INFORME")) for i in indices):
            messagebox.showwarning("Proveedor sin aplicar", "Selecciona solo gastos editables.", parent=self.root)
            return "break"
        self.undo_state = self._snapshot()
        for index in indices:
            record = self.current_results[index]
            record['NOMBRE'] = provider['NOMBRE']
            record['IBAN'] = provider['IBAN']
            if provider.get('CONCEPTO_NORMA'):
                record['CONCEPTO_NORMA'] = provider['CONCEPTO_NORMA']
                record['CONCEPTO_ORIGEN'] = provider.get('CONCEPTO_ORIGEN', CONCEPT_MANUAL)
            else:
                record["CONCEPTO_NORMA"] = default_for_record(record, self.config)
                record["CONCEPTO_ORIGEN"] = CONCEPT_AUTO
            record['AMBIGUOUS_CANDIDATES'] = None
        self.refresh_table()
        self._select_indices(indices)
        self.lbl_status.config(text=f"Proveedor '{provider['NOMBRE']}' aplicado a {len(indices)} fila(s).")
        return "break"

    def save_results(self):
        if self.busy or self._commit_edit() is False or not self.current_results:
            return
        try:
            if any(is_payable(r) for r in self.current_results) and not self._confirm_accounts():
                return
            output_file = save_to_excel(self.current_results, TEMPLATE_FILE, OUTPUT_PREFIX)
            if output_file:
                messagebox.showinfo("Excel guardado", f"Guardado:\n{os.path.abspath(output_file)}")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _check_sepa_config(self):
        """Bloquea la generación si los datos del ordenante no son correctos."""
        errors = sepa_config_errors(self.config)
        if not errors:
            return True
        messagebox.showerror(
            "Datos del ordenante incompletos",
            "No se puede generar el fichero SEPA porque los datos de la empresa "
            "no son correctos:\n\n• " + "\n• ".join(errors) +
            "\n\nRevísalos en «Configuración».",
            parent=self.root)
        self.open_sepa_config()
        return False

    def _confirm_excluded_rows(self):
        """Resume las líneas que se quedan fuera del fichero y pide confirmación."""
        problems = {}
        for r in self.current_results:
            if is_request(r):
                continue
            status_text, _tag, is_problem, _reason = payment_issue(r)
            if is_problem:
                problems.setdefault(status_text, []).append(r['FILENAME'])
        if not problems:
            return True

        detail = "\n".join(
            f"• {status}: {len(files)} → {', '.join(files[:3])}"
            + (f" y {len(files) - 3} más" if len(files) > 3 else "")
            for status, files in sorted(problems.items())
        )
        total = sum(len(files) for files in problems.values())
        return messagebox.askyesno(
            "Líneas que se van a omitir",
            f"{total} línea(s) no se pueden pagar y quedarán fuera del fichero:\n\n{detail}\n\n"
            "¿Generar el SEPA XML solo con el resto?",
            parent=self.root)

    def _confirm_duplicates(self):
        """Avisa de posibles pagos duplicados (mismo IBAN e importe)."""
        duplicates = find_duplicate_payments(self.current_results)
        if not duplicates:
            return True
        detail = "\n".join(
            f"• {rows[0]['NOMBRE']} — {format_euros(amount)} € × {len(rows)} ({', '.join(r['FILENAME'] for r in rows)})"
            for (_iban, amount), rows in duplicates[:8]
        )
        return messagebox.askyesno(
            "¿Pagos duplicados?",
            "Hay líneas con el mismo IBAN y el mismo importe, y se pagarían por separado:\n\n"
            f"{detail}\n\n¿Continuar de todas formas?",
            default="no", parent=self.root)

    def _confirm_accounts(self):
        """Contrasta las órdenes con el directorio actual, sin reescribir ningún IBAN."""
        if not self.source or not self.source[1]:
            return True
        try:
            db = read_database(self.source[1])
        except Exception as exc:
            messagebox.showerror("Falta comprobar las cuentas",
                                 f"No se ha podido abrir la base de este análisis.\n{exc}\n\n"
                                 "Comprueba la ruta original o vuelve a analizar con el Excel correcto.", parent=self.root)
            return False
        self.loaded_db_df = db
        alerts = account_differences(self.current_results, db, index=self.directory)
        if not alerts:
            for row in self.current_results:
                if is_payable(row):
                    review_account(row, self.directory)
            return True
        self.refresh_table()
        self.search_var.set("")
        self._filter("issues")
        detail = "\n".join(alerts[:8])
        if len(alerts) > 8:
            detail += f"\n… y {len(alerts)-8} más"
        messagebox.showwarning(
            "Han cambiado las cuentas",
            f"Hay {len(alerts)} pago(s) que debes volver a verificar.\n\n{detail}\n\n"
            "No se ha generado el XML ni se ha sustituido ningún IBAN. Revisa las incidencias.",
            parent=self.root)
        return False

    def _sepa_checks_ok(self):
        return (self._check_sepa_config() and self._confirm_excluded_rows()
                and self._confirm_duplicates() and self._confirm_accounts())

    def _execution_date(self):
        try:
            return datetime.strptime(self.sepa_date_var.get().strip(), "%d/%m/%Y").date().isoformat()
        except ValueError:
            messagebox.showerror("Fecha SEPA no válida", "Introduce una fecha válida en formato dd/mm/aaaa.",
                                 parent=self.root)
            self.date_entry.focus_set()
            self.date_entry.selection_range(0, "end")
            return None

    def generate_sepa(self):
        if self.busy or self.view == "requests" or self._commit_edit() is False or not self.current_results:
            return

        exec_date = self._execution_date()
        if not exec_date or not self._sepa_checks_ok():
            return

        try:
            output_file = generate_sepa_xml(self.current_results, self.config, exec_date=exec_date)
            if output_file:
                paid = [r for r in self.current_results if is_payable(r)]
                total = format_euros(payment_total(paid))
                messagebox.showinfo("SEPA XML Generado",
                    f"Archivo SEPA generado correctamente:\n{os.path.abspath(output_file)}\n\n"
                    f"Transferencias: {len(paid)}\n"
                    f"Importe total: {total} €\n\n"
                    "Comprueba que estas dos cifras cuadran al subir el fichero al banco.")
                self.store_manual_concepts()
            else:
                messagebox.showwarning("Aviso", "No hay transacciones válidas para generar el XML.")
        except SepaConfigError as e:
            messagebox.showerror("Datos del ordenante incompletos", str(e))
        except Exception as e:
            messagebox.showerror("Error SEPA", f"Error generando XML: {e}")

    def preview_sepa(self):
        if self.busy or self.view == "requests" or self._commit_edit() is False or not self.current_results:
            return
        exec_date = self._execution_date()
        if not exec_date or not self._check_sepa_config() or not self._confirm_accounts():
            return
        try:
            xml_content = build_sepa_xml(self.current_results, self.config, exec_date)
            if not xml_content:
                messagebox.showwarning("Aviso", "No hay transacciones válidas para previsualizar.")
                return
            SepaPreviewDialog(self.root, xml_content)

        except SepaConfigError as e:
            messagebox.showerror("Datos del ordenante incompletos", str(e))
        except Exception as e:
            messagebox.showerror("Error", f"Error generando vista previa: {e}")

    def open_sepa_config(self):
        def on_save(sepa_data):
            self.config.update(sepa_data)
            self.save_config()
            messagebox.showinfo("Configuración", "Configuración guardada.")

        SepaConfigDialog(self.root, self.config, on_save)

# --- Logic ---

def load_database(db_path):
    try:
        return read_database(db_path)
    except Exception as exc:
        messagebox.showerror("Error en la base de proveedores", str(exc))
        return None


def extract_info_from_excel(xlsx_path, db_df, *, metadata=None, directory=None):
    """Extract provider name and total amount from Excel expense report template.
    Template structure: Name in C2, Grand Total in J56 ('Cantidad total' label in H56).
    """
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        ws = wb.active
        # También puede haber copias de la base o de una remesa anterior en la carpeta.
        header = {str(c.value).strip().upper() for c in wb.worksheets[0][1]}
        if ({"NOMBRE", "IBAN"}.issubset(header) or
                (wb.worksheets[0].title == "Peticiones" and "SOLICITADO" in header) or
                (wb.worksheets[0].title == REVIEW_SHEET and "FINAL DEL IBAN" in header)):
            return None, 0.0, "DIRECTORIO", None

        # 1. Amount: Fixed cell J56 (standard template)
        amount = 0.0
        amount_cell = ws["J56"]
        try:
            amount = parse_amount(amount_cell.value)
        except (ValueError, TypeError):
            pass

        # Fallback: search for "Cantidad total" label and read adjacent cell to the right
        if amount == 0.0:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and 'cantidad total' in str(cell.value).lower():
                        for offset in range(1, 5):
                            adj = ws.cell(row=cell.row, column=cell.column + offset)
                            if adj.value is not None:
                                try:
                                    amount = parse_amount(adj.value)
                                    if amount != 0.0:
                                        amount_cell = adj
                                        break
                                except (ValueError, TypeError):
                                    pass
                        break

        # 2. Name: Cell C2 (standard template), fallback to filename
        name_from_cell = ws['C2'].value
        name_from_cell = str(name_from_cell).strip().upper() if name_from_cell else None

        filename = os.path.basename(xlsx_path)
        name_from_file = None
        parts = filename.split('_')
        if len(parts) >= 2:
            candidate = parts[1]
            if len(candidate) > 2 and not candidate.isdigit():
                name_from_file = candidate.replace('.', ' ').strip().upper()

        # Cell value takes priority over filename hint
        name_hint = name_from_cell or name_from_file

        if not math.isfinite(amount):
            amount = 0.0
        amount = round(amount, 2)
        if metadata is not None:
            metadata.update(nombre=name_from_cell or "", importe=amount, confirmable=amount > 0)
            # En un formato de Excel «[$€-... ]» el primer dólar solo introduce la moneda.
            number_format = re.sub(r"\[\$([^-]*)(?:-[^\]]*)?\]", r"\1", amount_cell.number_format)
            restrict_legacy(metadata, filename, f"{amount_cell.value} {number_format}")
            if amount <= 0:
                metadata.update(estado="SIN IMPORTE", motivo="No se ha encontrado un saldo positivo en el Excel")
        final_name, status, ambiguous_candidates = find_best_match(name_hint, db_df["NOMBRE"], db_df,
                                                                  directory=directory)
        return final_name, amount, status, ambiguous_candidates

    except Exception as e:
        if metadata is not None:
            metadata.update(estado="NO LEGIBLE", motivo="No se pudo leer el Excel", importe=0.0, confirmable=False)
        print(f"Error al leer el Excel ({os.path.basename(xlsx_path)}): {e}")
        return None, 0.0, "ERROR", None


def extract_pdf_amount(pages):
    """Read the amount only from the report on the first page.

    Bare numbers away from a total can be IDs, account numbers or timestamps.
    A total must be adjacent to its value on the same page, not merely within
    a character-distance window that can reach unrelated attachment text.
    """
    pages = pages[:1]
    for label in (r"total\s+gastos", r"cantidad\s+total", r"total"):
        for text in pages:
            for match in _RE_TOTAL_AMOUNT.finditer(text):
                if re.match(rf"{label}\b", match.group(), re.IGNORECASE):
                    return parse_amount(match.group(1))
    amounts = [parse_amount(match.group(1))
               for text in pages for match in _RE_CURRENCY_AMOUNT.finditer(text)]
    return max(amounts, default=0.0)


def extract_info_from_pdf(pdf_path, db_df, *, metadata=None, directory=None):
    """Reconoce la cabecera de Informe de Gastos antes de probar el formato antiguo."""
    try:
        reader = pypdf.PdfReader(pdf_path)
        filename = os.path.basename(pdf_path)
        report, text = read_report(reader.pages, filename)
        if report is not None:
            hint, amount = report.get("nombre"), report["importe"]
            if metadata is not None:
                metadata.update(report)
            if review_only(report):
                return hint, amount, report["estado"], None
        else:
            # En documentos antiguos solo se admite la primera página, nunca los adjuntos.
            amount = extract_pdf_amount([text])
            match = re.search(r"(?im)^(?:nombre|name):\s*([^\n]+)", text)
            parts = os.path.splitext(filename)[0].split("_")
            hint = match[1].strip() if match else (parts[1].strip() if len(parts) >= 2 else "")
            if metadata is not None:
                metadata.update(tipo="PDF anterior", nombre=match[1].strip() if match else "",
                                importe=amount, estado="REVISAR PDF",
                                motivo="Formato no reconocido. Verifica el importe y el proveedor",
                                confirmable=amount > 0)
                restrict_legacy(metadata, filename, text)
        name, status, candidates = find_best_match(hint, db_df["NOMBRE"], db_df, directory=directory)
        return name, amount, status, candidates
    except Exception as exc:
        print(f"Error al leer el PDF ({os.path.basename(pdf_path)}): {exc}")
        if metadata is not None:
            metadata.update(tipo="PDF", estado="NO LEGIBLE", motivo="No se pudo leer el PDF", importe=0.0)
        return None, 0.0, "ERROR", None


def find_best_match(name_from_file, db_names, db_df=None, pdf_text="", *, directory=None):
    """Solo una coincidencia exacta con una cuenta única puede rellenar el IBAN."""
    target = provider_key(name_from_file)
    if not target:
        return None, "NO_ENCONTRADO", None
    if db_df is not None:
        directory = directory or AccountIndex(db_df)
        if target in directory.by_name:
            row = directory.unique(name_from_file)
            if row is not None:
                return row["NOMBRE"], "OK", None
            return name_from_file, "AMBIGUO", [name_from_file]
    names = list(dict.fromkeys(name for name in db_names if provider_key(name)))
    if directory is None:
        exact = [name for name in names if provider_key(name) == target]
        if len(exact) == 1:
            return exact[0], "OK", None
        if exact:
            return name_from_file, "AMBIGUO", exact

    # Una similitud alta sugiere un candidato, nunca autoriza elegir una cuenta.
    scores = []
    target = normalize_text(name_from_file)
    for name in names:
        key = normalize_text(name)
        score = 0.95 if target in key else difflib.SequenceMatcher(None, target, key).ratio()
        if score > 0.6:
            scores.append((score, name))
    if scores:
        scores.sort(key=lambda pair: pair[0], reverse=True)
        return name_from_file, "AMBIGUO", [name for score, name in scores if score >= scores[0][0] - 0.15][:12]
    return name_from_file, "NO_ENCONTRADO", None


def default_for_record(record, config):
    report = record.get("INFORME") or {}
    if report.get("tipo") == "Gastos":
        base, include = concept_settings(config)
        description = report.get("descripcion", "") if include else ""
        return f"{base} {description}".strip()
    return build_default_concept(record["FILENAME"], config)


def generate_remesa_data(folder_path, db_df, progress_callback=None, config=None, db_path=None):
    results = []
    excluded = {TEMPLATE_FILE.casefold(), DEFAULT_DB_FILE.casefold()}
    files = sorted(
        entry.name for entry in os.scandir(folder_path)
        if entry.is_file() and entry.name.lower().endswith((".pdf", ".xlsx"))
        and entry.name.casefold() not in excluded
        and not entry.name.casefold().startswith(("~$", OUTPUT_PREFIX.casefold()))
        and not (db_path and os.path.samefile(entry.path, db_path))
    )
    if 'NOMBRE' not in db_df.columns: return []

    directory = AccountIndex(db_df)
    total = len(files)
    for i, filename in enumerate(files, 1):
        if progress_callback:
            progress_callback(i, total)
        filepath = os.path.join(folder_path, filename)
        report = {}
        if filename.lower().endswith('.xlsx'):
            report = {"tipo": "Excel anterior", "estado": "REVISAR PAGO",
                      "motivo": "Verifica el reembolso, la divisa y la forma de pago"}
            extracted_name, amount, status, ambiguous_candidates = extract_info_from_excel(
                filepath, db_df, metadata=report, directory=directory)
            if status == "DIRECTORIO":
                continue
        else:
            extracted_name, amount, status, ambiguous_candidates = extract_info_from_pdf(
                filepath, db_df, metadata=report, directory=directory)
        
        iban = ""
        if review_only(report):
            results.append({"FILENAME": filename, "FULLPATH": filepath, "NOMBRE": report.get("nombre", ""),
                            "IMPORTE": report.get("peticion", amount), "IBAN": "", "INFORME": report,
                            "CONCEPTO_NORMA": report.get("descripcion", ""), "CONCEPTO_ORIGEN": CONCEPT_AUTO})
            continue
        concept = default_for_record({"INFORME": report, "FILENAME": filename}, config)
        concept_origin = CONCEPT_AUTO
        candidates_list = None
        
        if status.startswith("OK"):
            row = directory.unique(extracted_name)
            # clean_db_value evita que un NaN de pandas acabe como "nan" en el banco
            iban = clean_db_value(row.get('IBAN'))
            db_concept = clean_db_value(row.get('CONCEPTO_NORMA'))
            if db_concept:
                concept = db_concept
                concept_origin = CONCEPT_FROM_DB
        elif status == "AMBIGUO":
            extracted_name = "REVISAR: " + extracted_name
            iban = "AMBIGUO"
            if ambiguous_candidates:
                candidates_list = list(dict.fromkeys((name, iban) for name, iban, _, _
                                                     in directory.choices(ambiguous_candidates)))
        else:
            extracted_name = extracted_name or f"NO NAME ({filename})"
            iban = "NO ENCONTRADO"

        results.append({
            'FILENAME': filename,
            'INFORME': report,
            'FULLPATH': filepath,
            'NOMBRE': extracted_name,
            'IBAN': iban,
            'IMPORTE': amount,
            'CONCEPTO_NORMA': concept,
            'CONCEPTO_ORIGEN': concept_origin,
            'AMBIGUOUS_CANDIDATES': candidates_list
        })
        review_account(results[-1], directory)
    return results

def save_to_excel(results, template_path, output_prefix):
    if not results:
        return None
    requests = [r for r in results if is_request(r)]
    results = [r for r in results if not is_request(r)]
    columns = ["NOMBRE", "IBAN", "IMPORTE", "CONCEPTO_NORMA"]
    if results and os.path.exists(template_path):
        columns = pd.read_excel(template_path, engine="openpyxl", nrows=0).columns.tolist()
        missing = {"NOMBRE", "IBAN", "IMPORTE"} - set(columns)
        if missing:
            raise ValueError("Faltan columnas en la plantilla: " + ", ".join(sorted(missing)))
    output_file = f"{output_prefix}{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Remesa"
    sheet.freeze_panes = "A2"
    sheet.append(columns)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="112940")
    fills = {tag: PatternFill("solid", fgColor=color)
             for tag, color in [("ok", "E4F6F1"), ("warn", "FFF1C7"), ("error", "FFE2DE")]}
    duplicates = {id(r) for _, group in find_duplicate_payments(results) for r in group}
    for i, record in enumerate(results, 2):
        _, tag, problem, _ = payment_issue(record)
        if id(record) in duplicates:
            tag = "warn"
        for j, key in enumerate(columns, 1):
            value = record.get(key) if key in ("NOMBRE", "IBAN", "IMPORTE", "CONCEPTO_NORMA") else None
            if problem and key in ("IBAN", "IMPORTE"):
                value = None
            cell = sheet.cell(i, j, value)
            if isinstance(value, str):
                cell.data_type = "s"
            if key == "IMPORTE":
                cell.number_format = "#,##0.00"
            cell.fill = fills[tag]
    for col in sheet.columns:
        width = max(len(str(cell.value or "")) for cell in col)
        sheet.column_dimensions[col[0].column_letter].width = min(90, width + 4)
    if any(row.get("INFORME") for row in results):
        review = workbook.create_sheet("Revisión")
        review.freeze_panes = "B2"
        review.append(["Archivo", "Tipo", "Forma de pago", "Divisa", "Gastos", "Provisión", "Devolución",
                       "Saldo", "En SEPA (€)", "Estado", "Motivo", "Nombre del informe", "Beneficiario",
                       "Fila de la base", "Últimos 4 del IBAN", "Revisión manual"])
        for cell in review[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="112940")
        for i, record in enumerate(results, 2):
            report = record.get("INFORME") or {}
            status, tag, problem, reason = payment_issue(record)
            checks = []
            if record.get("CUENTA_VERIFICADA") and record.get("CUENTA_VERIFICADA") == record.get("REFERENCIA_CUENTA"):
                checks.append("Cuenta")
            if record.get("PAGO_CONFIRMADO") == confirmed_payment(record):
                checks.append("Forma de pago")
            if id(record) in duplicates:
                status, tag, reason = "POSIBLE DUPLICADO", "warn", "Mismo IBAN e importe en varios pagos"
            iban = normalize_iban(record["IBAN"])
            values = [record["FILENAME"], report.get("tipo", "Excel"), report.get("metodo"),
                      report.get("moneda"), report.get("gastos"), report.get("anticipo"),
                      report.get("devolucion"), report.get("reembolso", report.get("importe") or None),
                      None if problem else float(f"{record['IMPORTE']:.2f}"), status, reason,
                      report.get("nombre"), record["NOMBRE"], record.get("FILA_CUENTA"),
                      iban[-4:] if iban_is_valid(iban) else None, " y ".join(checks)]
            for j, value in enumerate(values, 1):
                cell = review.cell(i, j, value)
                if isinstance(value, str):
                    cell.data_type = "s"
                if 5 <= j <= 9:
                    cell.number_format = "#,##0.00"
                cell.fill = fills[tag]
        review.auto_filter.ref = review.dimensions
        for column, width in zip("ABCDEFGHIJKLMNOP", (42, 18, 24, 11, 15, 15, 15, 15, 17, 24, 65, 36, 36, 19, 23, 32)):
            review.column_dimensions[column].width = width
    if requests:
        request_sheet = workbook.create_sheet("Peticiones")
        request_sheet.freeze_panes = "B2"
        request_sheet.append(["Archivo", "Solicitante", "Fecha", "Descripción", "Solicitado", "Divisa", "Fuera de SEPA"])
        for cell, width in zip(request_sheet[1], (38, 34, 16, 48, 18, 12, 72)):
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="006C65")
            request_sheet.column_dimensions[cell.column_letter].width = width
        for row in requests:
            report = row["INFORME"]
            request_sheet.append([row["FILENAME"], report.get("nombre"), report.get("fecha"), report.get("descripcion"),
                                  report.get("peticion"), report.get("moneda"), report.get("motivo")])
            for cell in request_sheet[request_sheet.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        request_sheet.auto_filter.ref = request_sheet.dimensions
        if not results:
            workbook.remove(sheet)
    workbook.save(output_file)
    return output_file


if __name__ == "__main__":
    root = tk.Tk()
    app = RemesaApp(root)
    root.mainloop()
