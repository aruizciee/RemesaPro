"""Pruebas reproducibles sin datos reales, conexión ni PDF de terceros."""

from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from xml.etree import ElementTree

import openpyxl
import pandas as pd
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

import cuentas
import process_remesa as app
from informes_gastos import read_report
from test_remesa import CONFIG, DE, ES, expense, payment


FR = "FR1420041010050500013M02606"
ES_SPACED = "es91 2100 0418-4502 0005 1332"


def db(*rows):
    return pd.DataFrame(rows, columns=cuentas.DB_COLUMNS)


def document(path, *pages):
    """Genera un PDF sintético con las celdas que se van a probar, incluidas las coordenadas."""
    pdf = PdfWriter()
    font = DictionaryObject({NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/Type1"),
                             NameObject("/BaseFont"): NameObject("/Helvetica"),
                             NameObject("/Encoding"): NameObject("/WinAnsiEncoding")})
    fonts = DictionaryObject({NameObject("/F1"): font})
    for cells in pages:
        page = pdf.add_blank_page(595, 842)
        page[NameObject("/Resources")] = DictionaryObject({NameObject("/Font"): fonts})
        stream = DecodedStreamObject()
        content = [f"BT /F1 {size} Tf 1 0 0 1 {x} {y} Tm <{value.encode('cp1252').hex()}> Tj ET"
                   for x, y, size, value in cells]
        stream.set_data("\n".join(content).encode("ascii"))
        page[NameObject("/Contents")] = stream
    pdf.write(path)


def header(name="Inés", method="Transferencia", title="INFORME DE GASTOS"):
    return [(345, 782, 20, title),
            (30, 717, 12, "Nombre:"), (130, 717, 12, name),
            (30, 699, 12, "Fecha:"), (130, 699, 12, "2026-03-04"),
            (30, 645, 12, "Descripción:"), (130, 645, 12, "Transporte"),
            (30, 627, 12, "Forma de pago:"), (130, 627, 12, method)]


def summary(*amounts):
    return [cell for i, (label, amount) in enumerate(amounts)
            for cell in ((315, 324 - 15*i, 11, label + ":"), (495, 324 - 15*i, 11, amount))]


def text_report(text, filename="Informe.pdf"):
    return read_report([SimpleNamespace(extract_text=lambda: text)], filename)[0]


class WithFiles(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.path = self.folder / "Proveedores.xlsx"

    def analyze(self, database=None):
        return app.generate_remesa_data(self.folder, database if database is not None else db(("Inés", ES, "")))


class Reports(WithFiles):
    def test_explicit_foreign_currency_or_card_also_blocks_legacy_documents(self):
        for file, fmt in (("euros.xlsx", '#,##0.00 [$€-c0a]'), ("dólares.xlsx", '"$"#,##0.00'),
                          ("CARD_Inés.xlsx", "General")):
            path = self.folder / file
            expense(path)
            book = openpyxl.load_workbook(path)
            book.active["J56"].number_format = fmt
            book.save(path)
        document(self.folder / "usd.pdf", [(30, 600, 12, "Nombre: Inés"), (30, 550, 12, "Total: 100 USD")])
        document(self.folder / "VISA_Inés.pdf", [(30, 600, 12, "Nombre: Inés"), (30, 550, 12, "Total: 100 EUR")])
        rows = {r["FILENAME"]: r for r in self.analyze()}
        self.assertEqual(len(rows), 5)
        self.assertTrue(rows["euros.xlsx"]["INFORME"]["confirmable"])
        for file, status in (("dólares.xlsx", "OTRA DIVISA"), ("usd.pdf", "OTRA DIVISA"),
                             ("CARD_Inés.xlsx", "TARJETA"), ("VISA_Inés.pdf", "TARJETA")):
            row = rows[file]
            row["PAGO_CONFIRMADO"] = app.confirmed_payment(row)
            self.assertEqual(app.payment_issue(row)[0], status)
            self.assertFalse(app.is_payable(row))

    def test_use_header_and_net_balance_instead_of_filename_notes_or_receipts(self):
        first = header() + [(30, 350, 9, "TOTAL GASTOS: 8000 EUR")] + summary(
            ("TOTAL GASTOS", "1.200,50 EUR"), ("Provisión de Fondos", "1.100 EUR"),
            ("Cantidad a Reembolsar", "100,50 EUR"))
        document(self.folder / "FA26_Ana_Factura.pdf", first, header("Ana") + summary(("TOTAL GASTOS", "9999 EUR")))
        row, = self.analyze(db(("Ana", DE, ""), ("Inés", ES, "")))
        self.assertEqual((row["NOMBRE"], row["IBAN"], row["IMPORTE"]), ("Inés", ES, 100.50))
        self.assertEqual(row["CONCEPTO_NORMA"], "NOTA DE GASTOS Transporte")
        self.assertTrue(app.is_payable(row))
        row["IMPORTE"] = 1200.50
        self.assertEqual(app.payment_issue(row)[0], "REVISAR TOTAL")

    def test_continuation_can_span_several_pages(self):
        start = [(535, 800, 9, "1,23 EUR")]
        totals = summary(("TOTAL GASTOS", "100,00 EUR"), ("Provisión de Fondos", "90,00 EUR"),
                         ("Cantidad a Reembolsar", "10,00 EUR"))
        document(self.folder / "Largo.pdf", header(), start, start + totals, summary(("TOTAL GASTOS", "900 EUR")))
        row, = self.analyze()
        self.assertTrue(app.is_payable(row))
        self.assertEqual(row["IMPORTE"], 10)

    def test_receipt_without_continuation_is_not_a_summary(self):
        document(self.folder / "Incompleto.pdf", header(), summary(("TOTAL GASTOS", "900 EUR")))
        row, = self.analyze()
        self.assertEqual(app.payment_issue(row)[0], "SIN RESUMEN")
        self.assertFalse(app.is_payable(row))

    def test_english_report_and_decimal_separators(self):
        report = text_report("EXPENSE REPORT\nName: Inés\nPayment method: Bank transfer\n"
                             "TOTAL EXPENSES: 1,345.12 EUR\nFund Provision: 1.300,01 EUR\nAmount to Reimburse: 45,11 €")
        self.assertEqual((report["nombre"], report["importe"]), ("Inés", 45.11))
        self.assertNotIn("estado", report)

    def test_wrong_or_inconsistent_summary_is_never_confirmable(self):
        for text, expected in [
            ("TOTAL GASTOS: 300 EUR\nProvisión de Fondos: 200 EUR", "REVISAR TOTAL"),
            ("TOTAL GASTOS: 300 EUR\nProvisión de Fondos: 200 EUR\nCantidad a Reembolsar: 100,01 EUR", "REVISAR TOTAL"),
            ("TOTAL GASTOS: 200 EUR\nProvisión de Fondos: 300 EUR\nCantidad a Reembolsar: 100 EUR", "REVISAR TOTAL"),
            ("TOTAL GASTOS: 200 EUR\nProvisión de Fondos: 300 EUR\nCantidad a Devolver: 100 EUR", "A DEVOLVER"),
            ("TOTAL GASTOS: 20 EUR\nProvisión de Fondos: 20 EUR\nCantidad a Reembolsar: 0 EUR", "SALDADO"),
            ("TOTAL GASTOS: -2 EUR", "A DEVOLVER"),
            ("TOTAL GASTOS: 0 EUR", "SALDADO"),
            ("TOTAL GASTOS: 20 EUR\nTOTAL GASTOS: 20 EUR", "REVISAR TOTAL"),
            ("TOTAL GASTOS: 10 EUR\nTOTAL PETICIÓN: 10 EUR", "REVISAR TOTAL"),
            ("TOTAL GASTOS: 200 EUR\nProvisión de Fondos: 100 USD", "DIVISAS"),
            ("TOTAL GASTOS: 200 GBP", "OTRA DIVISA"),
            ("TOTAL GASTOS: 200", "REVISAR TOTAL"),
            ("TOTAL GASTOS: 1,23,4 EUR", "REVISAR TOTAL"),
            ("Justifica la petición de fondos (2026-03-01): curso\nTOTAL GASTOS: 150 EUR", "REVISAR TOTAL"),
            ("Factura: Pendiente\nTOTAL GASTOS: 100 EUR", "SIN FACTURA"),
        ]:
            with self.subTest(text=text):
                report = text_report("Informe de gastos\nNombre: Inés\nForma de pago: Transferencia\n" + text)
                self.assertEqual(report["estado"], expected)
                self.assertFalse(report["confirmable"])
                row = dict(payment(amount=report["importe"]), INFORME=report)
                row["PAGO_CONFIRMADO"] = app.confirmed_payment(row)
                self.assertFalse(app.is_payable(row))

    def test_payment_methods(self):
        for method, file, state in [
            ("Transferencia bancaria", "gastos.pdf", None), ("SEPA", "gastos.pdf", None),
            ("Transferencia", "VISA_Nombre.pdf", "TARJETA"), ("", "CARD_FA26.pdf", "TARJETA"),
            ("Credit card", "gastos.pdf", "TARJETA"), ("Efectivo", "gastos.pdf", "OTRO MEDIO"),
            ("Bizum", "gastos.pdf", "OTRO MEDIO"), ("Transferencia pendiente", "gastos.pdf", "REVISAR PAGO"),
            ("", "Transferencia_FA26.pdf", "REVISAR PAGO")
        ]:
            with self.subTest(method=method, filename=file):
                line = f"Forma de pago: {method}\n" if method else ""
                report = text_report(f"Informe de gastos\nNombre: Inés\n{line}TOTAL GASTOS: 10 EUR", file)
                self.assertEqual(report.get("estado"), state)
                self.assertEqual(bool(report.get("confirmable")), state == "REVISAR PAGO")

    def test_manual_confirmation_is_tied_to_amount_account_and_provider(self):
        report = text_report("INFORME DE GASTOS\nNombre: Inés\nTOTAL GASTOS: 10 EUR")
        row = dict(payment(), INFORME=report)
        self.assertFalse(app.is_payable(row))
        row["PAGO_CONFIRMADO"] = app.confirmed_payment(row)
        self.assertTrue(app.is_payable(row))
        for change in ({"NOMBRE": "Ana"}, {"IBAN": DE}, {"IMPORTE": 20}):
            self.assertFalse(app.is_payable({**row, **change}))

    def test_missing_title_and_repeated_fields(self):
        record = text_report("Nombre: Inés\nForma de pago: Transferencia\nTOTAL GASTOS: 10 EUR")
        self.assertEqual(record["estado"], "REVISAR PDF")
        record = text_report("Name: Inés\nTOTAL REQUEST: 55 EUR")
        self.assertEqual((record["tipo"], record["peticion"]), ("Petición", 55))
        record = text_report("Total: 60 EUR", "PF_FA26_Inés.pdf")
        self.assertEqual((record["tipo"], record["estado"]), ("Petición", "REVISAR PDF"))
        self.assertFalse(record["confirmable"])
        record = text_report("INFORME DE GASTOS\nNombre: Inés\nNombre: Ana\nTOTAL GASTOS: 10 EUR")
        self.assertFalse(record["confirmable"])
        self.assertEqual(record["estado"], "REVISAR PDF")

    def test_requests_are_separate_from_sepa_and_excel_remittance(self):
        document(self.folder / "petición.pdf", header(title="PETICIÓN DE FONDOS") + summary(("TOTAL PETICIÓN", "40 EUR")))
        document(self.folder / "request.pdf", header(title="FUND REQUEST") + summary(("TOTAL REQUEST", "85 USD")))
        requests = self.analyze()
        self.assertEqual(len(requests), 2)
        for row in requests:
            self.assertTrue(app.is_request(row))
            self.assertFalse(row["IBAN"])
            row["IBAN"] = DE
            row["PAGO_CONFIRMADO"] = app.confirmed_payment(row)
            self.assertFalse(app.is_payable(row))
        self.assertFalse(app.build_sepa_xml(requests, CONFIG))
        path = app.save_to_excel(requests, self.path, str(self.folder / "salida"))
        book = openpyxl.load_workbook(path)
        self.assertEqual(book.sheetnames, ["Peticiones"])
        self.assertEqual(book.active["F3"].value, "USD")
        document(self.folder / "gasto.pdf", header() + summary(("TOTAL GASTOS", "12,34 EUR")))
        document(self.folder / "tarjeta.pdf", header(method="Tarjeta") + summary(("TOTAL GASTOS", "300 EUR")))
        rows = self.analyze()
        self.assertEqual(len(rows), 4)
        self.assertEqual([r["IBAN"] for r in rows if not app.is_payable(r)], ["", "", ""])
        xml = ElementTree.fromstring(app.build_sepa_xml(rows, CONFIG))
        self.assertEqual(xml.findtext(".//{*}NbOfTxs"), "1")
        self.assertEqual(xml.findtext(".//{*}CtrlSum"), "12.34")
        self.assertEqual(xml.findtext(".//{*}CdtrAcct/{*}Id/{*}IBAN"), ES)
        path = app.save_to_excel(rows, self.path, str(self.folder / "salida"))
        book = openpyxl.load_workbook(path)
        self.assertEqual(book.sheetnames, ["Remesa", "Revisión", "Peticiones"])
        self.assertEqual([ws.max_row for ws in book], [3, 3, 3])
        self.assertEqual([c.value for c in book.active["C"][1:]], [12.34, None])
        self.assertEqual([c.value for c in book["Revisión"]["I"][1:]], [12.34, None])
        self.assertEqual([book["Revisión"][f"{col}2"].value for col in "LMNO"], ["Inés", "Inés", 2, ES[-4:]])


class Accounts(WithFiles):
    def test_issue_list_is_masked_cannot_overwrite_and_is_not_an_expense(self):
        source = db(("=Nombre", ES, "Privado"), ("Ana", ES_SPACED, ""), ("Otra", DE, ""))
        review = cuentas.account_review(source)
        path = self.folder / "Incidencias de cuentas.xlsx"
        self.assertEqual(cuentas.export_account_issues(review, path), 2)
        book = openpyxl.load_workbook(path)
        ws = book.active
        self.assertEqual(ws.max_row, 3)
        self.assertEqual(ws["A2"].value, 2)
        self.assertEqual(ws["B2"].data_type, "s")
        self.assertEqual(ws["C3"].value, "•••• 1332")
        for value in (ES, ES_SPACED, "Privado", DE, "Otra"):
            self.assertNotIn(value, str(list(ws.values)))
        with self.assertRaises(FileExistsError):
            cuentas.export_account_issues(review, path)
        with self.assertRaises(ValueError):
            cuentas.export_account_issues(review[2:], self.folder / "nada.xlsx")
        self.assertEqual(self.analyze(), [])

    def test_spanish_domestic_checks_are_independent_of_iban_checksum(self):
        wrong_ccc = ES[4:12] + "00" + ES[14:]
        check = 98 - int(wrong_ccc + "142800") % 97
        account = f"ES{check:02d}{wrong_ccc}"
        self.assertEqual(int(wrong_ccc + f"1428{check:02d}") % 97, 1)
        self.assertIn("CCC", cuentas.iban_error(account))
        self.assertFalse(app.is_payable(payment(iban=account)))
        for iban in (ES_SPACED, "ES7620770024003102575766", DE, FR):
            self.assertTrue(cuentas.iban_is_valid(iban), iban)

    def test_header_order_case_spacing_and_blank_rows(self):
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.title = "Proveedores"
        sheet.append((" IBAN ", "Código", "nombre", "Concepto norma"))
        sheet.append((ES, "A", "Inés", "Dietas"))
        sheet.append((None, "nota", None))
        sheet.append((ES_SPACED, "B", " INÉS  ", "Dietas"))
        sheet.append((None, None, "Otro"))
        book.save(self.path)
        before = self.path.read_bytes()
        database = cuentas.read_database(self.path)
        self.assertEqual(database.attrs["excel_rows"], [2, 4, 5])
        self.assertEqual(database.attrs["sheet"], "Proveedores")
        review = cuentas.account_review(database)
        self.assertEqual([r[3] for r in review], ["Aviso", "Aviso", "Error"])
        self.assertIn("filas 4", review[0][4])
        self.assertEqual(review[1][2], "•••• 1332")
        self.assertNotIn(ES, str(review))
        self.assertEqual(before, self.path.read_bytes())

    def test_identical_repeat_is_one_candidate_and_one_transfer(self):
        document(self.folder / "único.pdf", header("INÉS") + summary(("TOTAL GASTOS", "15 EUR")))
        database = db(("Inés", ES, "Comida"), ("  inés ", ES_SPACED, "Comida"))
        index = cuentas.AccountIndex(database)
        self.assertEqual(index.choices(["INÉS", "ines"]), [("Inés", ES, "Comida", 2)])
        self.assertEqual(index.duplicates, {1: 0})
        row, = self.analyze(database)
        self.assertTrue(app.is_payable(row))
        self.assertEqual(row["IBAN"], ES)
        self.assertEqual(row["CONCEPTO_NORMA"], "Comida")
        self.assertEqual(app.find_duplicate_payments([row]), [])
        self.assertEqual(app.payment_total([row]), Decimal("15.00"))

    def test_same_name_multiple_accounts_and_concepts_never_pick_first(self):
        document(self.folder / "gasto.pdf", header() + summary(("TOTAL GASTOS", "15 EUR")))
        for alternative in (("INÉS", DE, ""), ("Ines", ES, "Viaje"), ("Inés", "", "")):
            with self.subTest(alternative=alternative):
                database = db(("Inés", ES, ""), alternative)
                self.assertIsNone(app.find_db_row(database, "INÉS"))
                self.assertEqual(cuentas.account_review(database)[0][3], "Error")
                self.assertEqual(len(cuentas.AccountIndex(database).choices(["Inés"])), 2)
                row, = self.analyze(database)
                self.assertEqual(row["IBAN"], "AMBIGUO")
                self.assertFalse(app.is_payable(row))

    def test_shared_account_including_an_unnamed_row_needs_review(self):
        document(self.folder / "gasto.pdf", header() + summary(("TOTAL GASTOS", "100 EUR")))
        for other in ("Ana", ""):
            with self.subTest(other=other):
                database = db(("Inés", ES, ""), (other, ES_SPACED, ""))
                self.assertIsNone(app.find_db_row(database, "Inés"))
                self.assertIn("compartida", cuentas.account_review(database)[0][4])
                row, = self.analyze(database)
                self.assertEqual(row["IBAN"], "AMBIGUO")
                self.assertFalse(app.is_payable(row))

    def test_n_and_enye_are_not_the_same_provider(self):
        for name in ("Maria Pena", "María Peñ", "María", "María Peña González"):
            database = db(("María Peña", ES, ""))
            _, status, _ = app.find_best_match(name, database["NOMBRE"], database)
            self.assertEqual(status, "AMBIGUO", name)
            self.assertIsNone(app.find_db_row(database, name))
        database = db(("María Peña", ES, ""), ("Maria Pena", DE, ""))
        self.assertEqual(app.find_db_row(database, " Maria   PEN\u0303A ")["IBAN"], ES)
        self.assertEqual(app.find_db_row(database, " María Pena ")["IBAN"], DE)

    def test_changes_invalidate_earlier_approval(self):
        database = db(("Inés", ES, ""), ("Inés", DE, ""))
        original = cuentas.AccountIndex(database)
        row = payment()
        app.review_account(row, original)
        self.assertFalse(app.is_payable(row))
        row["CUENTA_VERIFICADA"] = row["REFERENCIA_CUENTA"]
        self.assertTrue(app.is_payable(row))
        self.assertEqual(app.account_differences([row], database), [])
        for changed in [db(("Inés", DE, "")), db(("Inés", ES, ""), ("Inés", FR, "")),
                        db(("Inés", ES, ""), ("Inés", DE, ""), ("Ana", ES, "")),
                        db(("Inés", ES, "Otro"), ("Inés", DE, ""))]:
            alert, = app.account_differences([row], changed)
            self.assertNotIn(ES, alert)
            current = row.copy()
            app.review_account(current, cuentas.AccountIndex(changed))
            self.assertNotIn("CUENTA_VERIFICADA", current)
            self.assertFalse(app.is_payable(current))
        changed = dict(row, IBAN=DE)
        app.review_account(changed, original)
        self.assertEqual(app.payment_issue(changed)[0], "REVISAR CUENTA")
        no_ref = dict(payment(), CUENTA_PENDIENTE="Comprobar")
        self.assertFalse(app.is_payable(no_ref))

    def test_different_valid_provider_requires_confirmation(self):
        database = db(("Inés", ES, ""), ("Ana", DE, ""))
        row = dict(payment("Ana", iban=DE), INFORME={"tipo": "Gastos", "nombre": "Inés", "importe": 10,
                                                    "moneda": "EUR", "metodo": "Transferencia"})
        self.assertTrue(app.account_differences([row], database))
        app.review_account(row, cuentas.AccountIndex(database))
        self.assertIn("Inés", row["CUENTA_PENDIENTE"])
        self.assertFalse(app.is_payable(row))

    def test_template_is_blank_and_can_be_used_to_save_a_new_account(self):
        cuentas.create_accounts_template(self.path)
        book = openpyxl.load_workbook(self.path)
        self.assertEqual(book.sheetnames, ["Cuentas", "Guía"])
        self.assertEqual(book.active.max_row, 1)
        self.assertEqual(tuple(c.value for c in book.active[1]), cuentas.DB_COLUMNS)
        self.assertEqual(book.active.column_dimensions["B"].number_format, "@")
        self.assertEqual(len(book.active.conditional_formatting), 3)
        rules = [r for key in book.active.conditional_formatting for r in book.active.conditional_formatting[key]]
        self.assertTrue(any("COUNTIF($B$2:$B$10001,B2)" in r.formula[0] for r in rules))
        self.assertTrue(cuentas.read_database(self.path).empty)
        with self.assertRaises(FileExistsError):
            cuentas.create_accounts_template(self.path)
        fresh = cuentas.save_provider_changes(self.path, [("Inés", "IBAN", None, ES)])
        self.assertEqual(fresh.IBAN.tolist(), [ES])
        self.assertEqual(openpyxl.load_workbook(self.path).active.max_row, 2)

    def test_clean_copy_preserves_every_conflict_and_the_original(self):
        source = db(("Inés", ES, "Dietas"), ("INÉS", ES_SPACED, "Dietas"), ("Inés", ES, "Otro"),
                    ("Inés", DE, "Dietas"), ("Ines", ES, "Dietas"), ("Ana", ES, ""), ("Ana", "ES1234", ""),
                    ("Ana", "ES1234", ""), ("", ES, ""), ("=Nombre", FR, "=1+2"))
        source["OTROS"] = "Prueba"
        source.to_excel(self.path, index=False, engine="openpyxl")
        before = self.path.read_bytes()
        with self.assertRaises(FileExistsError):
            cuentas.write_clean_accounts(source, self.path)
        output = self.folder / "Cuentas revisadas.xlsx"
        self.assertEqual(cuentas.write_clean_accounts(source, output), 1)
        self.assertEqual(before, self.path.read_bytes())
        clean = cuentas.read_database(output)
        self.assertEqual(clean.columns.tolist(), list(cuentas.DB_COLUMNS))
        self.assertEqual(clean.values.tolist(), source.drop(index=1).iloc[:, :3].values.tolist())
        self.assertEqual(clean.iloc[-1].CONCEPTO_NORMA, "=1+2")
        with self.assertRaisesRegex(ValueError, "No hay repeticiones"):
            cuentas.write_clean_accounts(clean, self.folder / "otra.xlsx")
        cuentas.save_provider_changes(output, [("Julia", "IBAN", None, "GB82WEST12345698765432")])
        self.assertEqual(openpyxl.load_workbook(output).active.auto_filter.ref, "A1:C11")

    def test_unreliable_books_are_rejected(self):
        for title, headings, row, message in [
            ("Datos", ("nombre", " IBAN ", "iban"), ("Inés", ES, DE), "se repite|Se repite"),
            ("Datos", ("NOMBRE", "Cuenta"), ("Inés", ES), "Faltan columnas"),
            ("Datos", ("NOMBRE", "IBAN"), ("Inés", "=A2"), "Fila 2"),
            ("Datos", ("NOMBRE", "IBAN"), ("Inés", "#REF!"), "Fila 2"),
            ("Remesa", ("NOMBRE", "IBAN", "IMPORTE"), ("Inés", ES, 20), "remesa de salida")
        ]:
            with self.subTest(headings=headings, row=row):
                book = openpyxl.Workbook()
                book.active.title = title
                book.active.append(headings)
                book.active.append(row)
                book.save(self.path)
                with self.assertRaisesRegex(ValueError, message):
                    cuentas.read_database(self.path)

    def test_update_cannot_link_iban_to_another_owner_or_change_several_rows(self):
        db(("Inés", ES, ""), ("INÉS", ES_SPACED, ""), ("Ana", DE, "")).to_excel(self.path, index=False)
        before = self.path.read_bytes()
        for change in (("Inés", "IBAN", ES, FR), ("Ana", "IBAN", DE, ES_SPACED), ("Julia", "IBAN", None, DE),
                       ("Ana", "IBAN", DE, "ES1234")):
            with self.assertRaises(ValueError):
                cuentas.save_provider_changes(self.path, [change])
            self.assertEqual(before, self.path.read_bytes())

    def test_extra_books_are_never_imported_as_expenses(self):
        cuentas.create_accounts_template(self.path)
        db(("Inés", ES, ""), ("INÉS", ES, "")).to_excel(self.folder / "Cuentas revisadas.xlsx", index=False)
        expense(self.folder / "gasto.xlsx")
        row, = self.analyze()
        self.assertEqual(row["FILENAME"], "gasto.xlsx")
        self.assertFalse(app.is_payable(row))
        row["PAGO_CONFIRMADO"] = app.confirmed_payment(row)
        self.assertTrue(app.is_payable(row))
