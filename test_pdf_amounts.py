import unittest
from unittest.mock import patch
from types import SimpleNamespace

import pandas as pd

from process_remesa import extract_info_from_pdf, extract_pdf_amount


class PdfAmountTests(unittest.TestCase):
    def test_report_total_precedes_identity_document(self):
        pages = ["TOTAL GASTOS:\n60\u00a0EUR", "DNI 12.345.678 Z, recibí 60,00 €"]
        self.assertEqual(extract_pdf_amount(pages), 60)

    def test_report_total_precedes_attachment_timestamp(self):
        pages = ["TOTAL GASTOS:\n10\u00a0EUR",
                 "Recibo: WhatsApp Image 2026-10-19 at 12.18.08.jpeg"]
        self.assertEqual(extract_pdf_amount(pages), 10)

    def test_supported_number_formats(self):
        for text, expected in [("60 EUR", 60), ("60 €", 60),
                               ("1.234,56 EUR", 1234.56),
                               ("1,234.56 €", 1234.56),
                               ("1.998 €", 1998), ("1234,56 eur", 1234.56)]:
            with self.subTest(text=text):
                self.assertEqual(extract_pdf_amount([text]), expected)
                self.assertEqual(extract_pdf_amount(["TOTAL GASTOS: " + text]), expected)

    def test_total_without_currency(self):
        self.assertEqual(extract_pdf_amount(["Cantidad total:\n28,92"]), 28.92)

    def test_specific_total_wins_over_column_header_and_receipt(self):
        self.assertEqual(extract_pdf_amount([
            "Total\n1\n10 EUR\nTOTAL GASTOS:\n10 EUR", "Total 100 €"]), 10)

    def test_unrelated_numbers_are_not_payments(self):
        for text in ["DNI 12.345.678 Z", "Image at 12.18.08.jpeg",
                     "TOTAL GASTOS:\nNotas: DNI 12.345.678 Z", ""]:
            with self.subTest(text=text):
                self.assertEqual(extract_pdf_amount([text]), 0)

    def test_page_boundary_is_not_crossed(self):
        self.assertEqual(extract_pdf_amount(["TOTAL GASTOS:", "12345678"]), 0)

    def test_attachment_totals_and_currency_are_ignored(self):
        for first_page, expected in [("Informe sin importe", 0),
                                     ("Gasto: 10 EUR", 10),
                                     ("Total: 10 EUR", 10), ("", 0)]:
            with self.subTest(first_page=first_page):
                self.assertEqual(extract_pdf_amount([
                    first_page, "TOTAL GASTOS: 999 EUR\nRecibo 5000 €"]), expected)
        self.assertEqual(extract_pdf_amount([]), 0)

    def test_pdf_extraction_uses_total_and_preserves_name_matching(self):
        pages = [SimpleNamespace(extract_text=lambda: "Nombre: PROVEEDOR PRUEBA\nTOTAL GASTOS: 10 EUR"),
                 SimpleNamespace(extract_text=lambda: "WhatsApp Image at 12.18.08.jpeg")]
        db = pd.DataFrame([{"NOMBRE": "PROVEEDOR PRUEBA", "IBAN": ""}])
        with patch("process_remesa.pypdf.PdfReader", return_value=SimpleNamespace(pages=pages)):
            name, amount, status, _ = extract_info_from_pdf("FA26_PRUEBA.pdf", db)
        self.assertEqual((name, amount, status), ("PROVEEDOR PRUEBA", 10, "OK"))


if __name__ == "__main__":
    unittest.main()
