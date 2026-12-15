import json
from pathlib import Path
import tempfile
import time
import tkinter as tk
import unittest
from unittest.mock import patch
from xml.etree import ElementTree

import openpyxl
import pandas as pd

import process_remesa as app


ES = "ES9121000418450200051332"
DE = "DE89370400440532013000"
CONFIG = {"sepa_nombre": "Empresa", "sepa_iban": ES, "sepa_cif": "A12345678"}
RESTORE_SESSION = app.RemesaApp.load_session


def payment(name="Inés", amount=10, iban=ES, filename="Informe.pdf"):
    return dict(NOMBRE=name, IBAN=iban, IMPORTE=amount, FILENAME=filename, CONCEPTO_NORMA="Dietas")


def expense(path):
    book = openpyxl.Workbook()
    book.active["C2"] = "Inés"
    book.active["J56"] = "1.234,56"
    book.save(path)


class Files(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.path = self.folder / "proveedores.xlsx"
        self.db = pd.DataFrame([{"NOMBRE": "Inés", "IBAN": ES}])
        self.db.to_excel(self.path, index=False)

    def test_only_expenses_in_folder(self):
        expense(self.folder / "Gasto.xlsx")
        for filename in (app.TEMPLATE_FILE, app.DEFAULT_DB_FILE, "~$gasto.xlsx", "REMESA_GENERADA_123.xlsx"):
            (self.folder / filename).touch()
        (self.folder / "directorio.pdf").mkdir()
        rows = app.generate_remesa_data(self.folder, self.db, db_path=self.path)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["IMPORTE"], 1234.56)
        self.assertEqual(rows[0]["IBAN"], ES)

    def test_same_name_different_accounts(self):
        expense(self.folder / "Gasto.xlsx")
        db = pd.DataFrame([payment(iban=ES), payment(iban=DE)])
        rows = app.generate_remesa_data(self.folder, db, db_path=self.path)
        self.assertEqual(rows[0]["AMBIGUOUS_CANDIDATES"], [("Inés", ES), ("Inés", DE)])
        self.assertFalse(app.is_payable(rows[0]))
        self.assertIsNone(app.find_db_row(db, "ines"))

    def test_workbook_changes_preserve_other_data(self):
        book = openpyxl.load_workbook(self.path)
        book.create_sheet("Notas")["B2"] = "=1+2"
        book.save(self.path)
        saved = app.save_provider_changes(self.path, [
            ("Inés", "IBAN", ES, DE), ("Inés", "CONCEPTO_NORMA", "", "=Dietas"),
            ("Otro", "IBAN", None, ES)])
        self.assertEqual(saved.IBAN.tolist(), [DE, ES])
        book = openpyxl.load_workbook(self.path)
        self.assertEqual(book["Notas"]["B2"].value, "=1+2")
        self.assertEqual(book.active["C2"].data_type, "s")
        self.assertEqual(book.active["C2"].value, "=Dietas")

    def test_stale_database_change_rejected(self):
        before = self.path.read_bytes()
        with self.assertRaises(ValueError):
            app.save_provider_changes(self.path, [("Inés", "IBAN", DE, ES)])
        self.assertEqual(before, self.path.read_bytes())

    def test_xml_matches_displayed_cents(self):
        rows = [payment(amount=1.006), payment(amount=1.006), payment(amount=0), payment(iban="NO ENCONTRADO")]
        xml = self.folder / "test.xml"
        app.generate_sepa_xml(rows, CONFIG, xml, "2028-02-29")
        root = ElementTree.parse(xml)
        self.assertEqual(root.findtext(".//{*}ReqdExctnDt"), "2028-02-29")
        self.assertEqual([x.text for x in root.findall(".//{*}CtrlSum")], ["2.02", "2.02"])
        self.assertEqual([x.text for x in root.findall(".//{*}InstdAmt")], ["1.01", "1.01"])
        self.assertEqual(len(app.find_duplicate_payments(rows)), 1)

    def test_excel_review(self):
        rows = [payment("=Test"), payment(amount=0), payment(iban="ES1234")]
        filename = app.save_to_excel(rows, self.folder / "none", str(self.folder / "test"))
        ws = openpyxl.load_workbook(filename).active
        self.assertEqual(ws.max_row, 4)
        self.assertEqual(ws["A2"].data_type, "s")
        self.assertEqual(ws["C2"].value, 10)
        self.assertEqual(len({ws[f"A{i}"].fill.fgColor.rgb for i in range(2, 5)}), 3)

    def test_manual_amounts(self):
        for text in ("1234,56", "1.234,56 €", "1,234.56", "1234.56"):
            self.assertEqual(app.manual_amount(text), 1234.56)
        for text in ("1,2,34", "1234.567", "NaN", "inf", "1.234.56", ""):
            with self.assertRaises(ValueError):
                app.manual_amount(text)
        for number in (float("nan"), float("inf"), 0.001, -1):
            self.assertFalse(app.is_payable(payment(amount=number)))


    def test_optional_xml_fields_are_not_empty_elements(self):
        xml = ElementTree.fromstring(app.build_sepa_xml([payment()], CONFIG))
        for tag in ("PstCd", "TwnNm", "AdrLine", "CtrySubDvsn", "BIC"):
            self.assertIsNone(xml.find(f".//{{*}}{tag}"))
        self.assertEqual(xml.findtext(".//{*}DbtrAgt/{*}FinInstnId/{*}Othr/{*}Id"), "NOTPROVIDED")
        full = dict(CONFIG, sepa_bic="BSCHESMMXXX", sepa_cp="28001")
        xml = ElementTree.fromstring(app.build_sepa_xml([payment()], full))
        self.assertEqual(xml.findtext(".//{*}BIC"), "BSCHESMMXXX")
        self.assertEqual(xml.findtext(".//{*}PstCd"), "28001")

    def test_invalid_export_fields(self):
        with self.assertRaises(ValueError):
            app.build_sepa_xml([payment()], CONFIG, "2026-02-29")
        for field in ({"sepa_bic": "BSCHES01"}, {"sepa_pais": "12"}, {"sepa_iban": "ES"}):
            with self.assertRaises(app.SepaConfigError):
                app.build_sepa_xml([payment()], dict(CONFIG, **field))
        for name in ("", "REVISAR: Inés", "NO NAME (Gasto.pdf)"):
            self.assertFalse(app.is_payable(payment(name)))

    def test_source_updater_never_replaces_python(self):
        with patch.object(app.sys, "frozen", False, create=True), patch.object(app.urllib_request, "urlopen") as request:
            self.assertFalse(app.download_and_apply_update("https://example.invalid", "app.exe"))
            request.assert_not_called()


class Window(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(str(error))
        self.addCleanup(self.root.destroy)
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.session = self.folder / "session.json"
        self.enterContext(patch.multiple(app, SESSION_FILE=self.session, CONFIG_FILE=self.folder / "config.json"))
        self.enterContext(patch.object(app.RemesaApp, "_auto_check_updates", return_value=None))
        self.enterContext(patch.object(app.RemesaApp, "load_session", return_value=None))
        self.dialog = self.enterContext(patch.object(app, "messagebox"))
        self.dialog.askyesno.return_value = True
        self.ui = app.RemesaApp(self.root)
        self.ui.config.update(CONFIG)
        self.ui.current_results = [payment(amount=1234.56), payment("Pedro", 200, "AMBIGUO"), payment("Ana", 1234.56)]
        self.ui.refresh_table()
        self.root.update()

    def test_filters_search_total_and_preview(self):
        ui = self.ui
        ui._filter("duplicates")
        self.assertEqual(len(ui.tree.get_children()), 2)
        ui.search_var.set("ines")
        self.assertEqual(list(ui._item_by_index), [0])
        ui.search_var.set("1.234,56")
        self.assertEqual(len(ui.tree.get_children()), 2)
        ui._reset_view()
        ui._filter("issues")
        self.assertEqual(list(ui._item_by_index), [1])
        self.assertEqual(ui.total_label["text"], "2.469,12 €")
        ui.preview_sepa()
        self.dialog.showerror.assert_not_called()
        preview = next(w for w in self.root.winfo_children() if isinstance(w, app.SepaPreviewDialog))
        self.assertEqual(len(preview.table.get_children()), 2)
        preview.destroy()

    def test_no_fallback_to_today(self):
        self.ui.sepa_date_var.set("31/02/2026")
        with patch.object(app, "build_sepa_xml") as build:
            self.ui.preview_sepa()
            self.ui.generate_sepa()
            build.assert_not_called()
        self.assertEqual(self.dialog.showerror.call_count, 2)

    def test_selection_after_sort_and_last_deletion(self):
        ui = self.ui
        ui._select_indices([0])
        ui._sort_table("nombre_db")
        self.assertEqual(ui.current_results[ui._selected_indices()[0]]["NOMBRE"], "Inés")
        ui.tree.selection_set(ui.tree.get_children())
        ui._delete_selected_row()
        self.assertEqual(json.loads(self.session.read_text())["results"], [])
        for btn in (ui.btn_save, ui.btn_sepa, ui.btn_sepa_preview):
            self.assertTrue(btn.instate(["disabled"]))

    def test_inline_edit_changes_total(self):
        ui = self.ui
        ui._begin_edit(ui._item_by_index[0], "importe")
        ui._editor.delete(0, "end")
        ui._editor.insert(0, "12,34")
        ui._commit_edit()
        self.assertEqual(ui.total_label["text"], "1.246,90 €")
        self.assertFalse(ui.duplicate_ids)
        ui._apply_cell_value(0, "nombre_db", "Otro")
        self.assertFalse(app.is_payable(ui.current_results[0]))

    def run_analysis(self):
        self.ui.start_processing_thread()
        self.assertTrue(self.ui.busy)
        self.assertTrue(self.ui.btn_sepa_preview.instate(["disabled"]))
        deadline = time.monotonic() + 8
        while self.ui.busy and time.monotonic() < deadline:
            self.root.update()
            time.sleep(.01)
        self.assertFalse(self.ui.busy)

    def test_failed_empty_then_successful_analysis(self):
        ui = self.ui
        db = self.folder / "base.xlsx"
        ui.folder_var.set(str(self.folder))
        ui.db_var.set(str(db))
        db.write_text("invalid")
        previous = ui.current_results
        self.run_analysis()
        self.dialog.showerror.assert_called_once()
        self.assertIs(ui.current_results, previous)
        pd.DataFrame([payment()]).to_excel(db, index=False)
        self.run_analysis()
        self.assertIs(ui.current_results, previous)
        expense(self.folder / "Gasto.xlsx")
        self.run_analysis()
        # El Excel antiguo no identifica la forma de pago.
        self.assertEqual(ui.total_label["text"], "0,00 €")
        self.assertEqual(ui.current_results[0]["IMPORTE"], 1234.56)
        ui._open_row_dialog(0)
        edit = next(w for w in self.root.winfo_children() if isinstance(w, app.EditDialog))
        edit.confirm_var.set(True)
        edit.save()
        self.assertEqual(ui.total_label["text"], "1.234,56 €")
        self.assertEqual(len(ui.current_results), 1)
        self.assertEqual(ui.source[1], str(db))

    def test_undo_filtered_deletion(self):
        ui = self.ui
        ui._filter("issues")
        ui._select_indices([1])
        ui._delete_selected_row()
        self.assertEqual(len(ui.current_results), 2)
        ui.undo_button.invoke()
        self.assertEqual(ui.current_results[1]["NOMBRE"], "Pedro")
        self.assertEqual(len(ui.tree.get_children()), 3)
        self.assertEqual(len(json.loads(self.session.read_text())["results"]), 3)
        self.assertTrue(ui.undo_button.instate(["disabled"]))

    def test_invalid_multiline_paste_is_atomic(self):
        ui = self.ui
        ui._select_indices([0, 1])
        ui._focus_column = "importe"
        original = ui._snapshot()
        with patch.object(ui, "_clipboard_get", return_value="10,00\nincorrecto"):
            ui._paste_cells()
        self.assertEqual(ui.current_results, original)
        self.dialog.showerror.assert_called_once()

    def test_cancel_does_not_replace_rows(self):
        ui = self.ui
        db = self.folder / "db.xlsx"
        ui.folder_var.set(str(self.folder))
        ui.db_var.set(str(db))
        pd.DataFrame([payment()]).to_excel(db, index=False)
        expense(self.folder / "Gasto.xlsx")
        old = ui.current_results
        ui.start_processing_thread()
        ui.btn_process.invoke()
        deadline = time.monotonic() + 8
        while ui.busy and time.monotonic() < deadline:
            self.root.update()
            time.sleep(.01)
        self.assertFalse(ui.busy)
        self.assertIs(ui.current_results, old)
        self.assertEqual(ui.lbl_status["text"], "Análisis cancelado")
        self.assertTrue(ui.btn_sepa.instate(["!disabled"]))

    def test_payment_dialog_only_commits_on_valid_amount(self):
        ui = self.ui
        ui._open_row_dialog(0)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.EditDialog))
        dialog.name_var.set("Prueba")
        dialog.amount_var.set("incorrecto")
        dialog.save()
        self.assertEqual(ui.current_results[0]["NOMBRE"], "Inés")
        dialog.amount_var.set("25,15")
        dialog.save()
        self.assertEqual(ui.current_results[0]["IMPORTE"], 25.15)
        ui.undo()
        self.assertEqual(ui.current_results[0]["NOMBRE"], "Inés")

    def test_ambiguity_uses_selected_account(self):
        ui = self.ui
        ui.loaded_db_df = pd.DataFrame([payment(), {**payment(iban=DE), "CONCEPTO_NORMA": "Otro"}])
        row = ui.current_results[1]
        row["AMBIGUOUS_CANDIDATES"] = [("Inés", ES), ("Inés", DE)]
        ui._open_row_dialog(1)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.AmbiguityResolverDialog))
        self.assertFalse(dialog.table.selection())
        dialog.table.selection_set("1")
        dialog.select()
        self.assertEqual(row["IBAN"], DE)
        self.assertEqual(row["CONCEPTO_NORMA"], "Otro")
        self.assertTrue(app.is_payable(row))

    def test_export_uses_all_rows_even_when_view_is_filtered(self):
        ui = self.ui
        ui._filter("issues")
        ui.sepa_date_var.set("29/02/2028")
        with patch.object(app, "generate_sepa_xml", return_value="pago.xml") as generate:
            ui.generate_sepa()
            generate.assert_called_once_with(ui.current_results, ui.config, exec_date="2028-02-29")
            self.assertEqual(len(generate.call_args.args[0]), 3)
        self.assertEqual(self.dialog.askyesno.call_count, 2)

    def test_reject_duplicate_confirmation(self):
        self.dialog.askyesno.side_effect = [True, False]
        with patch.object(app, "generate_sepa_xml") as generate:
            self.ui.generate_sepa()
            generate.assert_not_called()

    def test_database_path_bound_to_current_analysis(self):
        ui = self.ui
        first = self.folder / "first.xlsx"
        ui.loaded_db_df = pd.DataFrame([payment()])
        ui.loaded_db_df.to_excel(first, index=False)
        ui.source = (str(self.folder), str(first))
        other = self.folder / "other.xlsx"
        ui.db_var.set(str(other))
        ui.save_new_db_entry("Inés", DE)
        self.assertEqual(app.read_database(first).iloc[0].IBAN, DE)
        self.assertFalse(other.exists())
        ui.save_session()
        self.assertEqual(json.loads(self.session.read_text())["db"], str(first))

    def test_requests_are_read_only_and_disable_sepa(self):
        ui = self.ui
        request = dict(payment(), INFORME={"tipo": "Petición", "nombre": "Inés", "estado": "PETICIÓN", "peticion": 10,
                                          "importe": 10, "moneda": "EUR", "motivo": "Fuera de SEPA"})
        ui.current_results = [payment(), request]
        ui.refresh_table()
        self.assertEqual(list(ui._item_by_index), [0])
        ui._filter("issues")
        self.assertFalse(ui._item_by_index)
        ui._filter("requests")
        self.assertEqual(list(ui._item_by_index), [1])
        ui._select_indices([1])
        self.assertTrue(ui.btn_sepa.instate(["disabled"]))
        self.assertTrue(ui.btn_sepa_preview.instate(["disabled"]))
        self.assertEqual(ui.total_label["text"], "10,00 €")
        with patch.object(app, "generate_sepa_xml") as generate, patch.object(ui, "_clipboard_get") as clipboard:
            ui._paste_cells()
            ui._paste_provider()
            ui._delete_selected_row()
            ui.generate_sepa()
            clipboard.assert_not_called()
            generate.assert_not_called()
        self.assertEqual(len(ui.current_results), 2)
        ui._open_row_dialog(1)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.ReadOnlyDialog))
        self.assertFalse(hasattr(dialog, "iban_var"))
        dialog.destroy()
        ui._filter("all")
        self.assertTrue(ui.btn_sepa.instate(["!disabled"]))

    def test_account_review_search_copy_and_no_overwrite(self):
        ui = self.ui
        book = self.folder / "db.xlsx"
        copy = self.folder / "Copia.xlsx"
        pd.DataFrame([payment(), payment("INÉS"), payment("Pedro", iban=DE)]).to_excel(book, index=False)
        before = book.read_bytes()
        ui.db_var.set(str(book))
        ui.open_accounts()
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.AccountsDialog))
        self.assertTrue(dialog.clean_button.instate(["!disabled"]))
        dialog.query.set("ines")
        self.assertEqual(len(dialog.table.get_children()), 2)
        dialog.query.set(DE[-4:])
        self.assertEqual(len(dialog.table.get_children()), 1)
        dialog.only_issues.set(True)
        dialog.render()
        self.assertFalse(dialog.table.get_children())
        dialog.query.set("")
        self.assertEqual(len(dialog.table.get_children()), 2)
        with patch.object(app.filedialog, "asksaveasfilename", return_value=str(book)):
            dialog.copy_clean()
        self.dialog.showwarning.assert_called_once()
        with patch.object(app.filedialog, "asksaveasfilename", return_value=str(copy)):
            dialog.copy_clean()
        self.assertEqual(book.read_bytes(), before)
        self.assertEqual(len(app.read_database(copy)), 2)
        self.assertEqual(ui.db_var.get(), str(book))
        self.assertTrue(dialog.clean_button.instate(["disabled"]))
        dialog.use_book()
        self.assertEqual(ui.db_var.get(), str(copy))

    def test_shared_iban_no_preselection_and_explicit_choice(self):
        ui = self.ui
        ui.loaded_db_df = pd.DataFrame([payment(), payment("Ana")])
        row = dict(payment(iban="AMBIGUO"), AMBIGUOUS_CANDIDATES=[("Inés", ES)])
        ui.current_results = [row]
        ui.refresh_table()
        ui._open_row_dialog(0)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.AmbiguityResolverDialog))
        self.assertFalse(dialog.table.selection())
        dialog.select()
        self.assertFalse(app.is_payable(row))
        dialog.table.selection_set("0")
        self.root.update()
        self.assertIn("Ana", dialog.notice["text"])
        dialog.select()
        self.assertTrue(app.is_payable(row))
        self.assertEqual(row["FILA_CUENTA"], 2)
        ui._open_row_dialog(0)
        edit = next(w for w in self.root.winfo_children() if isinstance(w, app.EditDialog))
        self.assertTrue(edit.account_check.get())
        edit.account_check.set(False)
        edit.save()
        self.assertFalse(app.is_payable(row))
        self.assertFalse(row.get("CUENTA_VERIFICADA"))

    def test_changing_workbook_after_analysis_blocks_all_exports(self):
        for action, target in [("generate_sepa", "generate_sepa_xml"), ("preview_sepa", "build_sepa_xml"),
                               ("save_results", "save_to_excel")]:
            with self.subTest(action=action):
                ui = self.ui
                db = self.folder / "base.xlsx"
                ui.current_results = [payment()]
                ui.loaded_db_df = pd.DataFrame([payment()])
                ui.loaded_db_df.to_excel(db, index=False)
                ui.source = (str(self.folder), str(db))
                ui._filter("all")
                pd.DataFrame([payment(iban=DE)]).to_excel(db, index=False)
                with patch.object(app, target) as export:
                    getattr(ui, action)()
                    export.assert_not_called()
                self.assertEqual(ui.view, "issues")
                self.assertEqual(ui.current_results[0]["IBAN"], ES)
                self.assertEqual(ui.total_label["text"], "0,00 €")
                self.assertEqual(app.payment_issue(ui.current_results[0])[0], "REVISAR CUENTA")

    def test_clipboard_replaces_old_copy_and_checks_original_report_name(self):
        ui = self.ui
        row = dict(payment(), INFORME={"nombre": "Inés", "tipo": "Gastos", "moneda": "EUR", "importe": 10,
                                      "metodo": "Transferencia"}, CONCEPTO_ORIGEN=app.CONCEPT_FROM_DB)
        ui.current_results = [row]
        ui.loaded_db_df = pd.DataFrame([payment(), payment("Ana", iban=DE)])
        ui.refresh_table()
        ui._select_indices([0])
        ui._copy_provider()
        with patch.object(ui, "_clipboard_get", return_value=f"Ana\t{DE}\r\n"):
            ui._paste_provider()
        self.assertEqual(row["IBAN"], DE)
        self.assertEqual(row["NOMBRE"], "Ana")
        self.assertEqual(row["CONCEPTO_NORMA"], app.DEFAULT_CONCEPT)
        self.assertEqual(app.payment_issue(row)[0], "REVISAR CUENTA")
        ui._open_row_dialog(0)
        edit = next(w for w in self.root.winfo_children() if isinstance(w, app.EditDialog))
        self.assertFalse(edit.account_check.get())
        edit.account_check.set(True)
        edit.save()
        self.assertTrue(app.is_payable(row))
        for value in ("", "Solo nombre", f"Inés\t{ES}\nAna\t{DE}"):
            with patch.object(ui, "_clipboard_get", return_value=value):
                ui._paste_provider()
            self.assertEqual(row["NOMBRE"], "Ana")

    def test_paste_amount_does_not_override_balance(self):
        ui = self.ui
        ui.current_results = [dict(payment(), INFORME={"nombre": "Inés", "tipo": "Gastos", "moneda": "EUR",
                                                      "importe": 10, "metodo": "Transferencia"})]
        ui.refresh_table()
        ui._select_indices([0])
        ui._focus_column = "nombre_db"
        with patch.object(ui, "_clipboard_get", return_value=f"Ana\t{DE}\t900,00"):
            ui._paste_cells()
        self.assertEqual(ui.current_results[0]["NOMBRE"], "Inés")
        self.assertEqual(ui.current_results[0]["IMPORTE"], 10)
        self.dialog.showerror.assert_called_once()

    def test_missing_source_book_cannot_export(self):
        self.ui.source = (str(self.folder), str(self.folder / "ausente.xlsx"))
        with patch.object(app, "build_sepa_xml") as build:
            self.ui.preview_sepa()
            build.assert_not_called()
        self.dialog.showerror.assert_called_once()

    def test_autocomplete_never_accepts_first_partial_match_on_tab(self):
        chosen = []
        entry = app.AutocompleteEntry(self.root, values=["Ana Pérez", "Ana Peña"], on_select=chosen.append)
        entry.pack()
        entry.insert(0, "Ana")
        entry.show_list()
        self.root.update()
        self.assertFalse(entry._listbox.curselection())
        entry._on_tab(None)
        self.assertEqual(chosen, [])
        self.assertEqual(entry.get(), "Ana")
        entry.show_list()
        self.root.update()
        entry._move_selection(1)
        entry._on_return(None)
        self.assertEqual(len(chosen), 1)
        self.assertEqual(entry.get(), chosen[0])

    def test_conflicting_manual_concepts_cannot_overwrite_the_default(self):
        ui = self.ui
        ui.loaded_db_df = pd.DataFrame([payment()])
        ui.current_results = [dict(payment(), CONCEPTO_ORIGEN=app.CONCEPT_MANUAL, CONCEPTO_NORMA=value)
                              for value in ("Alojamiento", "Viaje")]
        self.assertEqual(ui._pending_concept_updates(), [])

    def test_restored_accounts_use_current_book_and_legacy_rows_are_held(self):
        ui = self.ui
        book = self.folder / "db.xlsx"
        pd.DataFrame([payment(iban=DE)]).to_excel(book, index=False)
        ui.source = (str(self.folder), str(book))
        modern = dict(payment(), INFORME={"tipo": "Gastos", "moneda": "EUR", "importe": 10, "nombre": "Inés",
                                         "metodo": "Transferencia"})
        ambiguous = dict(modern, IBAN="AMBIGUO", AMBIGUOUS_CANDIDATES=[("Inés", ES), ("Inés", DE)])
        ui.current_results = [modern, payment(iban=ES), ambiguous]
        ui.save_session()
        self.assertNotIn(DE, self.session.read_text())
        ui.current_results = []
        RESTORE_SESSION(ui)
        modern, previous, ambiguous = ui.current_results
        self.assertEqual(app.payment_issue(modern)[0], "REVISAR CUENTA")
        self.assertEqual(app.payment_issue(previous)[0], "REANALIZAR")
        self.assertEqual(ui.total_label["text"], "0,00 €")
        ui._open_row_dialog(2)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.AmbiguityResolverDialog))
        self.assertEqual(len(dialog.options), 1)
        self.assertEqual(dialog.options[0][1], DE)
        self.assertFalse(dialog.table.selection())
        dialog.destroy()

    def test_excluded_documents_are_read_only_including_multirow_paste(self):
        ui = self.ui
        report = {"tipo": "Gastos", "moneda": "EUR", "importe": 10, "nombre": "Inés",
                  "metodo": "Tarjeta", "estado": "TARJETA", "motivo": "Pago con tarjeta"}
        ui.current_results = [payment(), dict(payment(iban=""), INFORME=report)]
        ui.refresh_table()
        ui._select_indices([0, 1])
        ui._focus_column = "iban"
        with patch.object(ui, "_clipboard_get", return_value=DE):
            ui._paste_cells()
        self.assertEqual([r["IBAN"] for r in ui.current_results], [ES, ""])
        ui._open_row_dialog(1)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, app.ReadOnlyDialog))
        self.assertFalse(hasattr(dialog, "iban_var"))
        dialog.destroy()
