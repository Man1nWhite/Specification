"""Runtime tests for the Word-side ``СформироватьТКП`` macro.

pyOpenVBA cannot start a real Word COM server, so these tests run the actual VBA
against the recording Word mock in ``tests/_word_mock.py``. They verify what the
macro builds on success and — the part that used to be untestable headlessly —
how it cleans up on every failure path: the document is closed, screen updating
is restored, the preview is preserved once built, and only a Word instance the
macro itself started is quit.
"""

import shutil
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl
from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.interpreter._values import error

from tests._helpers import TEMPLATE, WORKBOOK
from tests._word_mock import ALL_BOOKMARKS, MockWordApplication, install_word_mock


def _put(app, sheet, ref, value):
    source = app.sheet(sheet)
    if isinstance(value, str):
        source.sheet.vba_get("Range", [ref]).vba_set("NumberFormat", "@")
    source.set_value(ref, value)


class WordMacroTests(unittest.TestCase):
    def _open(self, tmp, word=None, attached=None, rename_info=False):
        book = Path(tmp) / "Gen_TKP.xlsm"
        shutil.copy(WORKBOOK, book)
        shutil.copy(TEMPLATE, Path(tmp) / "ТКП_шаблон.dotx")
        if rename_info:
            wb = openpyxl.load_workbook(book, keep_vba=True)
            wb["Наценки-Скидки"].title = "РеквизитыУдалены"
            wb.save(book)
            wb.close()
        app = ExcelApplication.open(book)
        word = word if word is not None else MockWordApplication()
        install_word_mock(app, word, attached_word=attached)
        return app, word

    def _seed(self, app):
        _put(app, "1", "C4", "Модуль ввода")
        _put(app, "1", "D4", "A-1")
        _put(app, "1", "G4", 2)
        _put(app, "Наценки-Скидки", "C2", "104/1")
        _put(app, "Наценки-Скидки", "C3", "Заказчик ООО")
        _put(app, "Наценки-Скидки", "C4", "Объект ТП")

    def _preview_a2(self, app):
        return app.sheet("Спец_ТКП").value("A2")

    # ------------------------------------------------------------------ success
    def test_happy_path_builds_table_and_restores_screen(self):
        with TemporaryDirectory() as tmp:
            app, word = self._open(tmp)
            self._seed(app)
            app.run("СформироватьТКП")
            self.assertEqual(app.dialogs, [])
            self.assertEqual(len(word.documents.added), 1)
            doc = word.document
            self.assertTrue(doc.template.endswith("ТКП_шаблон.dotx"))
            bookmarks = doc._children["bookmarks"]
            self.assertEqual(bookmarks.text("Num"), "№ 104/1")
            self.assertEqual(bookmarks.text("HeaderNum"), "№ 104/1")
            self.assertEqual(bookmarks.text("Customer"), "Заказчик ООО")
            self.assertEqual(bookmarks.text("Object"), "Объект ТП")
            table = doc._children["tables"]._items[0]
            self.assertEqual((table.row_count, table.col_count), (4, 5))
            self.assertEqual(
                table.grid(),
                [
                    ["№ п/п", "Наименование и техническая характеристика", "Артикул", "Ед. изм.", "Кол-во"],
                    ["1", "2", "3", "4", "5"],
                    ["1.", "Оборудование ПТК (шкаф 1)", "", "Компл.", "1"],
                    ["1.", "Модуль ввода", "A-1", "шт.", "2"],
                ],
            )
            # Group row is bold and shaded; the table is Arial 12 with borders.
            group = table._children["rows"]._items[3]
            self.assertTrue(group._children["range"]._children["font"].prop("bold"))
            self.assertEqual(group._children["shading"].prop("backgroundpatterncolor"), 0xD9D9D9)
            self.assertTrue(table._children["borders"].prop("enable"))
            self.assertEqual(table._children["range"]._children["font"].prop("name"), "Arial")
            self.assertEqual(table._children["rows"].prop("alignment"), 1)
            # Screen frozen then restored; a successful run never quits Word.
            self.assertEqual(word.screen_history, [False, True])
            self.assertEqual(word.quit_calls, 0)
            self.assertTrue(word.prop("visible"))
            self.assertEqual(doc.closed, [])

    def test_success_restores_a_disabled_screen_updating(self):
        with TemporaryDirectory() as tmp:
            # The user had screen updating off; a successful run must leave it off
            # rather than force it back on.
            word = MockWordApplication(screen_updating=False)
            app, word = self._open(tmp, word=word)
            self._seed(app)
            app.run("СформироватьТКП")
            self.assertEqual(app.dialogs, [])
            self.assertEqual(word.screen_history, [False, False])
            self.assertFalse(word.prop("screenupdating"))
            self.assertEqual(word.quit_calls, 0)

    # ------------------------------------------------------------------ failures
    def test_missing_bookmarks_are_named_and_cleanup(self):
        with TemporaryDirectory() as tmp:
            word = MockWordApplication(bookmarks=ALL_BOOKMARKS - {"HeaderNum", "Spec_Table"})
            app, word = self._open(tmp, word=word)
            self._seed(app)
            app.run("СформироватьТКП")
            self.assertIn("В шаблоне нет закладок: HeaderNum, Spec_Table", app.dialogs[-1][1])
            self.assertEqual(word.document.closed, [False])
            self.assertEqual(word.quit_calls, 1)
            self.assertEqual(word.quit_args, [False])
            self.assertEqual(word.screen_history[-1], True)
            # The preview was already built, so a later failure must keep it.
            self.assertEqual(self._preview_a2(app), "1.")

    def test_missing_info_sheet_is_named_and_cleanup(self):
        with TemporaryDirectory() as tmp:
            app, word = self._open(tmp, rename_info=True)
            # Seed an item so the preview builds, but the info sheet is gone.
            _put(app, "1", "C4", "Модуль ввода")
            _put(app, "1", "D4", "A-1")
            _put(app, "1", "G4", 2)
            app.run("СформироватьТКП")
            self.assertIn("Не найден лист 'Наценки-Скидки'", app.dialogs[-1][1])
            self.assertEqual(word.document.closed, [False])
            self.assertEqual(word.quit_calls, 1)
            self.assertEqual(word.quit_args, [False])
            self.assertEqual(self._preview_a2(app), "1.")

    def test_documents_add_failure_cleans_up_and_quits(self):
        with TemporaryDirectory() as tmp:
            app, word = self._open(tmp)
            self._seed(app)
            word.documents.fail_on_add = error(5981, "Application-defined or object-defined error")
            app.run("СформироватьТКП")
            message = app.dialogs[-1][1]
            self.assertIn("Не удалось сформировать ТКП", message)
            # The failing step and the original Word error number are named, so
            # the bare "Application-defined or object-defined error" is no longer
            # the whole report.
            self.assertIn("создание документа из шаблона", message)
            self.assertIn("код 5981", message)
            # The Protected-View cause and the one-click fix are spelled out.
            self.assertIn("Защищённый просмотр", message)
            self.assertIn("РазблокироватьШаблонТКП", message)
            self.assertIn("Разблокировать", message)
            self.assertIn("Application-defined or object-defined error", message)
            self.assertEqual(len(word.documents.added), 0)
            self.assertEqual(word.quit_calls, 1)
            self.assertEqual(word.quit_args, [False])
            self.assertEqual(self._preview_a2(app), "1.")

    def test_table_build_failure_restores_screen_and_quits(self):
        with TemporaryDirectory() as tmp:
            word = MockWordApplication(fail_tables_add=error(5, "table insert failed"))
            app, word = self._open(tmp, word=word)
            self._seed(app)
            app.run("СформироватьТКП")
            self.assertIn("Не удалось сформировать ТКП", app.dialogs[-1][1])
            self.assertEqual(word.document.closed, [False])
            self.assertEqual(word.quit_calls, 1)
            self.assertEqual(word.quit_args, [False])
            self.assertEqual(word.screen_history, [False, True])
            self.assertEqual(self._preview_a2(app), "1.")

    def test_spec_build_failure_clears_preview_and_never_starts_word(self):
        with TemporaryDirectory() as tmp:
            app, word = self._open(tmp)
            self._seed(app)
            _put(app, "1", "B18", "Спецификация оборудования Неизвестных")
            app.run("СформироватьТКП")
            self.assertIn("неизвестный раздел", app.dialogs[-1][1])
            # The specification build failed, so the partial preview is cleared
            # and Word was never created.
            self.assertIsNone(self._preview_a2(app))
            self.assertEqual(len(word.documents.added), 0)
            self.assertEqual(word.quit_calls, 0)

    def test_empty_workbook_shows_message_and_never_starts_word(self):
        with TemporaryDirectory() as tmp:
            app, word = self._open(tmp)
            # Metadata only, no items with G > 0.
            _put(app, "Наценки-Скидки", "C2", "104/1")
            app.run("СформироватьТКП")
            self.assertIn("Нет позиций с количеством больше нуля", app.dialogs[-1][1])
            self.assertEqual(len(word.documents.added), 0)
            self.assertEqual(word.quit_calls, 0)

    def test_attached_word_is_not_quit_on_failure(self):
        with TemporaryDirectory() as tmp:
            word = MockWordApplication(bookmarks=ALL_BOOKMARKS - {"Spec_Table"})
            # GetObject returns this already-running instance: createdWord stays
            # False, so a failure must close the document but leave Word running.
            app, word = self._open(tmp, word=word, attached=word)
            self._seed(app)
            app.run("СформироватьТКП")
            self.assertIn("В шаблоне нет закладок: Spec_Table", app.dialogs[-1][1])
            self.assertEqual(word.document.closed, [False])
            self.assertEqual(word.quit_calls, 0)


if __name__ == "__main__":
    unittest.main()


class MergedPreviewTests(unittest.TestCase):
    """The macro must survive a preview sheet left with merges from an old file.

    Regression: Gen_TKP.xlsm shipped with A3:A4 … E3:E4 and F3:H3 merged, so
    Range.ClearContents raised Excel 1004 "Cannot change part of a merged cell"
    in both СобратьСпецификацию and ОчиститьПредпросмотр — every macro run
    failed on a fresh checkout.
    """

    def test_macro_clears_a_merged_preview(self):
        import openpyxl
        from pyopenvba import ExcelFile
        from pyopenvba.apps.excel import ExcelApplication

        from tests._helpers import WORKBOOK

        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "Gen_TKP.xlsm"
            shutil.copy(WORKBOOK, book)
            wb = openpyxl.load_workbook(book, keep_vba=True)
            preview = wb["Спец_ТКП"]
            for ref in ("I3:K3", "L3:N3"):
                preview.unmerge_cells(ref)
            preview.merge_cells("A3:E4")
            preview["A3"] = "старый заголовок"
            wb.save(book)
            wb.close()

            source = (Path(__file__).resolve().parents[1] / "Module1.bas").read_text(encoding="utf-8")
            with ExcelFile(book) as workbook:
                workbook.set_module("Module1", source.replace("\n", "\r\n"))
                workbook.save(allow_protected=True)

            app = ExcelApplication.open(book)
            app.run("ОбновитьСпецификациюТКП")
            sheet = app.sheet("Спец_ТКП")
            self.assertEqual(sheet.value("A1"), "№ п/п")
            self.assertEqual(sheet.value("E1"), "Кол-во")
            # The merge that covered the preview is gone.
            self.assertFalse([a for a in sheet.sheet.merged_areas if a.left <= 6])
