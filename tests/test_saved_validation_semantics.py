"""Excel serialization changes are harmless; real rule or freeze changes are not."""
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from xml.etree.ElementTree import fromstring
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.formatting.rule import IconSet, Rule
from openpyxl.worksheet.views import Pane

from scripts.check_three_bank_validation import checked_workbook, icon_cells, icon_signature, pane_signature, same_preserved_value
from scripts.diagnose_workbook_xml import inspect


class BrokenWorkbookDiagnosticsTests(TestCase):
    def test_reports_the_exact_ooxml_member_without_modifying_the_file(self):
        with TemporaryDirectory() as folder:
            good=Path(folder)/'good.xlsx'
            Workbook().save(good)
            bad=Path(folder)/'bad.xlsx'
            with ZipFile(good) as source, ZipFile(bad,'w') as target:
                for member in source.infolist():
                    data=source.read(member.filename)
                    if member.filename=='xl/worksheets/sheet1.xml':
                        data=data.replace(b'<sheetData>',b'<unknown:broken/><sheetData>')
                    target.writestr(member,data)
            original=bad.read_bytes()
            with self.assertRaisesRegex(ValueError,r'bad\.xlsx.*xl/worksheets/sheet1\.xml.*unbound prefix'):
                checked_workbook(bad)
            self.assertEqual(inspect(bad)['member'],'xl/worksheets/sheet1.xml')
            self.assertIsNone(inspect(good)['error'])
            self.assertEqual(bad.read_bytes(),original)


class PremierFormulaSemanticsTests(TestCase):
    def test_excel_optional_sheet_quotes_only(self):
        original="=IF(COUNTIFS('本期专属明细'!$A$4:$A$35,\"key\")<>1,\"待核实\",1)"
        saved=original.replace("'本期专属明细'!",'本期专属明细!')
        self.assertTrue(same_preserved_value('Premier Rates',original,saved))
        self.assertFalse(same_preserved_value('Other Sheet',original,saved))
        self.assertFalse(same_preserved_value('Premier Rates',original,saved.replace('$A$35','$A$34')))


class IconSemanticsTests(TestCase):
    def setUp(self):
        self.explicit = IconSet.from_tree(fromstring('''<iconSet iconSet="3Arrows" showValue="1" reverse="0">
          <cfvo type="num" val="0"/><cfvo type="num" val="0" gte="1"/>
          <cfvo type="num" val="0" gte="0"/></iconSet>'''))
        self.saved = IconSet.from_tree(fromstring('''<iconSet iconSet="3Arrows">
          <cfvo type="num" val="0"/><cfvo type="num" val="0"/>
          <cfvo type="num" val="0" gte="0"/></iconSet>'''))

    def test_excel_omitted_defaults_are_equivalent(self):
        self.assertEqual(icon_signature(self.explicit), icon_signature(self.saved))
        self.assertIsNone(self.saved.showValue)  # Validation does not modify rules.

    def test_actual_icon_changes_remain_detectable(self):
        for attribute, value in [('reverse', True), ('showValue', False), ('iconSet', '3Flags')]:
            with self.subTest(attribute=attribute):
                changed = deepcopy(self.saved)
                setattr(changed, attribute, value)
                self.assertNotEqual(icon_signature(self.explicit), icon_signature(changed))

    def test_threshold_value_type_operator_and_order_are_preserved(self):
        for attribute, value in [('val', 1), ('type', 'percent'), ('gte', False)]:
            with self.subTest(attribute=attribute):
                changed = deepcopy(self.saved)
                setattr(changed.cfvo[1], attribute, value)
                self.assertNotEqual(icon_signature(self.explicit), icon_signature(changed))
        changed = deepcopy(self.saved)
        changed.cfvo.reverse()
        self.assertNotEqual(icon_signature(self.explicit), icon_signature(changed))

    def test_cell_coverage_is_still_checked(self):
        a, b = Workbook().active, Workbook().active
        a.conditional_formatting.add('B2:B4', Rule(type='iconSet', iconSet=self.explicit))
        b.conditional_formatting.add('B2:B3', Rule(type='iconSet', iconSet=self.saved))
        old, new = icon_cells(a), icon_cells(b)
        self.assertEqual(old[(2, 2)], new[(2, 2)])
        self.assertFalse(old[(4, 2)].issubset(new.get((4, 2), set())))


class PaneSemanticsTests(TestCase):
    def setUp(self):
        self.before, self.after = Workbook().active, Workbook().active
        self.before.freeze_panes = 'C4'
        self.after.freeze_panes = 'C4'

    def test_scroll_and_active_pane_do_not_change_frozen_rows_or_columns(self):
        self.after.sheet_view.pane.topLeftCell = 'C47'
        self.after.sheet_view.pane.activePane = 'topLeft'
        self.assertNotEqual(self.before.freeze_panes, self.after.freeze_panes)
        self.assertEqual(pane_signature(self.before), pane_signature(self.after))

    def test_changed_row_column_or_removed_freeze_is_detected(self):
        for value in ['D4', 'C5', None]:
            with self.subTest(freeze=value):
                self.after.freeze_panes = value
                self.assertNotEqual(pane_signature(self.before), pane_signature(self.after))

    def test_split_window_is_not_a_frozen_pane(self):
        self.after.sheet_view.pane = Pane(xSplit=2, ySplit=3, state='split', topLeftCell='C4')
        self.assertNotEqual(pane_signature(self.before), pane_signature(self.after))

    def test_absent_panes_match(self):
        self.assertEqual(pane_signature(Workbook().active), pane_signature(Workbook().active))
