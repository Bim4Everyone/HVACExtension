# -*- coding: utf-8 -*-
from pathlib import Path
import sys
import types
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'lib'))


def install_wpf_stubs():
    if 'clr' not in sys.modules:
        clr = types.ModuleType('clr')
        clr.AddReference = lambda name: None
        sys.modules['clr'] = clr
    if 'System.Data' not in sys.modules:
        system = sys.modules.setdefault('System', types.ModuleType('System'))
        data = types.ModuleType('System.Data')
        data.DataTable = type('DataTable', (object,), {})
        windows = types.ModuleType('System.Windows')
        windows.Visibility = type('Visibility', (object,), {
            'Collapsed': 1, 'Visible': 0
        })
        system.Data = data
        system.Windows = windows
        sys.modules['System.Data'] = data
        sys.modules['System.Windows'] = windows
    if 'pyrevit' not in sys.modules:
        pyrevit = types.ModuleType('pyrevit')
        forms = types.ModuleType('pyrevit.forms')
        forms.WPFWindow = type('WPFWindow', (object,), {})
        pyrevit.forms = forms
        sys.modules['pyrevit'] = pyrevit
        sys.modules['pyrevit.forms'] = forms


install_wpf_stubs()
import formulas
import report_window
from calculation_trace import CalculationTrace


class DetailPresentationTests(unittest.TestCase):
    def setUp(self):
        self.trace = CalculationTrace()
        self.trace.start_element(123)
        self.trace.set_values(
            name='Элемент', section_number=1, length_m=1.0, area_m2=0.2,
            flow_m3_h=1000.0, velocity_m_s=1.4, coefficient=0.3,
            pressure_drop_pa=2.0)
        self.trace.set_coefficient_source('calculated', 0.3)

    def details(self):
        return report_window.format_element_details(self.trace.elements[123])

    def test_formula_precedes_substitution_and_variables(self):
        formulas.call_with_trace(
            formulas.supply_rectangular_branch_coefficient, (0.5, 0.25), self.trace)
        text = self.details()
        self.assertLess(text.index('Формула:'), text.index('Подстановка:'))
        self.assertLess(text.index('Подстановка:'), text.index('Обозначения:'))
        self.assertIn('Fo/Fc', text)
        self.assertIn('Lo/Lc', text)
        self.assertIn('-0.06*(Lo/Lc)/(Fo/Fc)', text)
        self.assertNotIn('Расчетный случай КМС', text)

    def test_lookup_is_matrix_with_only_actual_cell_marked(self):
        cases = [
            (formulas.round_elbow_coefficient, (85.0,), 0, 0, '▶[0.18]', 2),
            (formulas.round_elbow_coefficient, (90.0,), 1, 0, '▶[0.33]', 2),
            (formulas.confuser_coefficient, (0.1, 20.0), 0, 1, '▶[0.34]', 3),
            (formulas.diffuser_coefficient, (0.25, 24.0, False), 1, 1, '▶[0.35]', 4),
            (formulas.side_hole_coefficient, (0.1, 0.3), 0, 2, '▶[-0.8]', 4)
        ]
        for function, args, row, column, marker, row_count in cases:
            with self.subTest(function=function.__name__, args=args):
                self.setUp()
                result = formulas.call_with_trace(function, args, self.trace)
                item = self.trace.elements[123]['coefficient_calculations'][0]
                self.assertEqual(item['kind'], 'lookup')
                self.assertEqual(item['result'], result)
                self.assertEqual(item['lookup']['selected_row'], row)
                self.assertEqual(item['lookup']['selected_column'], column)
                self.assertEqual(len(item['lookup']['rows']), row_count)
                text = self.details()
                self.assertIn(marker, text)
                self.assertEqual(text.count('▶['), 1)
                self.assertNotIn('Формула:', text)
                self.assertNotIn('Подстановка:', text)
                self.assertNotIn('Обозначения:', text)
                self.assertNotIn('Параметры выбора:', text)
                self.assertNotIn('Источник:', text)
                lines = []
                report_window._append_lookup(lines, item)
                title = item['title'] + ' — ' + item['source']
                self.assertEqual(lines, ['', title] +
                                 report_window.format_lookup_table(item['lookup']))

    def test_lookup_without_cell_is_direct_fallback_value(self):
        result = formulas.call_with_trace(
            formulas.confuser_coefficient, (0.1, 200.0), self.trace)
        item = self.trace.elements[123]['coefficient_calculations'][0]
        self.assertEqual(result, 0)
        self.assertEqual(item['kind'], 'direct')
        self.assertNotIn('lookup', item)
        text = self.details()
        self.assertIn('КМС конфузора — Значение по умолчанию текущего алгоритма: 0', text)
        direct_lines = [line for line in text.splitlines()
                        if line.startswith('КМС конфузора —')]
        self.assertEqual(len(direct_lines), 1)
        self.assertIn('Табличная ячейка не выбрана', direct_lines[0])
        self.assertNotIn('▶[', text)

    def test_direct_parameter_and_api_values_are_single_labelled_lines(self):
        self.trace.set_coefficient_source('parameter', 0.42, 'Общий параметр КМС')
        self.trace.record_value(
            'Потери давления воздуховода', 12.5, result_unit='Па',
            source='Revit MEPSection.GetPressureDrop, преобразовано в Па')
        text = self.details()
        self.assertIn('КМС — Заданный параметр элемента: 0.42', text)
        self.assertIn('Потери давления воздуховода — Revit MEPSection.GetPressureDrop, '
                      'преобразовано в Па: 12.5 Па', text)
        coefficient_lines = [line for line in text.splitlines()
                             if line.startswith('КМС —')]
        self.assertEqual(coefficient_lines, [
            'КМС — Заданный параметр элемента: 0.42 — Общий параметр КМС'])
        self.assertNotIn('Формула:', text)
        self.assertNotIn('Подстановка:', text)
        self.assertNotIn('Обозначения:', text)
        self.assertNotIn('КМС: 0.42', text)
        self.assertNotIn('Потери давления: 2.0 Па', text)

    def test_untraced_lookups_skip_presentation_and_keep_fallbacks(self):
        original_lookup_data = formulas._lookup_data

        def unexpected_lookup(*args):
            raise AssertionError('Lookup presentation built without a trace')

        formulas._lookup_data = unexpected_lookup
        try:
            self.assertEqual(formulas.round_elbow_coefficient(85.0), 0.18)
            self.assertEqual(formulas.confuser_coefficient(0.1, 20.0), 0.34)
            self.assertEqual(formulas.confuser_coefficient(0.1, float('nan')), 0)
            self.assertEqual(formulas.diffuser_coefficient(0.2, 16.0, True), 0.19)
            self.assertEqual(formulas.diffuser_coefficient(0.2, float('nan'), True), 0)
            self.assertEqual(formulas.side_hole_coefficient(0.1, 0.3), -0.8)
            self.assertIsNone(formulas.side_hole_coefficient(0.1, float('nan')))
        finally:
            formulas._lookup_data = original_lookup_data

    def test_parameter_override_remains_visible_beside_illustrative_formula(self):
        self.trace.set_coefficient_source('parameter', 0.42)
        formulas.call_with_trace(
            formulas.supply_round_branch_coefficient, (0.5, 0.25), self.trace)
        text = self.details()
        self.assertEqual(text.count('КМС — Заданный параметр элемента: 0.42'), 1)
        self.assertIn('Внутренний расчет КМС — справочно, НЕ источник используемого значения:', text)
        self.assertIn('Формула:', text)


if __name__ == '__main__':
    unittest.main()
