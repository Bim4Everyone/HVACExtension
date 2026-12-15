# -*- coding: utf-8 -*-
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'lib'))
import formulas
import report
from calculation_trace import CalculationTrace, number_text


class FormulaTraceTests(unittest.TestCase):
    def setUp(self):
        self.trace = CalculationTrace()
        self.trace.start_element(123)

    def calculations(self):
        return self.trace.elements[123]['coefficient_calculations']

    def test_tee_trace_keeps_selected_case_and_original_inputs(self):
        args = (formulas.TEE_SUPPLY_PASS_NAME, 250.123456789123,
                750.987654321987, 1001.11111111111,
                0.08123456789, 0.03123456789, 0.10123456789)
        expected = formulas.calculate_tee_coefficient(*args)
        result = formulas.call_with_trace(formulas.calculate_tee_coefficient, args, self.trace)
        self.assertEqual(result, expected)
        self.assertEqual(len(self.calculations()), 1)
        equation = self.calculations()[0]
        self.assertEqual(equation['branch'], formulas.TEE_SUPPLY_PASS_NAME)
        self.assertEqual(equation['result'], expected)
        self.assertEqual(equation['legend'][0]['value'], args[1])
        self.assertIn('0.45*a²', equation['formula'])
        self.assertIn('Fp/Fc = ', equation['substitution'])
        self.assertIn(number_text(result), equation['substitution'])
        self.assertTrue(all(set(('symbol', 'value', 'unit', 'description')) <= set(item)
                            for item in equation['legend']))

    def test_lookup_and_angle_branches_are_explicit(self):
        side_result = formulas.call_with_trace(
            formulas.side_hole_coefficient, (0.1, 0.3), self.trace)
        elbow_result = formulas.call_with_trace(
            formulas.rectangular_elbow_coefficient, (400.0, 200.0, 45.0, 150.0), self.trace)
        self.assertEqual(side_result, -0.8)
        self.assertIn('Fo/F ≤ 0.1', self.calculations()[0]['branch'])
        self.assertIn('Lo/L ≤ 0.3', self.calculations()[0]['branch'])
        self.assertIn('0.708', self.calculations()[1]['branch'])
        self.assertEqual(self.calculations()[1]['result'], elbow_result)

    def test_disabled_trace_keeps_return_value_and_records_nothing(self):
        result = formulas.call_with_trace(formulas.round_elbow_coefficient, (90.0,), None)
        self.assertEqual(result, 0.33)
        self.assertEqual(self.calculations(), [])


class ReportElementIdTests(unittest.TestCase):
    def row(self, name, flow, loss, element_id):
        return [0, name, 1.0, 0.1, flow, 1.0, 0.2, loss, 0, element_id]

    def test_merging_and_service_rows_preserve_native_id_association(self):
        rows = [self.row('Воздуховод', 1000.1, 0.1, 101),
                self.row('Воздуховод', 1000.2, 0.2, 102),
                self.row('Отвод', 2000.0, 0.3, 103)]
        row_ids = []
        prepared = report.prepare_data_to_demonstration(
            rows, element_ids=[101, 102, 103], row_element_ids=row_ids)
        self.assertEqual(row_ids, [[], [101, 102], [], [103], [], []])
        self.assertEqual(prepared[1][2], 2.0)
        self.assertAlmostEqual(prepared[1][7], 0.3)
        self.assertEqual(prepared[1][9], '101,102')
        self.assertEqual(prepared[3][9], 103)
        displayed = report.format_report(prepared)
        self.assertEqual(len(displayed), len(row_ids))
        self.assertEqual(row_ids[1], [101, 102])

    def test_merging_preserves_snapshot_string_ids(self):
        rows = [self.row('Воздуховод', 1000.1, 0.1, '101'),
                self.row('Воздуховод', 1000.2, 0.2, '102')]
        prepared = report.prepare_data_to_demonstration(rows)
        self.assertEqual(prepared[1][9], '101,102')

    def test_failed_rows_keep_path_neighbors_and_do_not_change_totals(self):
        rows = [self.row('Отвод', 1000, 2.0, 102),
                self.row('Переход', 1001, 3.0, 104)]
        row_ids = []
        report.prepare_data_to_demonstration(rows, [102, 104], row_ids)
        displayed = report.format_report(rows)
        totals = displayed[-2:]

        report.place_failed_rows(displayed, row_ids, [101, 102, 103, 104, 105],
                                 {101: 'Первый', 103: 'Средний', 105: 'Последний'})

        self.assertEqual(row_ids, [[], [101], [102], [103], [104], [105], [], []])
        self.assertEqual(displayed[3][1], 'Средний · Не рассчитан')
        self.assertEqual(displayed[3][7:9], ['—', '—'])
        self.assertEqual(displayed[4][8], '5.0')
        self.assertEqual(displayed[-2:], totals)


if __name__ == '__main__':
    unittest.main()
