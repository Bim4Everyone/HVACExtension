# -*- coding: utf-8 -*-
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'lib'))
import report


class PrecisionTests(unittest.TestCase):
    def row(self, name, flow, loss, length=1.0, area=0.1, coefficient=0.123456789):
        return [0, name, length, area, flow, flow / (3600 * area),
                coefficient, loss, 0, '123']

    def test_losses_and_totals_are_aggregated_at_full_precision(self):
        rows = [self.row('Отвод', 1000.987654, 0.00491),
                self.row('Тройник', 1000.987654, 0.00492)]
        prepared = report.prepare_data_to_demonstration(rows)
        self.assertEqual(prepared[1][7], 0.00491)
        self.assertEqual(prepared[2][7], 0.00492)
        self.assertEqual(prepared[-2][8], 0.00491 + 0.00492)
        self.assertEqual(prepared[-1][8], (0.00491 + 0.00492) * 1.15)
        self.assertEqual(prepared[1][4], 1000.987654)
        self.assertEqual(prepared[1][6], 0.123456789)

    def test_display_formatting_does_not_change_precise_report(self):
        prepared = report.prepare_data_to_demonstration([
            self.row('Отвод', 1000.987654, 0.00491, length=1.2367)])
        displayed = report.format_report(prepared)
        self.assertEqual(displayed[1][2], 1.24)
        self.assertEqual(displayed[1][4], 1000)
        self.assertEqual(displayed[1][6], '0.12')
        self.assertEqual(displayed[1][7], 0.005)
        self.assertEqual(displayed[-2][8], '0.0')
        self.assertEqual(prepared[1][2], 1.2367)
        self.assertEqual(prepared[1][4], 1000.987654)
        self.assertEqual(prepared[1][6], 0.123456789)
        self.assertEqual(prepared[1][7], 0.00491)

    def test_duct_grouping_sums_full_precision_length_and_loss(self):
        rows = [self.row('Воздуховод', 1000.123456, 0.00491, length=0.0041),
                self.row('Воздуховод', 1000.123456, 0.00492, length=0.0052)]
        prepared = report.prepare_data_to_demonstration(rows)
        duct_rows = [row for row in prepared if len(row) > 1 and row[1] == 'Воздуховод']
        self.assertEqual(len(duct_rows), 1)
        self.assertEqual(duct_rows[0][2], 0.0041 + 0.0052)
        self.assertEqual(duct_rows[0][7], 0.00491 + 0.00492)
        self.assertEqual(prepared[-2][8], 0.00491 + 0.00492)

    def test_flow_groups_use_first_representative_integer(self):
        prepared = report.prepare_data_to_demonstration([
            self.row('Отвод', 100.9, 0.00491),
            self.row('Тройник', 105.9, 0.00492),
            self.row('Отвод', 106.0, 0.00493)])
        element_rows = [row for row in prepared if len(row) > 9 and row[0] != '']
        self.assertEqual([row[0] for row in element_rows], [1, 1, 2])
        self.assertEqual([row[4] for row in element_rows], [100.9, 105.9, 106.0])
        self.assertEqual([row[7] for row in element_rows], [0.00491, 0.00492, 0.00493])

    def test_duct_grouping_uses_rounded_area_without_rounding_raw_values(self):
        prepared = report.prepare_data_to_demonstration([
            self.row('Воздуховод', 1000.123456, 0.00491, area=0.1),
            self.row('Воздуховод', 1000.123456, 0.00492, area=0.100000001)])
        ducts = [row for row in prepared if len(row) > 1 and row[1] == 'Воздуховод']
        self.assertEqual(len(ducts), 1)
        self.assertEqual(ducts[0][3], 0.1)
        self.assertEqual(ducts[0][4], 1000.123456)
        self.assertEqual(ducts[0][7], 0.00491 + 0.00492)
        self.assertEqual(ducts[0][8], 0.00491 + 0.00492)
        self.assertEqual(prepared[-2][8], 0.00491 + 0.00492)


if __name__ == '__main__':
    unittest.main()
