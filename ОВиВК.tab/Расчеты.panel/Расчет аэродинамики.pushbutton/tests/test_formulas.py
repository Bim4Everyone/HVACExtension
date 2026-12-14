# -*- coding: utf-8 -*-
import math
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'lib'))
import formulas


class FormulaEquivalenceTests(unittest.TestCase):
    def setUp(self):
        self.fp = 0.8
        self.fo = 0.3
        self.lo = 0.25

    def test_supply_equations(self):
        fp, fo, lo = self.fp, self.fo, self.lo
        expected_pass = (0.45 * (fp / (1 - lo)) ** 2
                         + (0.6 - 1.7 * fp) * (fp / (1 - lo))
                         - (0.25 - 0.9 * fp ** 2) + 0.19 * ((1 - lo) / fp))
        self.assertEqual(formulas.supply_pass_coefficient(fp, lo), expected_pass)
        self.assertEqual(formulas.supply_round_branch_coefficient(fo, lo),
                         (fo / lo) ** 2 - 0.58 * (fo / lo) + 0.54 + 0.025 * (lo / fo))
        self.assertEqual(formulas.supply_rectangular_branch_coefficient(fo, lo),
                         (fo / lo) ** 2 - 0.42 * (fo / lo) + 0.81 - 0.06 * (lo / fo))
        self.assertEqual(formulas.supply_separation_coefficient(fo, lo),
                         1 + 0.3 * ((lo / fo) ** 2))

    def test_exhaust_pass_equations(self):
        fp, fo, lo = self.fp, self.fo, self.lo
        fn_sqrt = math.sqrt(fp)
        expected_round = (((1 - fn_sqrt) + 0.5 * lo + 0.05)
                          * ((1.7 + (1 / (2 * fo) - 1) * lo - math.sqrt((fp + fo) * lo))
                             * ((fp / (1 - lo)) ** 2)))
        expected_rect = (((1 - fn_sqrt) + 0.5 * lo + 0.05)
                         * (1.5 + (1 / (2 * fo) - 1) * lo - math.sqrt((fp + fo) * lo))
                         * ((fp / (1 - lo)) ** 2))
        self.assertEqual(formulas.exhaust_round_pass_coefficient(fp, fo, lo), expected_round)
        self.assertEqual(formulas.exhaust_rectangular_pass_coefficient(fp, fo, lo), expected_rect)

    def test_exhaust_branch_equations_and_negative_coefficients(self):
        fp, fo, lo = self.fp, self.fo, self.lo
        expected_round = ((-0.7 - 6.05 * (1 - fp) ** 3) * (fo / lo) ** 2
                          + (1.32 + 3.23 * (1 - fp) ** 2) * (fo / lo)
                          + (0.5 + 0.42 * fp) - 0.167 * (lo / fo))
        expected_rect = ((fo / lo) ** 2) * (
            4.1 * ((fp / fo) ** 1.25) * (lo ** 1.5)
            * ((fp + fo) ** ((0.3 / lo) * math.sqrt(fo / fp) - 2)) - 0.5 * (fp / fo))
        self.assertEqual(formulas.exhaust_round_branch_coefficient(fp, fo, lo), expected_round)
        self.assertEqual(formulas.exhaust_rectangular_branch_coefficient(fp, fo, lo), expected_rect)
        self.assertEqual(formulas.side_hole_coefficient(0.1, 0.3), -0.8)
        self.assertEqual(formulas.side_hole_coefficient(0.1, 0.5), -6.6)

    def test_exhaust_merger_branches(self):
        for fo, lo, factor in [(0.3, 0.5, 1), (0.5, 0.3, 0.9 * (1 - 0.3)),
                               (0.5, 0.5, 0.55)]:
            base = 1 + (1 / fo) ** 2 + 3 * (1 / fo) ** 2 * (lo ** 2 - lo)
            self.assertEqual(formulas.exhaust_merger_coefficient(fo, lo), factor * base)

    def test_elbow_and_transition_elbow_equations(self):
        width, height, rounding, angle = 400.0, 200.0, 150.0, 90.0
        expected = ((0.25 * (width / height) ** 0.25)
                    * (1.07 * math.exp(2 / (2 * (rounding + width / 2) / width + 1)) - 1) ** 2)
        self.assertEqual(formulas.rectangular_elbow_coefficient(width, height, angle), expected)
        self.assertEqual(formulas.rectangular_elbow_coefficient(width, height, 45), expected * 0.708)
        self.assertEqual(formulas.round_elbow_coefficient(90), 0.33)
        self.assertEqual(formulas.round_elbow_coefficient(45), 0.18)
        self.assertEqual(formulas.supply_transition_elbow_coefficient(0.04, 0.08), 1.7 * 0.5 ** 2)
        self.assertEqual(formulas.exhaust_transition_elbow_coefficient(0.04, 0.08), 0.4 + 0.7 * 0.5 ** 2)

    def test_transition_tables_and_full_precision_pressure(self):
        self.assertEqual(formulas.confuser_coefficient(0.1, 20), 0.34)
        self.assertEqual(formulas.confuser_coefficient(0.2, 30), 0.15)
        self.assertEqual(formulas.diffuser_coefficient(0.2, 16, True), 0.19)
        self.assertEqual(formulas.diffuser_coefficient(0.25, 24, False), 0.35)
        coefficient = 0.123456789123
        density = 1.20456789123
        flow = 1000.123456789
        area = 0.08123456789
        velocity = formulas.velocity_m_s(flow, area)
        self.assertEqual(velocity, flow / (3600 * area))
        self.assertEqual(formulas.pressure_loss_pa(coefficient, density, velocity),
                         coefficient * density * velocity ** 2 / 2)


if __name__ == '__main__':
    unittest.main()
