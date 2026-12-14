# -*- coding: utf-8 -*-
"""Выбор формулы тройника при несовпадении направления и типа системы."""
from pathlib import Path
import sys
import types
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'lib'))
from calculation_inputs import CalculationInputPreparer
import formulas


class TeeDirectionTests(unittest.TestCase):
    def calculate(self, body_direction, system_supply, path_branch=False, rectangular=True):
        def connector(identifier, flow, direction):
            return types.SimpleNamespace(flow=flow, area=0.5, direction=direction,
                                         connector_element=types.SimpleNamespace(Id=identifier,
                                             Origin=types.SimpleNamespace(X=identifier, Y=0, Z=0)))
        side_direction = 'Out' if body_direction == 'In' else 'In'
        body = connector(1, 2000, body_direction)
        straight = connector(2, 1200, side_direction)
        branch = connector(3, 800, side_direction)
        chosen = branch if path_branch else straight
        api = types.SimpleNamespace(
            system=None, system_is_supply=None, critical_path_numbers=[],
            flow_directions=types.SimpleNamespace(In='In', Out='Out'),
            duct_system_types=types.SimpleNamespace(SupplyAir='SupplyAir'),
            categories=types.SimpleNamespace(OST_DuctTerminal=1, OST_DuctCurves=2))
        calc = CalculationInputPreparer(api)
        calc.system_is_supply = system_supply
        calc.get_connector_data_instances = lambda element: [body, straight, branch]
        calc.find_input_output_connector = lambda element: (
            (body, chosen) if body_direction == 'In' else (chosen, body))
        calc.is_rectangular = lambda connector: rectangular
        calc._get_angle_between_connectors = (
            lambda element, first, second: 180 if second is straight else 90)
        calc.remember_element_name = lambda *args: None
        calc.calculate_coefficient = lambda name, *args: name
        return calc.get_tee_coefficient(types.SimpleNamespace(Id=1))

    def test_exhaust_system_with_local_split(self):
        self.assertEqual(self.calculate('In', False), calc_name('TEE_SUPPLY_PASS_NAME'))
        self.assertEqual(self.calculate('In', False, path_branch=True),
                         calc_name('TEE_SUPPLY_BRANCH_RECT_NAME'))

    def test_supply_system_with_local_merge(self):
        self.assertEqual(self.calculate('Out', True), calc_name('TEE_EXHAUST_PASS_RECT_NAME'))
        self.assertEqual(self.calculate('Out', True, path_branch=True, rectangular=False),
                         calc_name('TEE_EXHAUST_BRANCH_ROUND_NAME'))

    def test_matching_system_direction(self):
        self.assertEqual(self.calculate('In', True), calc_name('TEE_SUPPLY_PASS_NAME'))
        self.assertEqual(self.calculate('Out', False), calc_name('TEE_EXHAUST_PASS_RECT_NAME'))

    def test_supply_cross_branch_keeps_exhaust_equation_anomaly(self):
        def connector(identifier, flow):
            return types.SimpleNamespace(
                flow=flow, area=0.5, direction='In' if identifier == 1 else 'Out',
                connector_element=types.SimpleNamespace(
                    Id=identifier, Origin=types.SimpleNamespace(X=identifier, Y=0, Z=0)))
        body, straight, branch_1, branch_2 = [connector(i, flow) for i, flow in [
            (1, 2000), (2, 1200), (3, 500), (4, 300)]]
        api = types.SimpleNamespace(system=None, system_is_supply=True,
                                    critical_path_numbers=[])
        calc = CalculationInputPreparer(api)
        calc.get_connector_data_instances = lambda element: [body, straight, branch_1, branch_2]
        calc.find_input_output_connector = lambda element: (body, branch_1)
        calc.is_rectangular = lambda connector: True
        calc._get_angle_between_connectors = (
            lambda element, first, second: 180 if second is straight else 90)
        calc.remember_element_name = lambda *args: None
        calc.calculate_coefficient = lambda name, *args: name
        result = calc.get_cross_coefficient(types.SimpleNamespace(Id=99))
        self.assertEqual(result, calc_name('CROSS_EXHAUST_BRANCH_RECT_NAME'))


def calc_name(name):
    return getattr(formulas, name)


if __name__ == '__main__':
    unittest.main()
