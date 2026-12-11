# -*- coding: utf-8 -*-
"""Выбор формулы тройника при несовпадении направления и типа системы."""
import ast
import pathlib
import types
import unittest


SOURCE = pathlib.Path(__file__).resolve().parents[1] / 'lib' / 'CrossTeeCalculator.py'
tree = ast.parse(SOURCE.read_text(encoding='utf-8-sig'))
cls = next(n for n in tree.body if isinstance(n, ast.ClassDef)
           and n.name == 'CrossTeeCoefficientCalculator')
cls.bases = []
cls.body = [n for n in cls.body if isinstance(n, ast.FunctionDef)
            and n.name == 'get_tee_coefficient']
scope = {'FlowDirectionType': types.SimpleNamespace(In='In', Out='Out'),
         'CalculatorClassLib': types.SimpleNamespace(
             MulticonElementCharacteristic=lambda *args: args)}
exec(compile(ast.Module(body=[cls], type_ignores=[]), str(SOURCE), 'exec'), scope)
Calculator = scope['CrossTeeCoefficientCalculator']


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
        calc = Calculator()
        # Уникальные маркеры позволяют проверить выбор именно нужной формулы.
        for name in ['TEE_SUPPLY_PASS_NAME', 'TEE_SUPPLY_BRANCH_RECT_NAME',
                     'TEE_SUPPLY_BRANCH_ROUND_NAME', 'TEE_EXHAUST_PASS_RECT_NAME',
                     'TEE_EXHAUST_PASS_ROUND_NAME', 'TEE_EXHAUST_BRANCH_RECT_NAME',
                     'TEE_EXHAUST_BRANCH_ROUND_NAME']:
            setattr(calc, name, name)
        calc.system_is_supply = system_supply
        calc.cross_tee_params = {}
        calc.get_connector_data_instances = lambda element: [body, straight, branch]
        calc.find_input_output_connector = lambda element: (
            (body, chosen) if body_direction == 'In' else (chosen, body))
        calc.is_rectangular = lambda connector: rectangular
        calc._CrossTeeCoefficientCalculator__get_angle_between_connectors = (
            lambda element, first, second: 180 if second is straight else 90)
        calc.remember_element_name = lambda *args: None
        calc._CrossTeeCoefficientCalculator__calculate_coefficient = lambda name, *args: name
        return calc.get_tee_coefficient(types.SimpleNamespace(Id=1))

    def test_exhaust_system_with_local_split(self):
        self.assertEqual(self.calculate('In', False), 'TEE_SUPPLY_PASS_NAME')
        self.assertEqual(self.calculate('In', False, path_branch=True),
                         'TEE_SUPPLY_BRANCH_RECT_NAME')

    def test_supply_system_with_local_merge(self):
        self.assertEqual(self.calculate('Out', True), 'TEE_EXHAUST_PASS_RECT_NAME')
        self.assertEqual(self.calculate('Out', True, path_branch=True, rectangular=False),
                         'TEE_EXHAUST_BRANCH_ROUND_NAME')

    def test_matching_system_direction(self):
        self.assertEqual(self.calculate('In', True), 'TEE_SUPPLY_PASS_NAME')
        self.assertEqual(self.calculate('Out', False), 'TEE_EXHAUST_PASS_RECT_NAME')


if __name__ == '__main__':
    unittest.main()
