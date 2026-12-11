# -*- coding: utf-8 -*-
"""Перестановки одинаковой сети проверяются реальными методами расчёта."""
import ast
import itertools
import math
from pathlib import Path
from types import SimpleNamespace as Obj
import unittest

SOURCE = Path(__file__).resolve().parents[1] / 'lib' / 'CrossTeeCalculator.py'
base = next(n for n in ast.parse(SOURCE.with_name('CalculatorClassLib.py').read_text(encoding='utf-8-sig')).body
            if isinstance(n, ast.ClassDef) and n.name == 'AerodinamicCoefficientCalculator')
base.bases = []
base.body = [n for n in base.body if
             (isinstance(n, ast.FunctionDef) and n.name in ('find_input_output_connector', 'remember_element_name'))
             or (isinstance(n, ast.Assign) and isinstance(n.value, ast.Constant) and isinstance(n.value.value, str))]
cls = next(n for n in ast.parse(SOURCE.read_text(encoding='utf-8-sig')).body
           if isinstance(n, ast.ClassDef) and n.name == 'CrossTeeCoefficientCalculator')
cls.bases = [ast.Name(id=base.name, ctx=ast.Load())]
cls.body = [n for n in cls.body if isinstance(n, ast.FunctionDef)
            and n.name in ('get_tee_coefficient', '__calculate_coefficient')]
ns = {'math': math, 'FlowDirectionType': Obj(In='In', Out='Out'),
      'DuctSystemType': Obj(SupplyAir='SupplyAir'),
      'BuiltInCategory': Obj(OST_DuctTerminal=1, OST_DuctCurves=2),
      'CalculatorClassLib': Obj(MulticonElementCharacteristic=lambda *args: args)}
exec(compile(ast.fix_missing_locations(ast.Module(body=[base, cls], type_ignores=[])), str(SOURCE), 'exec'), ns)
Calculator = ns[cls.name]


class ConnectorOrderTests(unittest.TestCase):
    def run_case(self, specs, supply, order, path_side=None, y_tee=False):
        items = [Obj(connector_element=Obj(Id=i, Origin=Obj(X=i, Y=0, Z=0)),
                     flow=q, direction=d, area=a, connected_element=Obj(Id=i),
                     radius=None, width=a, height=1)
                 for i, q, d, a in specs]
        calc = Calculator()
        calc.system_is_supply = supply
        calc.system = Obj(SystemType='SupplyAir' if supply else 'ExhaustAir',
                          GetSectionByNumber=lambda n: Obj(GetElementIds=lambda: [1, path_side]))
        calc.critical_path_numbers = [1] if path_side else []
        calc.cross_tee_params = {}
        calc.element_names = {}
        calc.get_connector_data_instances = lambda e: [items[i] for i in order]
        calc.is_rectangular = lambda c: True
        calc._CrossTeeCoefficientCalculator__get_angle_between_connectors = (
            lambda e, b, c: 180 if c.connector_element.Id == 2 and not y_tee else 90)
        element = Obj(Id=42, Category=Obj(IsId=lambda category: False))
        coefficient = calc.get_tee_coefficient(element)
        return coefficient, calc.element_names[42], calc.cross_tee_params[42]

    def assert_permutations(self, specs, supply, **kwargs):
        outcomes = [self.run_case(specs, supply, order, **kwargs)
                    for order in itertools.permutations(range(3))]
        self.assertTrue(all(result == outcomes[0] for result in outcomes))
        return outcomes[0]

    def test_closed_equal_area_supply_and_exhaust(self):
        for supply, expected in ((True, 1.3), (False, 1.1)):
            result = self.assert_permutations([(1, 100, 'In', .04), (2, 100, 'Out', .04),
                                               (3, 0, 'Out', .04)], supply)
            self.assertAlmostEqual(result[0], expected)

    def test_closed_unequal_area_keeps_system_convention(self):
        result = self.assert_permutations([(1, 100, 'Out', .075), (2, 0, 'Out', .075),
                                           (3, 100, 'In', .06)], True)
        self.assertIn('разделение', result[1])

    def test_equal_flow_outside_path(self):
        result = self.assert_permutations([(1, 2000, 'Out', .08), (2, 1000, 'In', .08),
                                           (3, 1000, 'In', .04)], False)
        self.assertIn('на проход', result[1])

    def test_path_overrides_larger_flow_or_area(self):
        result = self.assert_permutations([(1, 2000, 'In', .08), (2, 1200, 'Out', .08),
                                           (3, 800, 'Out', .04)], True, path_side=3)
        self.assertIn('нагнетание ответвление', result[1])

    def test_y_tee_does_not_use_body_as_branch(self):
        result = self.assert_permutations([(1, 2000, 'In', .08), (2, 1200, 'Out', .08),
                                           (3, 800, 'Out', .04)], True, y_tee=True)
        # MulticonElementCharacteristic: Lo, Lc, Lp, fo, fc, fp, name.
        lo, lc, lp = result[2][:3]
        self.assertEqual(lo + lp, lc)
        self.assertLess(lo, lc)

    def test_equal_duct_flows_have_distinct_repeatable_ends(self):
        items = [Obj(flow=100, connector_element=Obj(Id=i, Origin=Obj(X=i, Y=0, Z=0)))
                 for i in (1, 2)]
        for order in itertools.permutations(items):
            calc = Calculator()
            calc.system = Obj(SystemType='SupplyAir')
            calc.get_connector_data_instances = lambda e: list(order)
            element = Obj(Category=Obj(IsId=lambda category: category == 2))
            inlet, outlet = calc.find_input_output_connector(element)
            self.assertEqual((inlet.connector_element.Id, outlet.connector_element.Id), (1, 2))


if __name__ == '__main__':
    unittest.main()
