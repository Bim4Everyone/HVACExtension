# -*- coding: utf-8 -*-
"""Проверки сериализации и изоляции состояния без загрузки Revit API."""
import ast
import io
import json
import pathlib
import tempfile
import unittest


SOURCE = pathlib.Path(__file__).resolve().parents[1] / 'lib' / 'SystemSnapshot.py'
tree = ast.parse(SOURCE.read_text(encoding='utf-8'))
helpers = ast.Module(body=[node for node in tree.body
                          if isinstance(node, ast.FunctionDef)
                          and node.name in ('write_json', 'fresh_calculators')], type_ignores=[])
scope = {'io': io, 'json': json}
exec(compile(helpers, str(SOURCE), 'exec'), scope)


class SnapshotTests(unittest.TestCase):
    def test_json_unicode_and_invalid_numbers(self):
        with tempfile.TemporaryDirectory() as folder:
            path = pathlib.Path(folder) / 'snapshot.json'
            scope['write_json'](str(path), {'name': 'Приток', 'value': 1.25})
            self.assertEqual(json.loads(path.read_text(encoding='utf-8')),
                             {'name': 'Приток', 'value': 1.25})
            with self.assertRaises(ValueError):
                scope['write_json'](str(path), {'value': float('nan')})
            self.assertEqual(json.loads(path.read_text(encoding='utf-8'))['value'], 1.25)

    def test_calculators_do_not_share_inherited_caches(self):
        class Calculator(object):
            element_names = {'stale': 'old system'}
            filtered = [42]

            def __init__(self, *args):
                pass

        class Child(Calculator):
            flows = {'stale': 10}

        class Module(object):
            AerodinamicCoefficientCalculator = Calculator
            CrossTeeCoefficientCalculator = Child
            TransitionElbowCoefficientCalculator = Child

        ns = dict.fromkeys(('doc', 'uidoc', 'view'))
        ns.update(dict.fromkeys(('CalculatorClassLib', 'CrossTeeCalculator',
                                 'TransitionElbowCalculator'), Module))
        ns['EditorReport'] = object
        scope['fresh_calculators'](ns)
        ns['cross_tee_calculator'].element_names['new'] = 'system 1'
        self.assertEqual(ns['transition_elbow_calculator'].element_names, {})
        scope['fresh_calculators'](ns)
        self.assertEqual(ns['cross_tee_calculator'].element_names, {})
        self.assertEqual(ns['cross_tee_calculator'].flows, {})
        self.assertEqual(Calculator.element_names, {'stale': 'old system'})


if __name__ == '__main__':
    unittest.main()
