# -*- coding: utf-8 -*-
"""Проверки сериализации и изоляции состояния без загрузки Revit API."""
import ast
import io
import json
import pathlib
import sys
import tempfile
import types
import unittest
from unittest import mock

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'lib'))
from calculation_inputs import CalculationInputPreparer

SOURCE = ROOT / 'lib' / 'SystemSnapshot.py'
tree = ast.parse(SOURCE.read_text(encoding='utf-8'))
helpers = ast.Module(body=[node for node in tree.body
                          if isinstance(node, ast.FunctionDef)
                          and node.name in ('write_json', 'fresh_calculation')], type_ignores=[])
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

    def test_each_snapshot_gets_a_fresh_calculation(self):
        class Calculation(object):
            def __init__(self, *args):
                api = types.SimpleNamespace(system=None, system_is_supply=None,
                                            critical_path_numbers=[])
                self.inputs = CalculationInputPreparer(api)

        module = types.SimpleNamespace(AerodynamicsCalculation=Calculation)
        ns = dict.fromkeys(('doc', 'uidoc', 'view'))
        with mock.patch.dict(sys.modules, {'calculation': module}):
            first = scope['fresh_calculation'](ns)
            first.inputs.element_names['new'] = 'system 1'
            second = scope['fresh_calculation'](ns)
        self.assertIsNot(first, second)
        self.assertEqual(second.inputs.element_names, {})
        self.assertNotIn('element_names', CalculationInputPreparer.__dict__)
        self.assertNotIn('cross_tee_params', CalculationInputPreparer.__dict__)
        self.assertNotIn('tap_crosses_filtered', CalculationInputPreparer.__dict__)


if __name__ == '__main__':
    unittest.main()
