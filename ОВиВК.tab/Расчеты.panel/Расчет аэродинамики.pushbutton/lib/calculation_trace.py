# -*- coding: utf-8 -*-
"""Необязательный структурированный след расчета для интерактивного отчета."""
from collections import OrderedDict


class CalculationTrace(object):
    """Сохраняет фактические ветви и точные значения по числовым ElementId."""

    def __init__(self):
        self.elements = OrderedDict()
        self.current_element_id = None

    def start_element(self, element_id, revit_id=None):
        element_id = int(element_id)
        self.current_element_id = element_id
        if element_id not in self.elements:
            self.elements[element_id] = {
                'element_id': element_id,
                'revit_id': revit_id,
                'values': {},
                'coefficient_source': None,
                'coefficient_calculations': [],
                'formulas': []
            }
        elif revit_id is not None:
            self.elements[element_id]['revit_id'] = revit_id
        return self.elements[element_id]

    def set_values(self, **values):
        element = self.elements.get(self.current_element_id)
        if element is not None:
            element['values'].update(values)

    def set_coefficient_source(self, source, value, detail=''):
        element = self.elements.get(self.current_element_id)
        if element is not None:
            element['coefficient_source'] = {
                'source': source,
                'value': value,
                'detail': detail
            }

    def record_coefficient(self, title, formula, substitution, legend, result,
                           source='Собственная формула расчета', branch='',
                           function_name=None, kind='formula', lookup=None, detail=''):
        element = self.elements.get(self.current_element_id)
        if element is not None:
            item = {
                'title': title,
                'formula': formula,
                'substitution': substitution,
                'legend': legend,
                'result': result,
                'source': source,
                'branch': branch,
                'function_name': function_name,
                'kind': kind,
                'detail': detail
            }
            if lookup is not None:
                item['lookup'] = lookup
            element['coefficient_calculations'].append(item)

    def record_lookup(self, title, lookup, result, source, branch=''):
        self.record_coefficient(title, '', '', [], result, source=source,
                                branch=branch, kind='lookup', lookup=lookup)

    def record_coefficient_value(self, title, value, source='', detail='', branch=''):
        self.record_coefficient(title, '', '', [], value, source=source,
                                branch=branch, kind='direct', detail=detail)

    def record(self, title, formula, substitution, legend, result,
               source='', branch='', result_unit='', kind='formula', detail=''):
        element = self.elements.get(self.current_element_id)
        if element is not None:
            element['formulas'].append({
                'title': title,
                'formula': formula,
                'substitution': substitution,
                'legend': legend,
                'result': result,
                'source': source,
                'branch': branch,
                'result_unit': result_unit,
                'kind': kind,
                'detail': detail
            })

    def record_value(self, title, value, result_unit='', source='', detail=''):
        self.record(title, '', '', [], value, source=source,
                    result_unit=result_unit, kind='direct', detail=detail)


def number_text(value):
    """Возвращает точное десятичное представление без округления отчета."""
    if isinstance(value, float):
        return format(value, '.17g')
    return str(value)


def legend_item(symbol, value, unit, description):
    return {
        'symbol': symbol,
        'value': value,
        'unit': unit,
        'description': description
    }


def record_formula(trace, title, formula, substitution, legend, result,
                   source='Собственная формула расчета', branch=''):
    if trace is not None:
        trace.record_coefficient(title, formula, substitution, legend, result,
                                 source=source, branch=branch)
