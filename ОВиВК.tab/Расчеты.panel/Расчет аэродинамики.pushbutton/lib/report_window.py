# -*- coding: utf-8 -*-
"""Немодальный WPF-отчет с точными расчетными следами и навигацией Revit."""
import os

import clr
clr.AddReference('PresentationFramework')
clr.AddReference('PresentationCore')
clr.AddReference('WindowsBase')
clr.AddReference('System.Data')

from System.Data import DataTable
from System.Windows import Visibility
from pyrevit import forms

from calculation_trace import number_text


COLUMNS = [
    'SectionNumber', 'ElementName', 'Length', 'Area', 'Flow', 'Velocity',
    'Coefficient', 'PressureDrop', 'TotalPressureDrop', 'ElementId'
]

SOURCE_LABELS = {
    'parameter': 'Заданный параметр элемента',
    'calculated': 'Расчет текущего запуска (внутренний КМС)',
    'fallback': 'Значение по умолчанию текущего алгоритма',
    'not_applicable': 'Не применяется'
}


def _append_direct(lines, item):
    label = str(item['title'])
    if item.get('source'):
        label += ' — ' + str(item['source'])
    unit = item.get('result_unit') or ''
    value = str(item.get('result')) + ((' ' + unit) if unit else '')
    details = []
    if item.get('detail'):
        details.append(str(item['detail']))
    if item.get('branch'):
        details.append('Случай: ' + str(item['branch']))
    if details:
        value += ' — ' + ' — '.join(details)
    lines.extend(['', '{0}: {1}'.format(label, value)])


def format_lookup_table(lookup):
    """Возвращает выровненную таблицу и отмечает фактически выбранную ячейку."""
    headers = [''] + [str(value) for value in lookup['column_headers']]
    rows = []
    selected_row = lookup.get('selected_row')
    selected_column = lookup.get('selected_column')
    for row_index, row_header in enumerate(lookup['row_headers']):
        values = []
        for column_index, value in enumerate(lookup['rows'][row_index]):
            text = str(value)
            if row_index == selected_row and column_index == selected_column:
                text = '▶[' + text + ']'
            values.append(text)
        rows.append([str(row_header)] + values)
    matrix = [headers] + rows
    widths = [max(len(str(row[column])) for row in matrix)
              for column in range(len(headers))]
    lines = []
    for row_index, row in enumerate(matrix):
        lines.append(' | '.join(str(value).ljust(widths[column])
                                for column, value in enumerate(row)).rstrip())
        if row_index == 0:
            lines.append('-+-'.join('-' * width for width in widths))
    return lines


def _append_lookup(lines, item):
    title = str(item['title'])
    if item.get('source'):
        title += ' — ' + str(item['source'])
    lines.extend(['', title])
    lines.extend(format_lookup_table(item['lookup']))


def _append_formula(lines, item):
    lines.extend(['', str(item['title'])])
    if item.get('source'):
        lines.append('Источник: ' + str(item['source']))
    if item.get('branch'):
        lines.append('Ветвь: ' + str(item['branch']))
    lines.append('Формула: ' + str(item['formula']))
    lines.append('Подстановка: ' + str(item['substitution']))
    legend = item.get('legend') or []
    if legend:
        lines.append('Обозначения:')
        for entry in legend:
            lines.append('  {0} = {1} {2} — {3}'.format(
                entry['symbol'], number_text(entry['value']), entry['unit'],
                entry['description']).rstrip())


def _append_detail(lines, item):
    kind = item.get('kind', 'formula')
    if kind == 'lookup':
        _append_lookup(lines, item)
    elif kind == 'direct':
        _append_direct(lines, item)
    else:
        _append_formula(lines, item)


def format_element_details(element):
    """Формирует копируемый текст из точных значений одного исходного элемента."""
    values = element['values']
    source = element.get('coefficient_source')
    calculations = element.get('coefficient_calculations') or []
    formulas = element.get('formulas') or []
    lines = [
        '{0} — ID {1}'.format(values.get('name', 'Элемент'), element['element_id']),
        'Секция Revit: {0}'.format(values.get('section_number', '—')),
        'Длина: {0} м'.format(number_text(values.get('length_m', '—'))),
        'Площадь: {0} м²'.format(number_text(values.get('area_m2', '—'))),
        'Расход: {0} м³/ч'.format(number_text(values.get('flow_m3_h', '—')))
    ]
    if not any(item.get('title') == 'Скорость в живом сечении' for item in formulas):
        lines.append('Скорость: {0} м/с'.format(number_text(values.get('velocity_m_s', '—'))))
    if source is None and not calculations:
        lines.append('КМС: {0}'.format(number_text(values.get('coefficient', '—'))))
    if not any('давлен' in str(item.get('title', '')).lower() for item in formulas):
        lines.append('Потери давления: {0} Па'.format(
            number_text(values.get('pressure_drop_pa', '—'))))
    if source:
        source_label = SOURCE_LABELS.get(source['source'], source['source'])
        if source['source'] == 'calculated' and calculations:
            lines.extend(['', 'Источник используемого КМС: ' + source_label])
            if source.get('detail'):
                lines.append(str(source['detail']))
        else:
            _append_direct(lines, {
                'title': 'КМС', 'source': source_label,
                'result': source['value'], 'detail': source.get('detail', '')
            })
    if calculations:
        lines.append('')
        if source and source['source'] == 'parameter':
            lines.append('Внутренний расчет КМС — справочно, НЕ источник используемого значения:')
        else:
            lines.append('Расчет используемого КМС:')
        for item in calculations:
            _append_detail(lines, item)
    for item in formulas:
        _append_detail(lines, item)
    return '\n'.join(lines)


def format_merged_summary(row, element_ids):
    if len(element_ids) < 2:
        return ''
    return ('Объединенная строка воздуховодов. ID: {0}\n'
            'Суммарная длина: {1} м; суммарные собственные потери: {2} Па\n'
            'Выберите исходный ID, чтобы увидеть его собственные точные значения.').format(
                ', '.join(str(value) for value in element_ids),
                number_text(row[2]), number_text(row[7]))


class AerodynamicsReportWindow(forms.WPFWindow):
    """Окно DataTable/DefaultView без привязки к произвольным Python-объектам."""

    def __init__(self, result, navigation=None):
        self._ready = False
        self.result = result
        self.navigation = navigation
        self.target_element_id = None
        self._current_ids = []
        self._current_row_index = None
        xaml_path = os.path.join(os.path.dirname(__file__), 'AerodynamicsReport.xaml')
        forms.WPFWindow.__init__(self, xaml_path)
        self.Title = 'Отчет о расчете аэродинамики системы ' + result.selected_system.name
        self.SystemHeading.Text = self.Title
        self.DensityText.Text = 'Плотность воздушной среды: {} кг/м3'.format(result.density_kg_m3)
        self.ReportGrid.ItemsSource = self._create_table(result).DefaultView
        self.ReportGrid.SelectionChanged += self.ReportGrid_SelectionChanged
        self.ShowCalculationButton.Click += self.ShowCalculation_Click
        self.ShowInRevitButton.Click += self.ShowInRevit_Click
        self.CloseButton.Click += self.CloseReport_Click
        self.ElementSelector.SelectionChanged += self.ElementSelector_SelectionChanged
        self._ready = True
        self._restore_view_state()

    def _create_table(self, result):
        table = DataTable()
        table.Columns.Add('RowKey')
        table.Columns.Add('RowKind')
        for column in COLUMNS:
            table.Columns.Add(column)
        for index, row in enumerate(result.display_data):
            ids = result.row_element_ids[index] if index < len(result.row_element_ids) else []
            data_row = table.NewRow()
            data_row['RowKey'] = str(index)
            data_row['RowKind'] = 'Element' if ids else ('Total' if len(row) > 1 else 'Section')
            values = list(row) + [''] * (len(COLUMNS) - len(row))
            for column_index, column in enumerate(COLUMNS):
                if column == 'ElementId' and ids:
                    data_row[column] = ', '.join(str(value) for value in ids)
                else:
                    data_row[column] = str(values[column_index])
            table.Rows.Add(data_row)
        return table

    def ReportGrid_SelectionChanged(self, sender, args):
        if not self._ready:
            return
        ids = self._selected_ids()
        self.ShowCalculationButton.IsEnabled = bool(ids)
        self.ShowInRevitButton.IsEnabled = False
        self.DetailsPanel.Visibility = Visibility.Collapsed
        self._current_ids = []
        self.ElementSelector.Items.Clear()
        self.DetailsText.Text = ''

    def _selected_ids(self):
        selected = self.ReportGrid.SelectedItem
        if selected is None:
            self._current_row_index = None
            return []
        self._current_row_index = int(selected['RowKey'])
        if self._current_row_index >= len(self.result.row_element_ids):
            return []
        return list(self.result.row_element_ids[self._current_row_index])

    def ShowCalculation_Click(self, sender, args):
        if self._ready:
            self._show_details()

    def _show_details(self, preferred_element_id=None):
        self._current_ids = self._selected_ids()
        if not self._current_ids:
            return
        self.ElementSelector.Items.Clear()
        for element_id in self._current_ids:
            self.ElementSelector.Items.Add(str(element_id))
        selected_index = (self._current_ids.index(preferred_element_id)
                          if preferred_element_id in self._current_ids else 0)
        self.ElementSelector.SelectedIndex = selected_index
        self.DetailsPanel.Visibility = Visibility.Visible
        self.ShowInRevitButton.IsEnabled = True
        self._update_details()

    def ElementSelector_SelectionChanged(self, sender, args):
        if self._ready and self.DetailsPanel.Visibility == Visibility.Visible:
            self._update_details()

    def _update_details(self):
        selected = self.ElementSelector.SelectedItem
        if selected is None or self._current_row_index is None:
            return
        element_id = int(str(selected))
        element = self.result.trace.elements.get(element_id)
        if element is None:
            return
        summary = format_merged_summary(
            self.result.report_data[self._current_row_index], self._current_ids)
        details = format_element_details(element)
        self.DetailsText.Text = (summary + '\n\n' + details) if summary else details

    def _save_view_state(self):
        selected = self.ElementSelector.SelectedItem
        self.result.report_view_state = {
            'row_index': self._current_row_index,
            'element_id': int(str(selected)) if selected is not None else None,
            'details_open': self.DetailsPanel.Visibility == Visibility.Visible
        }

    def _restore_view_state(self):
        state = getattr(self.result, 'report_view_state', None)
        if not state:
            return
        row_index = state.get('row_index')
        if row_index is None or row_index < 0 or row_index >= len(self.result.display_data):
            return
        self.ReportGrid.SelectedIndex = row_index
        if state.get('details_open'):
            self._show_details(state.get('element_id'))

    def ShowInRevit_Click(self, sender, args):
        if not self._ready:
            return
        selected = self.ElementSelector.SelectedItem
        if selected is None:
            return
        element = self.result.trace.elements.get(int(str(selected)))
        if element is None or element.get('revit_id') is None:
            return
        self._save_view_state()
        self.target_element_id = element['revit_id']
        if self.navigation is not None:
            self.navigation.request(self.target_element_id)

    def CloseReport_Click(self, sender, args):
        if self._ready:
            self._save_view_state()
            self.Close()


def show_network_report(result, navigation=None, on_close=None):
    """Показывает немодальное окно и возвращает его для удержания сессии."""
    window = AerodynamicsReportWindow(result, navigation=navigation)
    if navigation is not None:
        navigation.attach(window, on_close=on_close)
    window.Show()
    return window
