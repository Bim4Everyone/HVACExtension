# -*- coding: utf-8 -*-
"""Немодальный WPF-отчет с точными расчетными следами и навигацией Revit."""
import os
import re

import clr
clr.AddReference('PresentationFramework')
clr.AddReference('PresentationCore')
clr.AddReference('WindowsBase')
clr.AddReference('System.Data')

from System.Data import DataTable
from pyrevit import forms

from calculation_trace import number_text


COLUMNS = [
    'SectionNumber', 'ElementName', 'Length', 'Area', 'Flow', 'Velocity',
    'Coefficient', 'PressureDrop', 'TotalPressureDrop', 'ElementId'
]

TOTAL_FIELDS = {'Итого, Па': 'TotalPressureText',
                'Итого, Па + 15%': 'ReservedPressureText'}
LONG_DECIMAL = re.compile(r'(?<![A-Za-z0-9_.,])([0-9]+)([.,])([0-9]{4,})(?![0-9]|[.,][0-9])')


def _truncate_decimals(text):
    """Обрезает дробную часть при отображении следа расчёта."""
    def truncate(match):
        whole, separator, fraction = match.groups()
        number = float(whole + '.' + fraction)
        compact = format(number, '.15g').replace(',', '.')
        # Убираем хвост двоичного представления, если значение float то же.
        if compact[0].isdigit() and 'e' not in compact and float(compact) == number:
            whole, _, fraction = compact.partition('.')
        return whole + (separator + fraction[:3] if fraction else '')

    return LONG_DECIMAL.sub(truncate, text)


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
    headers = [''] + [_truncate_decimals(str(value)) for value in lookup['column_headers']]
    rows = []
    selected_row = lookup.get('selected_row')
    selected_column = lookup.get('selected_column')
    for row_index, row_header in enumerate(lookup['row_headers']):
        values = []
        for column_index, value in enumerate(lookup['rows'][row_index]):
            text = _truncate_decimals(str(value))
            if row_index == selected_row and column_index == selected_column:
                text = '▶[' + text + ']'
            values.append(text)
        rows.append([_truncate_decimals(str(row_header))] + values)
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
    lines.append('Формула: ' + str(item['formula']))
    lines.append('Подстановка: ' + str(item['substitution']))
    legend = item.get('legend') or []
    if legend:
        lines.append('Обозначения:')
        for entry in legend:
            lines.append('  {0} = {1} {2} — {3}'.format(
                entry['symbol'], number_text(entry['value']), entry['unit'],
                entry['description']).rstrip())
    if item.get('source'):
        lines.append('Источник: ' + str(item['source']))
    if item.get('branch'):
        lines.append('Ветвь: ' + str(item['branch']))


def _append_detail(lines, item):
    kind = item.get('kind', 'formula')
    if kind == 'lookup':
        _append_lookup(lines, item)
    elif kind == 'direct':
        _append_direct(lines, item)
    else:
        _append_formula(lines, item)


def element_detail_sections(element):
    """Возвращает заголовки и строки для отдельных блоков расшифровки."""
    values = element['values']
    source = element.get('coefficient_source')
    calculations = element.get('coefficient_calculations') or []
    formulas = element.get('formulas') or []
    inputs = [
        'Длина: {0} м'.format(number_text(values.get('length_m', '—'))),
        'Расход: {0} м³/ч'.format(number_text(values.get('flow_m3_h', '—')))
    ]
    if not any(item.get('title') == 'Скорость в живом сечении' for item in formulas):
        inputs.append('Скорость: {0} м/с'.format(number_text(values.get('velocity_m_s', '—'))))
    if source is None and not calculations:
        inputs.append('КМС: {0}'.format(number_text(values.get('coefficient', '—'))))
    if not any('давлен' in str(item.get('title', '')).lower() for item in formulas):
        inputs.append('Потери давления: {0} Па'.format(
            number_text(values.get('pressure_drop_pa', '—'))))
    sections = [('Исходные данные', [_truncate_decimals(line) for line in inputs], False)]
    if calculations:
        if source and source['source'] == 'parameter':
            title = 'Внутренний расчет КМС — справочно, НЕ источник используемого значения:'
        else:
            title = 'Расчет используемого КМС:'
        sections.append((title, [], False))
    for item in calculations + formulas:
        lines = []
        _append_detail(lines, item)
        lookup = item.get('kind') == 'lookup'
        body = lines[2:] if lookup else [_truncate_decimals(line) for line in lines[2:]]
        sections.append((lines[1], body, lookup))
    return sections


def format_element_details(element):
    """Формирует текстовую расшифровку из тех же блоков, что показывает окно."""
    lines = ['{0} — ID {1}'.format(element['values'].get('name', 'Элемент'),
                                  element['element_id'])]
    for title, body, _ in element_detail_sections(element):
        lines.extend(['', title] + body)
    return '\n'.join(lines)


def format_merged_summary(row, element_ids):
    if len(element_ids) < 2:
        return ''
    return _truncate_decimals(('Объединено воздуховодов: {0}\n'
                              'Общая длина: {1} м · Потери на элементах: {2} Па').format(
                len(element_ids),
                row[2], row[7]))


class AerodynamicsReportWindow(forms.WPFWindow):
    """Окно DataTable/DefaultView без привязки к произвольным Python-объектам."""

    def __init__(self, result, navigation=None):
        from System.Windows import RoutedEventHandler, Visibility
        from System.Windows.Documents import Hyperlink

        self._ready = False
        self.result = result
        self.navigation = navigation
        self.target_element_id = None
        self._current_ids = []
        self._current_row_index = None
        xaml_path = os.path.join(os.path.dirname(__file__), 'AerodynamicsReport.xaml')
        forms.WPFWindow.__init__(self, xaml_path)
        self.Title = 'Отчет о расчете аэродинамики системы ' + result.selected_system.name
        self.SystemHeading.Text = result.selected_system.name
        self.DensityText.Text = 'Плотность воздуха  {} кг/м³'.format(result.density_kg_m3)
        if result.element_errors:
            self.CalculationWarning.Text = (
                'Расчёт выполнен частично. Не рассчитано элементов: {}. '
                'Суммы потерь и итог с запасом учитывают только рассчитанные элементы.'
            ).format(len(result.element_errors))
            self.CalculationWarning.Visibility = Visibility.Visible
        self.ReportGrid.ItemsSource = self._create_table(result).DefaultView
        self.ReportGrid.SelectionChanged += self.ReportGrid_SelectionChanged
        self.ReportGrid.AddHandler(Hyperlink.ClickEvent, RoutedEventHandler(self.ElementId_Click))
        self.DetailsPanel.Expanded += self.DetailsPanel_ExpansionChanged
        self.DetailsPanel.Collapsed += self.DetailsPanel_ExpansionChanged
        self.ShowInRevitButton.Click += self.ShowInRevit_Click
        self.CloseButton.Click += self.CloseReport_Click
        self.ExportButton.Click += self.Export_Click
        self.ElementSelector.SelectionChanged += self.ElementSelector_SelectionChanged
        self._ready = True
        self._restore_view_state()

    def _create_table(self, result):
        from System import Array, String

        table = DataTable()
        table.Columns.Add('RowKey')
        table.Columns.Add('RowKind')
        for column in COLUMNS:
            table.Columns.Add(column)
        table.Columns.Add('ElementIds', clr.GetClrType(Array[String]))
        for index, row in enumerate(result.display_data):
            if len(row) > 8 and row[1] in TOTAL_FIELDS:
                getattr(self, TOTAL_FIELDS[row[1]]).Text = '{} Па'.format(row[8])
                continue
            data_row = table.NewRow()
            data_row['RowKey'] = str(index)
            data_row['RowKind'] = 'Section' if len(row) == 1 else 'Element'
            values = list(row) + [''] * (len(COLUMNS) - len(row))
            if len(row) > 9 and row[9] in result.element_errors:
                data_row['RowKind'] = 'Failed'
            for column_index, column in enumerate(COLUMNS):
                data_row[column] = str(values[column_index])
            element_ids = [str(item) for item in result.row_element_ids[index]]
            data_row['ElementId'] = ', '.join(element_ids)
            data_row['ElementIds'] = Array[String](element_ids)
            table.Rows.Add(data_row)
        return table

    def ReportGrid_SelectionChanged(self, sender, args):
        if not self._ready:
            return
        self._select_detail_row()

    def _selected_ids(self):
        selected = self.ReportGrid.SelectedItem
        if selected is None:
            self._current_row_index = None
            return []
        self._current_row_index = int(selected['RowKey'])
        if self._current_row_index >= len(self.result.row_element_ids):
            return []
        return list(self.result.row_element_ids[self._current_row_index])

    def _select_detail_row(self, preferred_element_id=None):
        self._current_ids = self._selected_ids()
        self.ShowInRevitButton.IsEnabled = False
        self.ElementSelector.Items.Clear()
        for element_id in self._current_ids:
            self.ElementSelector.Items.Add(str(element_id))
        self.DetailsPanel.IsEnabled = bool(self._current_ids)
        self._update_details_heading()
        if self._current_ids:
            self.ElementSelector.SelectedIndex = (self._current_ids.index(preferred_element_id)
                                                   if preferred_element_id in self._current_ids else 0)
        else:
            self._update_details()

    def _update_details_heading(self):
        if self.DetailsPanel.IsExpanded:
            self.DetailsHeading.Text = 'Вернуться к таблице'
        elif self._current_ids:
            self.DetailsHeading.Text = 'Открыть расчёт выбранной строки'
        else:
            self.DetailsHeading.Text = 'Расчёт элемента · выберите строку'

    def DetailsPanel_ExpansionChanged(self, sender, args):
        from System.Windows import GridLength, GridUnitType, Visibility

        expanded = self.DetailsPanel.IsExpanded
        table_visibility = Visibility.Collapsed if expanded else Visibility.Visible
        self.ReportHeader.Visibility = table_visibility
        self.ReportSummary.Visibility = table_visibility
        self.ReportGrid.Visibility = table_visibility
        fill = GridLength(1, GridUnitType.Star)
        self.ReportTableRow.Height = GridLength(0) if expanded else fill
        self.DetailsRow.Height = fill if expanded else GridLength.Auto
        self._update_details_heading()
        if expanded:
            self._update_details()
        elif self.ReportGrid.SelectedItem is not None:
            self.ReportGrid.ScrollIntoView(self.ReportGrid.SelectedItem)

    def ElementSelector_SelectionChanged(self, sender, args):
        if self._ready and self.ElementSelector.SelectedItem is not None:
            self._update_details()

    def _update_details(self):
        from System.Windows import Visibility

        selected = self.ElementSelector.SelectedItem
        element_id = int(str(selected)) if selected is not None else None
        element = self.result.trace.elements.get(element_id)
        self.ShowInRevitButton.IsEnabled = bool(element and element.get('revit_id') is not None)
        if not self.DetailsPanel.IsExpanded:
            return
        self.DetailBlocks.Children.Clear()
        self.DetailScroll.ScrollToTop()
        self.ElementTools.Visibility = Visibility.Visible if self._current_ids else Visibility.Collapsed
        self.ElementIdText.Text = str(selected) if selected is not None else ''
        multiple = len(self._current_ids) > 1
        self.ElementSelector.Visibility = Visibility.Visible if multiple else Visibility.Collapsed
        self.ElementIdText.Visibility = Visibility.Collapsed if multiple else Visibility.Visible
        if element is None:
            self.ElementHeading.Text = ('Расшифровка для этого элемента недоступна'
                                        if selected is not None else 'Выберите элемент в таблице')
            return
        self.ElementHeading.Text = element['values'].get('name', 'Элемент')
        if element_id in self.result.element_errors:
            self._add_detail_block('Не рассчитан', self.result.element_errors[element_id], False)
            return
        summary = format_merged_summary(
            self.result.display_data[self._current_row_index], self._current_ids)
        if summary:
            self._add_detail_block('Элементы в строке', summary, False)
        for title, lines, lookup in element_detail_sections(element):
            self._add_detail_block(title, '\n'.join(lines), lookup)

    def _add_detail_block(self, title, body, lookup):
        from System.Windows.Controls import TextBlock, TextBox

        heading = TextBlock()
        heading.Style = self.FindResource('DetailHeadingStyle')
        heading.Text = title
        self.DetailBlocks.Children.Add(heading)
        if body:
            text = TextBox()
            text.Style = self.FindResource('LookupBodyStyle' if lookup else 'DetailBodyStyle')
            text.Text = body
            self.DetailBlocks.Children.Add(text)

    def _save_view_state(self):
        selected = self.ElementSelector.SelectedItem
        self.result.report_view_state = {
            'row_index': self._current_row_index,
            'element_id': int(str(selected)) if selected is not None else None,
            'details_open': self.DetailsPanel.IsExpanded
        }

    def _restore_view_state(self):
        state = getattr(self.result, 'report_view_state', None)
        if not state:
            return
        row_index = state.get('row_index')
        if row_index is None or row_index < 0 or row_index >= len(self.result.display_data):
            return
        for item in self.ReportGrid.Items:
            if int(item['RowKey']) == row_index:
                self.ReportGrid.SelectedItem = item
                self._select_detail_row(state.get('element_id'))
                self.DetailsPanel.IsExpanded = bool(self._current_ids and state.get('details_open'))
                break

    def ShowInRevit_Click(self, sender, args):
        selected = self.ElementSelector.SelectedItem
        if self._ready and selected is not None:
            self._show_in_revit(int(str(selected)))

    def ElementId_Click(self, sender, args):
        from System.Windows.Documents import Hyperlink

        link = args.OriginalSource
        if not self._ready or not isinstance(link, Hyperlink) or link.CommandParameter is None:
            return
        self.ReportGrid.SelectedItem = link.CommandParameter
        self.ElementSelector.SelectedItem = link.Tag
        self._show_in_revit(int(str(link.Tag)))

    def _show_in_revit(self, element_id):
        element = self.result.trace.elements.get(element_id)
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

    def Export_Click(self, sender, args):
        import tempfile
        from Microsoft.Win32 import SaveFileDialog
        from System.IO import File, Path
        from System.Windows import MessageBox
        from report_excel import write_workbook

        dialog = SaveFileDialog()
        dialog.Title = 'Экспорт аэродинамического расчёта'
        dialog.Filter = 'Книга Excel (*.xlsx)|*.xlsx'
        dialog.DefaultExt = '.xlsx'
        invalid = set(str(char) for char in Path.GetInvalidFileNameChars())
        system_name = u''.join(u'_' if char in invalid else char
                               for char in self.result.selected_system.name)
        dialog.FileName = u'{}_Аэродинамический расчет.xlsx'.format(system_name)
        if not dialog.ShowDialog(self):
            return
        temporary = None
        try:
            handle, temporary = tempfile.mkstemp(suffix='.xlsx', dir=os.path.dirname(dialog.FileName))
            os.close(handle)
            write_workbook(temporary, self.result, element_detail_sections)
            if File.Exists(dialog.FileName):
                File.Replace(temporary, dialog.FileName, None)
            else:
                File.Move(temporary, dialog.FileName)
            temporary = None
        except Exception as error:
            MessageBox.Show(self, 'Не удалось сохранить книгу Excel. {}'.format(error),
                            'Экспорт в Excel')
        finally:
            if temporary and File.Exists(temporary):
                File.Delete(temporary)


def show_network_report(result, navigation=None, on_close=None):
    """Показывает немодальное окно и возвращает его для удержания сессии."""
    window = AerodynamicsReportWindow(result, navigation=navigation)
    if navigation is not None:
        navigation.attach(window, on_close=on_close)
    window.Show()
    return window
