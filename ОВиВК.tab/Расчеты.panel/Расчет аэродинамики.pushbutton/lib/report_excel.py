# -*- coding: utf-8 -*-
"""Экспорт отчёта в XLSX средствами стандартной библиотеки IronPython."""
import math
import re
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile


MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CONTENT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
INVALID_XML = re.compile(u'[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]')

REPORT_HEADERS = (
    'Участок', 'Элемент', 'Длина, м', 'Площадь, м²', 'Расход, м³/ч',
    'Скорость, м/с', 'КМС', 'На элементе, Па', 'Нарастающим итогом, Па', 'ID элемента'
)
DETAIL_HEADERS = ('Участок', 'ID элемента', 'Элемент', 'Шаг расчёта', 'Детализация')

STYLES = '''<styleSheet xmlns="{0}">
  <fonts count="4">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
    <font><color rgb="FF991B1B"/><sz val="11"/><name val="Calibri"/></font>
    <font><sz val="10"/><name val="Consolas"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">
      <alignment vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyAlignment="1">
      <alignment vertical="center" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyAlignment="1">
      <alignment vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyAlignment="1">
      <alignment vertical="top" wrapText="1"/>
    </xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>'''.format(MAIN_NS)


def _number(value):
    """Записывает подготовленное число отчёта как число Excel."""
    candidate = value if isinstance(value, (int, float)) else _unicode(value).replace(',', '.')
    try:
        numeric = float(candidate)
    except (TypeError, ValueError):
        return value
    return value if math.isnan(numeric) or math.isinf(numeric) else numeric


def _report_rows(result, detail_sections):
    summary = [('', 'Система', result.selected_system.name),
               ('', 'Плотность воздуха, кг/м³', result.density_kg_m3),
               ('', 'Потери по диктующему пути, Па', round(result.total_pa, 2)),
               ('', 'С запасом 15%, Па', round(result.total_with_reserve_pa, 2))]
    if result.element_errors:
        summary.append(('', 'Не рассчитано элементов: {}. Итоги включают рассчитанные элементы.'
                        .format(len(result.element_errors))))

    table = []
    details = []
    exported_ids = set()
    for row, ids in zip(result.display_data, result.row_element_ids):
        if len(row) == 1:
            table.append((('', row[0]), 1))
            continue
        if not ids:
            continue  # Итоги показаны над таблицей.
        failed = ids[0] in result.element_errors
        table.append((tuple(_number(value) if index != 1 else value
                            for index, value in enumerate(row[:9]))
                      + (', '.join(str(item) for item in ids),), 2 if failed else 0))
        for element_id in ids:
            exported_ids.add(element_id)
            element = result.trace.elements.get(element_id)
            name = element['values'].get('name', row[1]) if element else row[1]
            key = (_number(row[0]) if row[0] else 'Вне диктующего пути', str(element_id), name)
            _append_details(details, key, element, result.element_errors.get(element_id), detail_sections)
    for element_id, element in result.trace.elements.items():
        if element_id not in exported_ids and (element['coefficient_calculations'] or element['formulas']):
            name = (element['values'].get('name')
                    or result.inputs.element_names.get(element['revit_id']) or 'Элемент')
            key = ('Вне диктующего пути', str(element_id), name)
            _append_details(details, key, element, None, detail_sections)
    return summary, table, details


def _append_details(details, key, element, error, detail_sections):
    if error:
        details.append((key + ('Не рассчитан', error), 2))
    elif element:
        for title, lines, lookup in detail_sections(element):
            details.append((key + (title, u'\n'.join(_unicode(line) for line in lines)), 3 if lookup else 0))
    else:
        details.append((key + ('Детализация недоступна', ''), 0))


def _unicode(value):
    return value.decode('utf-8', 'replace') if isinstance(value, bytes) else u'{}'.format(value)


def _worksheet(headers, widths, rows, summary=(), filtered=False):
    sheet = ET.Element('worksheet', {'xmlns': MAIN_NS})
    header_row = len(summary) + 1
    view = ET.SubElement(ET.SubElement(sheet, 'sheetViews'), 'sheetView', {'workbookViewId': '0'})
    ET.SubElement(view, 'pane', {'ySplit': str(header_row), 'topLeftCell': 'A{}'.format(header_row + 1),
                                 'activePane': 'bottomLeft', 'state': 'frozen'})
    columns = ET.SubElement(sheet, 'cols')
    for index, width in enumerate(widths, 1):
        ET.SubElement(columns, 'col', {'min': str(index), 'max': str(index),
                                      'width': str(width), 'customWidth': '1'})
    data = ET.SubElement(sheet, 'sheetData')
    content = [(row, 0) for row in summary] + [(headers, 1)] + rows
    for row_index, (values, style) in enumerate(content, 1):
        height = 30 if row_index == header_row else 16
        texts = [_unicode(value) for value in values]
        for value, width in zip(texts, widths):
            lines = sum(max(1, int(math.ceil(len(line) / max(1.0, width - 3.0))))
                        for line in value.split(u'\n'))
            height = min(409, max(height, 15 * lines + 3))
        row = ET.SubElement(data, 'row', {'r': str(row_index), 'ht': str(height), 'customHeight': '1'})
        for index, (value, text) in enumerate(zip(values, texts)):
            address = '{}{}'.format(chr(ord('A') + index), row_index)
            cell_style = 0 if style == 3 and index != len(headers) - 1 else style
            cell = ET.SubElement(row, 'c', {'r': address, 's': str(cell_style)})
            if isinstance(value, (int, float)):
                ET.SubElement(cell, 'v').text = repr(value).replace(',', '.')
            else:
                cell.set('t', 'inlineStr')
                ET.SubElement(ET.SubElement(cell, 'is'), 't', {'xml:space': 'preserve'}).text = (
                    INVALID_XML.sub(u'', text)[:32767])
    if filtered:
        reference = 'A{0}:{1}{2}'.format(header_row, chr(ord('A') + len(headers) - 1), len(content))
        ET.SubElement(sheet, 'autoFilter', {'ref': reference})
    return sheet


def _relationships(items):
    root = ET.Element('Relationships', {'xmlns': PKG_REL_NS})
    for key, kind, target in items:
        ET.SubElement(root, 'Relationship', {'Id': key, 'Type': DOC_REL_NS + '/' + kind,
                                             'Target': target})
    return root


def write_workbook(path, result, detail_sections):
    """Записывает книгу с двумя листами и сохранённым следом расчёта."""
    summary, table, details = _report_rows(result, detail_sections)
    workbook = ET.Element('workbook', {'xmlns': MAIN_NS, 'xmlns:r': DOC_REL_NS})
    ET.SubElement(ET.SubElement(workbook, 'bookViews'), 'workbookView')
    sheets = ET.SubElement(workbook, 'sheets')
    content = ET.Element('Types', {'xmlns': CONTENT_NS})
    ET.SubElement(content, 'Default', Extension='rels',
                  ContentType='application/vnd.openxmlformats-package.relationships+xml')
    ET.SubElement(content, 'Default', Extension='xml', ContentType='application/xml')
    parts = {'xl/workbook.xml': 'sheet.main', 'xl/styles.xml': 'styles'}
    relationships = [('rId3', 'styles', 'styles.xml')]
    with ZipFile(path, 'w', ZIP_DEFLATED) as archive:
        for index, (name, sheet) in enumerate((
                (u'Отчёт', _worksheet(REPORT_HEADERS, (12, 46, 12, 14, 14, 15, 11, 17, 22, 32),
                                      table, summary)),
                (u'Детализация', _worksheet(DETAIL_HEADERS, (11, 16, 34, 39, 105),
                                            details, filtered=True))), 1):
            target = 'worksheets/sheet{}.xml'.format(index)
            key = 'rId{}'.format(index)
            ET.SubElement(sheets, 'sheet', {'name': name, 'sheetId': str(index), 'r:id': key})
            relationships.append((key, 'worksheet', target))
            parts['xl/' + target] = 'worksheet'
            archive.writestr('xl/' + target, ET.tostring(sheet, 'utf-8'))
        for part, kind in parts.items():
            ET.SubElement(content, 'Override', PartName='/' + part,
                          ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.'
                                      + kind + '+xml')
        archive.writestr('[Content_Types].xml', ET.tostring(content, 'utf-8'))
        archive.writestr('_rels/.rels', ET.tostring(
            _relationships([('rId1', 'officeDocument', 'xl/workbook.xml')]), 'utf-8'))
        archive.writestr('xl/_rels/workbook.xml.rels', ET.tostring(_relationships(relationships), 'utf-8'))
        archive.writestr('xl/workbook.xml', ET.tostring(workbook, 'utf-8'))
        archive.writestr('xl/styles.xml', STYLES.encode('utf-8'))
