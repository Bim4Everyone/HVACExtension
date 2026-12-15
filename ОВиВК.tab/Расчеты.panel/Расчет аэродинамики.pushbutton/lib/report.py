# -*- coding: utf-8 -*-
"""Группировка, суммирование и форматирование отчета по диктующему пути.

Модуль работает с уже рассчитанными строками элементов: группирует их по
расходу, объединяет однотипные участки воздуховодов, накапливает потери
давления и подготавливает значения к выводу. Расходы указываются в м3/ч,
длины — в м, площади — в м2, скорости — в м/с, потери давления — в Па.
"""
from collections import OrderedDict


# Запас добавляется только к итоговой строке отчета, а не к потерям каждого
# элемента: поэлементные значения и нарастающий итог остаются расчетными.
RESERVE_FACTOR = 1.15
# Допуск группировки выражен в тех же единицах, что и расход в строке — м3/ч.
FLOW_GROUP_TOLERANCE_M3_H = 5


def prepare_data_to_demonstration(data, element_ids=None, row_element_ids=None):
    """Группирует строки диктующего пути и формирует итоги отчета.

    Исходная строка элемента содержит десять позиций: номер участка, имя,
    длину в м, площадь в м2, расход в м3/ч, скорость в м/с, КМС, потери
    элемента в Па, суммарные потери в Па и идентификатор элемента. Функция
    изменяет исходные строки и сам список ``data``, а не создает независимую
    копию расчетных данных.

    Сначала элементы сортируются по целой части расхода. Элементы объединяются
    в один номер участка, если их расход отличается от расхода-представителя
    группы не более чем на 5 м3/ч. Представителем остается первый расход,
    создавший группу; порядок групп сохраняется за счет ``OrderedDict``.

    До объединения воздуховодов для каждой строки вычисляется нарастающая
    сумма потерь в Па. Затем соседние по смыслу воздуховоды одного участка и
    с одинаковой после округления до 0.001 м2 площадью объединяются: длины и
    собственные потери суммируются, суммарные потери берутся максимальными,
    идентификаторы перечисляются через запятую. В конце добавляются заголовки
    участков, итоговые потери и отдельная строка с запасом 15 %.

    Args:
        data (list): Изменяемый список строк расчета. Вспомогательные строки
            длиной не более четырех элементов при сортировке помещаются в конец;
            строки элементов должны содержать описанные выше десять позиций.

    Returns:
        list: Тот же объект ``data`` с перенумерованными участками, заголовками,
        объединенными воздуховодами, нарастающими потерями и итогами в Па.
    """
    def is_element_row(row):
        """Проверяет, содержит ли строка расход и поля элемента отчета.

        Args:
            row (list): Проверяемая строка исходного списка.

        Returns:
            bool: ``True`` для списка минимум из пяти позиций; именно такие
            строки участвуют в сортировке и группировке по расходу.
        """
        return isinstance(row, list) and len(row) > 4

    ids_by_row = {}
    if element_ids is not None:
        if row_element_ids is None or len(element_ids) != len(data):
            raise ValueError('element_ids and row_element_ids must match report rows')
        for row, element_id in zip(data, element_ids):
            if is_element_row(row):
                ids_by_row[id(row)] = [element_id]

    # Бесконечный ключ не требует выдумывать расход для служебной строки и
    # после числовых ключей переносит такие строки в конец сортировки.
    data.sort(key=lambda row: int(row[4]) if is_element_row(row) else float('inf'))
    flow_groups = OrderedDict()
    for row in data:
        if is_element_row(row):
            flow = int(row[4])
            for representative_flow, rows in flow_groups.items():
                if abs(representative_flow - flow) <= FLOW_GROUP_TOLERANCE_M3_H:
                    rows.append(row)
                    break
            else:
                # Новый представитель фиксируется один раз. Сравнение с ним,
                # а не с последней строкой исключает цепное расширение группы.
                flow_groups[flow] = [row]

    data[:] = []
    for section_number, rows in enumerate(flow_groups.values(), 1):
        for row in rows:
            row[0] = section_number
            data.append(row)

    total_loss = 0.0
    for row in data:
        total_loss += float(row[7])
        row[8] = total_loss

    result = [['Участок №1']]
    merged_ducts = {}
    previous_section = None
    for row in data:
        section_number = row[0]
        if previous_section is not None and section_number != previous_section:
            result.append(['Участок №' + str(section_number)])
        previous_section = section_number

        if len(row) > 1 and 'Воздуховод' in row[1]:
            # Округление площади задает ключ только для отображения: исходная
            # площадь первой строки не пересчитывается и не заменяется средней.
            key = (section_number, round(float(row[3]), 3))
            base_row = merged_ducts.get(key)
            if base_row is not None:
                base_row[2] = float(base_row[2]) + float(row[2])
                base_row[7] = float(base_row[7]) + float(row[7])
                # Нарастающий итог уже посчитан до объединения. Максимум
                # соответствует концу объединяемой последовательности и не
                # прибавляет потери воздуховодов вторично.
                base_row[8] = max(float(base_row[8]), float(row[8]))
                base_row[9] = str(base_row[9]) + ',' + str(row[9])
                if ids_by_row:
                    ids_by_row[id(base_row)].extend(ids_by_row[id(row)])
                continue
            merged_ducts[key] = row
        result.append(row)

    # Полный итог вычислен по исходным элементам, поэтому объединение строк
    # меняет представление отчета, но не сумму потерь на диктующем пути.
    result.append([''] + ['Итого, Па'] + [''] * 6 + [total_loss] + [''])
    result.append([''] + ['Итого, Па + 15%'] + [''] * 6 + [total_loss * RESERVE_FACTOR] + [''])
    data[:] = result
    if row_element_ids is not None:
        row_element_ids[:] = [list(ids_by_row.get(id(row), [])) for row in result]
    return data


def place_failed_rows(rows, row_element_ids, path_element_ids, failed_names):
    """Вставляет пропуски рядом с соседями по пути в уже сгруппированной таблице."""
    positions = {element_id: index for index, ids in enumerate(row_element_ids)
                 for element_id in ids}
    totals_start = len(rows) - 2
    last_path_position = next((positions[item] for item in reversed(path_element_ids)
                               if item in positions), totals_start - 1)
    insertion_index = last_path_position + 1
    section = rows[last_path_position][0] if positions else ''
    pending = dict(failed_names)
    insertions = {}
    # Идём с конца, чтобы поставить пропуск перед ближайшей следующей строкой
    # по пути, даже если его расход неизвестен.
    for element_id in reversed(path_element_ids):
        if element_id in positions:
            insertion_index = positions[element_id]
            section = rows[insertion_index][0]
        elif element_id in pending:
            insertions.setdefault(insertion_index, []).append((element_id, pending.pop(element_id), section))
    # Для ошибок вне диктующего пути позиции среди его элементов нет.
    end_insertions = insertions.setdefault(totals_start, [])
    end_insertions[:0] = [(item, pending[item], '') for item in sorted(pending, reverse=True)]
    for index in sorted(insertions, reverse=True):
        for element_id, name, section in insertions[index]:
            rows.insert(index, [section, '{} · Не рассчитан'.format(name)] + ['—'] * 7 + [element_id])
            row_element_ids.insert(index, [element_id])


def _round_float(value, digits=3):
    """Округляет только значения типа ``float`` для показа в отчете.

    Args:
        value: Число или другое значение ячейки отчета.
        digits (int): Количество знаков после запятой; по умолчанию 3.

    Returns:
        Округленное число ``float`` либо исходное значение без преобразования.
        Целые числа, строки и служебные обозначения специально не затрагиваются.
    """
    if isinstance(value, float):
        return round(value, digits)
    return value


def _format_length(value):
    """Округляет длину до двух знаков после запятой.

    Args:
        value: Длина в м либо нечисловое обозначение длины.

    Returns:
        Для ``float`` — число ``float``, округленное до 0.01 м; для остальных
        типов — исходное значение. Обратное преобразование в ``float`` нужно
        для сохранения числового типа ячейки, а не для вывода нулей в конце.
    """
    if isinstance(value, float):
        return float('{:.2f}'.format(value))
    return value


def _format_coefficient(value):
    """Преобразует КМС в компактное текстовое представление.

    Args:
        value: Безразмерный КМС или уже подготовленное обозначение ячейки.

    Returns:
        str: Целое значение без десятичной части, нецелое — с округлением до
        двух знаков. Нечисловое значение преобразуется обычным ``str`` без
        численного округления.
    """
    if isinstance(value, (int, float)):
        return str(int(value)) if value == int(value) else str(round(value, 2))
    return str(value)


def format_report(data):
    """Форматирует копии строк отчета, не изменяя исходные списки строк.

    Для обычных элементов длина приводится к 0.01 м; площадь, скорость и
    собственные потери округляются до трех знаков; числовой расход переводится
    в целое число м3/ч; КМС форматируется отдельно; суммарные потери выводятся
    строкой с округлением до 0.001 Па. Строки общего итога и итога с запасом
    содержат давление с округлением до 0.01 Па.

    Args:
        data (list): Строки, подготовленные
            :func:`prepare_data_to_demonstration`, включая заголовки участков
            и две итоговые строки.

    Returns:
        list: Новый список, содержащий копию каждой строки. Заголовки и
        короткие служебные строки копируются без численного форматирования.
    """
    formatted = []
    for source_row in data:
        # Копия не дает преобразования давления в строку повлиять на данные,
        # которые могут использоваться повторно или проверяться как числа.
        row = list(source_row)
        if len(row) > 8 and row[1] in ['Итого, Па', 'Итого, Па + 15%']:
            row[8] = str(round(float(row[8]), 2))
        elif len(row) > 9:
            row[2] = _format_length(row[2])
            row[3] = _round_float(row[3])
            row[4] = int(row[4]) if isinstance(row[4], (int, float)) else row[4]
            row[5] = _round_float(row[5])
            row[6] = _format_coefficient(row[6])
            row[7] = _round_float(row[7])
            row[8] = str(round(float(row[8]), 3))
        formatted.append(row)
    return formatted


def show_network_report(result, navigation=None, on_close=None):
    """Показывает немодальный WPF-отчет и возвращает его окно."""
    from report_window import show_network_report as show_wpf_report
    return show_wpf_report(result, navigation=navigation, on_close=on_close)
