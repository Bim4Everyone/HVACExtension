# -*- coding: utf-8 -*-
"""Скалярные формулы аэродинамического расчета системы воздуховодов.

Все функции модуля не обращаются к Revit и работают только с числовыми
величинами. Площади передаются в м2, объемные расходы — в м3/ч, линейные
размеры отводов — в мм, углы — в градусах. Отношения одноименных величин и
коэффициенты местного сопротивления (КМС) безразмерны.

Для тройников приняты обозначения: индекс ``c`` относится к общему потоку
(стволу), ``p`` — к проходу, ``o`` — к ответвлению. Таким образом, ``Lc``,
``Lp`` и ``Lo`` — расходы в м3/ч, а ``Fc``, ``Fp`` и ``Fo`` — площади живого
сечения в м2. Справочная скорость для перевода КМС в потери давления задается
вызывающим расчетом; функция :func:`pressure_loss_pa` использует ту скорость,
которая явно передана ей вместе с коэффициентом.
"""
import math

from calculation_trace import legend_item, number_text, record_formula


def _traced(result, trace, title, formula, substitution, legend, branch='',
            source='Собственная формула расчета'):
    record_formula(trace, title, formula, substitution, legend, result,
                   source=source, branch=branch)
    return result


def _ratio_legend(fp=None, fo=None, lo=None):
    legend = []
    if fp is not None:
        legend.append(legend_item('Fp/Fc', fp, '—', 'Отношение площади прохода к площади ствола'))
    if fo is not None:
        legend.append(legend_item('Fo/Fc', fo, '—', 'Отношение площади ответвления к площади ствола'))
    if lo is not None:
        legend.append(legend_item('Lo/Lc', lo, '—', 'Отношение расхода ответвления к расходу ствола'))
    return legend


TEE_SUPPLY_PASS_NAME = 'Тройник на проход нагнетание круглый/прямоугольный'
TEE_SUPPLY_BRANCH_ROUND_NAME = 'Тройник нагнетание ответвление круглый'
TEE_SUPPLY_BRANCH_RECT_NAME = 'Тройник нагнетание ответвление прямоугольный'
TEE_SUPPLY_SEPARATION_NAME = 'Тройник симметричный разделение потока нагнетание'
TEE_EXHAUST_PASS_ROUND_NAME = 'Тройник всасывание на проход круглый'
TEE_EXHAUST_PASS_RECT_NAME = 'Тройник всасывание на проход прямоугольный'
TEE_EXHAUST_BRANCH_ROUND_NAME = 'Тройник всасывание ответвление круглый'
TEE_EXHAUST_BRANCH_RECT_NAME = 'Тройник всасывание ответвление прямоугольный'
TEE_EXHAUST_MERGER_NAME = 'Тройник симметричный слияние'
CROSS_SUPPLY_PASS_RECT_NAME = 'Крестовина на нагнетании проход прямоугольная'
CROSS_SUPPLY_BRANCH_RECT_NAME = 'Крестовина на нагнетании ответвление прямоугольная'
CROSS_SUPPLY_PASS_ROUND_NAME = 'Крестовина на нагнетании проход круглая'
CROSS_SUPPLY_BRANCH_ROUND_NAME = 'Крестовина на нагнетании ответвление круглая'
CROSS_EXHAUST_PASS_RECT_NAME = 'Крестовина на всасывании проход прямоугольная'
CROSS_EXHAUST_PASS_ROUND_NAME = 'Крестовина на всасывании проход круглая'
CROSS_EXHAUST_BRANCH_RECT_NAME = 'Крестовина на всасывании ответвление прямоугольная'
CROSS_EXHAUST_BRANCH_ROUND_NAME = 'Крестовина на всасывании ответвление круглая'

HOLE_NAME = 'Боковое отверстие '
START_TERMINAL_NAME = 'Воздухораспределитель '
END_TERMINAL_NAME_SUPPLY = 'Воздухозабор '
END_TERMINAL_NAME_EXHAUST = 'Выброс '
ELBOW_RECT_NAME = 'Отвод прямоугольный'
ELBOW_ROUND_NAME = 'Отвод круглый'
ELBOW_UNKNOWN_NAME = 'Неизвестная форма отвода'
ELBOW_TRANSITION_RECT_NAME = 'Колено прямоугольное с изменением сечения'
TRANSITION_NARROW_NAME = 'Заужение'
TRANSITION_WIDEN_NAME = 'Расширение'

ROUND_ELBOW_TABLE = (
    (85, (0.18,)),
    (float('inf'), (0.33,))
)
CONFUSER_ANGLE_LIMITS = (10, 20, 30, 180)
CONFUSER_TABLE = (
    (0.1, (0.41, 0.34, 0.27, 0.24)),
    (0.15, (0.39, 0.29, 0.22, 0.18)),
    (float('inf'), (0.29, 0.20, 0.15, 0.13))
)
DIFFUSER_ANGLE_LIMITS = {
    True: (16, 24, 30, 180),
    False: (20, 24, 32, 180)
}
DIFFUSER_TABLE = {
    True: (
        (0.2, (0.19, 0.32, 0.43, 0.61)),
        (0.25, (0.17, 0.28, 0.37, 0.49)),
        (0.4, (0.12, 0.19, 0.25, 0.35)),
        (float('inf'), (0.07, 0.1, 0.12, 0.17))
    ),
    False: (
        (0.2, (0.31, 0.4, 0.59, 0.69)),
        (0.25, (0.27, 0.35, 0.52, 0.61)),
        (0.4, (0.18, 0.23, 0.34, 0.4)),
        (float('inf'), (0.09, 0.11, 0.16, 0.19))
    )
}
SIDE_HOLE_FLOW_LIMITS = (0.1, 0.2, 0.3, 0.4, float('inf'))
SIDE_HOLE_TABLE = (
    (0.1, (0.1, -0.1, -0.8, -2.6, -6.6)),
    (0.2, (0.1, 0.2, -0.01, -0.6, -2.1)),
    (0.4, (0.2, 0.3, 0.3, 0.2, -0.2)),
    (float('inf'), (0.2, 0.3, 0.4, 0.4, 0.3))
)
LOOKUP_FUNCTION_NAMES = {
    'round_elbow_coefficient', 'confuser_coefficient',
    'diffuser_coefficient', 'side_hole_coefficient'
}
FORMULA_TITLES = {
    'rectangular_elbow_coefficient': 'КМС прямоугольного отвода',
    'supply_transition_elbow_coefficient': 'КМС колена с изменением сечения на нагнетании',
    'exhaust_transition_elbow_coefficient': 'КМС колена с изменением сечения на всасывании'
}


def _interval_labels(limits, symbol, unit=''):
    labels = []
    previous = None
    for limit in limits:
        suffix = unit if unit else ''
        if math.isinf(limit):
            labels.append('{0} > {1}{2}'.format(symbol, str(previous), suffix))
        elif previous is None:
            labels.append('{0} ≤ {1}{2}'.format(symbol, str(limit), suffix))
        else:
            labels.append('{0}{3} < {1} ≤ {2}{3}'.format(
                str(previous), symbol, str(limit), suffix))
        previous = limit
    return labels


def _lookup_data(table, row_symbol, column_limits=None, column_symbol='', column_unit=''):
    row_limits = [row[0] for row in table]
    if column_limits is None:
        column_headers = ['ζ']
    else:
        column_headers = _interval_labels(column_limits, column_symbol, column_unit)
    return {
        'row_headers': _interval_labels(row_limits, row_symbol),
        'column_headers': column_headers,
        'rows': [list(row[1]) for row in table],
        'selected_row': None,
        'selected_column': None,
        'inputs': []
    }


def _record_lookup(trace, title, lookup, result, source, selected_row=None,
                   selected_column=None, inputs=()):
    if trace is None:
        return
    lookup['inputs'] = list(inputs)
    if selected_row is None or selected_column is None:
        trace.record_coefficient_value(
            title, result, source=source,
            detail='Табличная ячейка не выбрана; ' + '; '.join(inputs))
        return
    lookup['selected_row'] = selected_row
    lookup['selected_column'] = selected_column
    row = lookup['row_headers'][selected_row]
    column = lookup['column_headers'][selected_column]
    branch = '{0}; {1}: ζ = {2}'.format(row, column, number_text(result))
    trace.record_lookup(title, lookup, result, source, branch=branch)


def supply_pass_coefficient(pass_area_ratio, branch_flow_ratio):
    """Вычисляет КМС прохода тройника или крестовины на нагнетании.

    Безразмерные аргументы: ``Fp/Fc`` — отношение площади прохода к площади
    общего потока и ``Lo/Lc`` — доля расхода одного выбранного ответвления.
    Выражение ``1 - Lo/Lc`` равно ``Lp/Lc`` только при ``Lp = Lc - Lo``.
    Для крестовины это равенство не предполагается, поскольку ``Lo`` относится
    лишь к одному ответвлению. В этой скалярной функции выражение не заменяется
    отдельно измеренным отношением ``Lp/Lc``.

    Отношение ``(Fp/Fc)/(1 - Lo/Lc)`` равно ``vc/vp`` только при
    ``Lp = Lc - Lo``: это следует из ``v = L/F`` после сокращения одинаковых
    единиц расхода. Поэтому квадрат и первая степень этого отношения в формуле
    являются безразмерными, как и остальные слагаемые.

    Args:
        pass_area_ratio (float): Отношение площадей ``Fp/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС прохода на нагнетании.
    """
    pass_velocity_ratio = pass_area_ratio / (1 - branch_flow_ratio)
    return (0.45 * pass_velocity_ratio ** 2
            + (0.6 - 1.7 * pass_area_ratio) * pass_velocity_ratio
            - (0.25 - 0.9 * pass_area_ratio ** 2)
            + 0.19 * ((1 - branch_flow_ratio) / pass_area_ratio))


def supply_round_branch_coefficient(branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС круглого ответвления на нагнетании.

    ``Fo/Fc`` связывает площадь ответвления с площадью общего потока, а
    ``Lo/Lc`` задает долю расхода ответвления. По уравнению расхода ``L = vF``
    отношение ``(Fo/Fc)/(Lo/Lc)`` равно ``vc/vo``; обратное отношение равно
    ``vo/vc``. Это отношения скоростей, а не скорости в м/с.

    Args:
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС круглого ответвления на нагнетании.
    """
    return ((branch_area_ratio / branch_flow_ratio) ** 2
            - 0.58 * (branch_area_ratio / branch_flow_ratio) + 0.54
            + 0.025 * (branch_flow_ratio / branch_area_ratio))


def supply_rectangular_branch_coefficient(branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС прямоугольного ответвления на нагнетании.

    Используются те же безразмерные отношения, что и для круглого
    ответвления: ``Fo/Fc`` и ``Lo/Lc``. Из ``L = vF`` следует, что
    ``(Fo/Fc)/(Lo/Lc) = vc/vo``, а обратная дробь равна ``vo/vc``. Числовые
    множители этой формулы отличаются от формулы круглого сечения.

    Args:
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС прямоугольного ответвления на нагнетании.
    """
    return ((branch_area_ratio / branch_flow_ratio) ** 2
            - 0.42 * (branch_area_ratio / branch_flow_ratio) + 0.81
            - 0.06 * (branch_flow_ratio / branch_area_ratio))


def supply_separation_coefficient(branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС ответвления при симметричном разделении на нагнетании.

    Args:
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.
            Для рассматриваемого ответвления это его доля общего расхода.

    Returns:
        float: Безразмерный КМС, равный ``1 + 0.3*(vo/vc)**2``.
            Равенство ``(Lo/Lc)/(Fo/Fc) = vo/vc`` следует из ``L = vF``.
    """
    return 1 + 0.3 * ((branch_flow_ratio / branch_area_ratio) ** 2)


def exhaust_round_pass_coefficient(pass_area_ratio, branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС круглого прохода тройника или крестовины на всасывании.

    Площади и расходы нормируются параметрами общего потока: ``Fp/Fc``,
    ``Fo/Fc`` и ``Lo/Lc``, где ``Lo`` — расход одного выбранного ответвления.
    Отношение ``(Fp/Fc)/(1 - Lo/Lc)`` равно ``vc/vp`` только при
    ``Lp = Lc - Lo``. Для крестовины ``1 - Lo/Lc`` не следует считать долей
    проходного расхода, поскольку есть другие ответвления. Само выражение
    ``1 - Lo/Lc`` остается отношением расходов, а не скоростью.

    Args:
        pass_area_ratio (float): Отношение площадей ``Fp/Fc``, безразмерно.
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС круглого прохода на всасывании.
    """
    fn_sqrt = math.sqrt(pass_area_ratio)
    # Множитель 1.7 относится именно к круглому проходу; прямоугольная
    # формула ниже отличается этим коэффициентом и группировкой сомножителей.
    return (((1 - fn_sqrt) + 0.5 * branch_flow_ratio + 0.05)
            * ((1.7 + (1 / (2 * branch_area_ratio) - 1) * branch_flow_ratio
                - math.sqrt((pass_area_ratio + branch_area_ratio) * branch_flow_ratio))
               * ((pass_area_ratio / (1 - branch_flow_ratio)) ** 2)))


def exhaust_rectangular_pass_coefficient(pass_area_ratio, branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС прямоугольного прохода на всасывании.

    ``Fp/Fc`` и ``Fo/Fc`` — безразмерные отношения площадей, ``Lo/Lc`` —
    доля расхода одного выбранного ответвления. Дробь
    ``(Fp/Fc)/(1 - Lo/Lc)`` равна ``vc/vp`` только при ``Lp = Lc - Lo``,
    поскольку ``v = L/F``. Для крестовины ``1 - Lo/Lc`` не следует считать
    долей проходного расхода, поскольку есть другие ответвления.

    Args:
        pass_area_ratio (float): Отношение площадей ``Fp/Fc``, безразмерно.
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС прямоугольного прохода на всасывании.
    """
    fn_sqrt = math.sqrt(pass_area_ratio)
    return (((1 - fn_sqrt) + 0.5 * branch_flow_ratio + 0.05)
            * (1.5 + (1 / (2 * branch_area_ratio) - 1) * branch_flow_ratio
               - math.sqrt((pass_area_ratio + branch_area_ratio) * branch_flow_ratio))
            * ((pass_area_ratio / (1 - branch_flow_ratio)) ** 2))


def exhaust_round_branch_coefficient(pass_area_ratio, branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС круглого ответвления на всасывании.

    ``Fp/Fc``, ``Fo/Fc`` и ``Lo/Lc`` — безразмерные параметры геометрии и
    расхода. По уравнению ``L = vF`` дробь ``(Fo/Fc)/(Lo/Lc)`` равна
    ``vc/vo``, а обратная дробь — ``vo/vc``. Члены с ``1 - Fp/Fc`` учитывают
    отличие площади прохода от площади общего потока и также безразмерны.

    Args:
        pass_area_ratio (float): Отношение площадей ``Fp/Fc``, безразмерно.
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС круглого ответвления на всасывании.
    """
    return ((-0.7 - 6.05 * (1 - pass_area_ratio) ** 3) * (branch_area_ratio / branch_flow_ratio) ** 2
            + (1.32 + 3.23 * (1 - pass_area_ratio) ** 2) * (branch_area_ratio / branch_flow_ratio)
            + (0.5 + 0.42 * pass_area_ratio) - 0.167 * (branch_flow_ratio / branch_area_ratio))


def exhaust_rectangular_branch_coefficient(pass_area_ratio, branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС прямоугольного ответвления на всасывании.

    Args:
        pass_area_ratio (float): Отношение площадей ``Fp/Fc``, безразмерно.
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС прямоугольного ответвления на всасывании.

    Все основания степеней являются отношениями одноименных величин, поэтому
    показатели и результат безразмерны. Внешний множитель
    ``((Fo/Fc)/(Lo/Lc))**2`` равен ``(vc/vo)**2`` по уравнению ``L = vF``.
    Дробь ``Fp/Fo`` сравнивает проходное сечение непосредственно с сечением
    ответвления и не является отношением скоростей без учета расходов.
    """
    return ((branch_area_ratio / branch_flow_ratio) ** 2) * (
        4.1 * ((pass_area_ratio / branch_area_ratio) ** 1.25)
        * (branch_flow_ratio ** 1.5)
        * ((pass_area_ratio + branch_area_ratio) ** (
            (0.3 / branch_flow_ratio) * math.sqrt(branch_area_ratio / pass_area_ratio) - 2))
        - 0.5 * (pass_area_ratio / branch_area_ratio))


def exhaust_merger_coefficient(branch_area_ratio, branch_flow_ratio):
    """Вычисляет КМС ответвления при симметричном слиянии на всасывании.

    Общая для всех ветвей часть формулы зависит от ``Fo/Fc`` и ``Lo/Lc``.
    Отношение ``(Lo/Lc)/(Fo/Fc)`` равно ``vo/vc`` по уравнению ``L = vF``,
    однако в записи исходной формулы эти отношения сохранены раздельно.

    Множитель перед общей частью выбирается по границам таблицы:
    ``1`` при ``Fo/Fc <= 0.35``; при ``Fo/Fc > 0.35`` и ``Lo/Lc <= 0.4`` —
    ``0.9*(1 - Lo/Lc)``; во всех остальных случаях — ``0.55``.

    Args:
        branch_area_ratio (float): Отношение площадей ``Fo/Fc``, безразмерно.
        branch_flow_ratio (float): Отношение расходов ``Lo/Lc``, безразмерно.

    Returns:
        float: Безразмерный КМС ответвления при слиянии потоков.
    """
    base = (1 + (1 / branch_area_ratio) ** 2
            + 3 * (1 / branch_area_ratio) ** 2 * (branch_flow_ratio ** 2 - branch_flow_ratio))
    # Сначала проверяется площадь: для малых Fo/Fc расходная граница 0.4
    # не применяется. Это сохраняет взаимоисключающие ветви исходной таблицы.
    if branch_area_ratio <= 0.35:
        return 1 * base
    if branch_flow_ratio <= 0.4:
        return 0.9 * (1 - branch_flow_ratio) * base
    return 0.55 * base


def calculate_tee_coefficient(name, branch_flow_m3_h, pass_flow_m3_h,
                              common_flow_m3_h, pass_area_m2, branch_area_m2,
                              common_area_m2):
    """Выбирает формулу тройника или крестовины и нормирует ее параметры.

    Расходы ``Lo``, ``Lp``, ``Lc`` и площади ``Fo``, ``Fp``, ``Fc`` должны
    относиться к одному фитингу. В скалярные формулы передаются ``Fp/Fc``,
    ``Fo/Fc`` и ``Lo/Lc``. Параметр ``Lp`` сохранен в общем интерфейсе, но
    непосредственно в этих формулах не используется: там, где записано
    ``1 - Lo/Lc``, применяется именно это выражение, а не подстановка ``Lp/Lc``
    из отдельного аргумента. Равенство ``1 - Lo/Lc = Lp/Lc`` выполняется только
    при ``Lp = Lc - Lo``; для крестовины ``Lo`` относится к одному выбранному
    ответвлению, поэтому оставшаяся доля не отождествляется с проходным расходом.

    Args:
        name (str): Одно из имен типов тройника или крестовины, заданных
            константами модуля; определяет направление потока, проход или
            ответвление и форму сечения.
        branch_flow_m3_h (float): Расход ответвления ``Lo``, м3/ч.
        pass_flow_m3_h (float): Расход прохода ``Lp``, м3/ч.
        common_flow_m3_h (float): Общий расход ствола ``Lc``, м3/ч.
        pass_area_m2 (float): Площадь прохода ``Fp``, м2.
        branch_area_m2 (float): Площадь ответвления ``Fo``, м2.
        common_area_m2 (float): Площадь общего потока ``Fc``, м2.

    Returns:
        float или None: Безразмерный КМС для известного имени; ``None``, если
        тип фитинга не предусмотрен диспетчером.
    """
    fp = pass_area_m2 / common_area_m2
    fo = branch_area_m2 / common_area_m2
    lo = branch_flow_m3_h / common_flow_m3_h
    if name in [TEE_SUPPLY_PASS_NAME, CROSS_SUPPLY_PASS_RECT_NAME, CROSS_SUPPLY_PASS_ROUND_NAME]:
        return supply_pass_coefficient(fp, lo)
    if name in [TEE_SUPPLY_BRANCH_ROUND_NAME, CROSS_SUPPLY_BRANCH_ROUND_NAME]:
        return supply_round_branch_coefficient(fo, lo)
    if name in [TEE_SUPPLY_BRANCH_RECT_NAME, CROSS_SUPPLY_BRANCH_RECT_NAME]:
        return supply_rectangular_branch_coefficient(fo, lo)
    if name == TEE_SUPPLY_SEPARATION_NAME:
        return supply_separation_coefficient(fo, lo)
    if name in [TEE_EXHAUST_PASS_ROUND_NAME, CROSS_EXHAUST_PASS_ROUND_NAME]:
        return exhaust_round_pass_coefficient(fp, fo, lo)
    if name in [TEE_EXHAUST_PASS_RECT_NAME, CROSS_EXHAUST_PASS_RECT_NAME]:
        return exhaust_rectangular_pass_coefficient(fp, fo, lo)
    if name in [TEE_EXHAUST_BRANCH_ROUND_NAME, CROSS_EXHAUST_BRANCH_ROUND_NAME]:
        return exhaust_round_branch_coefficient(fp, fo, lo)
    if name in [TEE_EXHAUST_BRANCH_RECT_NAME, CROSS_EXHAUST_BRANCH_RECT_NAME]:
        return exhaust_rectangular_branch_coefficient(fp, fo, lo)
    if name == TEE_EXHAUST_MERGER_NAME:
        return exhaust_merger_coefficient(fo, lo)
    return None


def rectangular_elbow_coefficient(width_mm, height_mm, angle_deg, rounding_mm=150):
    """Вычисляет КМС прямоугольного отвода с учетом закругления и угла.

    Ширина ``b``, высота ``h`` и радиус закругления ``r`` передаются в мм;
    в формуле используются только их безразмерные отношения ``b/h`` и
    ``(r + b/2)/b``. Угол поворота задается в градусах. При угле до 60°
    включительно результат дополнительно умножается на ``0.708``.

    Args:
        width_mm (float): Ширина сечения ``b``, мм.
        height_mm (float): Высота сечения ``h``, мм.
        angle_deg (float): Угол поворота потока, градусы.
        rounding_mm (float): Закругление ``r``, мм; по умолчанию 150 мм.

    Returns:
        float: Безразмерный КМС прямоугольного отвода.
    """
    coefficient = ((0.25 * (width_mm / height_mm) ** 0.25)
                   * (1.07 * math.exp(2 / (2 * (rounding_mm + width_mm / 2) / width_mm + 1)) - 1) ** 2)
    # Поправка применяется ко всей базовой формуле, а не только к одному
    # сомножителю; граница 60 градусов входит в этот диапазон.
    if angle_deg <= 60:
        coefficient *= 0.708
    return coefficient


def round_elbow_coefficient(angle_deg, trace=None):
    """Возвращает табличный КМС круглого отвода по углу поворота.

    Args:
        angle_deg (float): Угол поворота потока, градусы.
        trace (CalculationTrace): Необязательный получатель выбранной ячейки.

    Returns:
        float: ``0.33`` при угле строго больше 85°, иначе ``0.18``.
            Оба значения безразмерны; граница 85° относится ко второй ветви.
    """
    selected_row = 1 if angle_deg > ROUND_ELBOW_TABLE[0][0] else 0
    result = ROUND_ELBOW_TABLE[selected_row][1][0]
    lookup = _lookup_data(ROUND_ELBOW_TABLE, 'α') if trace is not None else None
    inputs = (['α = {0}°'.format(number_text(angle_deg))]
              if trace is not None else [])
    _record_lookup(trace, 'КМС круглого отвода', lookup, result,
                   'Краснов, приложение 25.1', selected_row, 0, inputs)
    return result


def supply_transition_elbow_coefficient(branch_area_m2, main_area_m2):
    """Вычисляет КМС колена с изменением сечения на нагнетании.

    Args:
        branch_area_m2 (float): Площадь сечения ответвления ``f``, м2.
        main_area_m2 (float): Площадь сечения магистрали ``F``, м2.

    Returns:
        float: Безразмерный КМС. В формуле используется отношение ``f/F``;
        единицы площади сокращаются, поэтому оба слагаемых безразмерны.
    """
    ratio = branch_area_m2 / main_area_m2
    return ratio ** 2 + 0.7 * ratio ** 2


def exhaust_transition_elbow_coefficient(branch_area_m2, main_area_m2):
    """Вычисляет КМС колена с изменением сечения на всасывании.

    Args:
        branch_area_m2 (float): Площадь сечения ответвления ``f``, м2.
        main_area_m2 (float): Площадь сечения магистрали ``F``, м2.

    Returns:
        float: Безразмерный КМС ``0.4 + 0.7*(f/F)**2``. Постоянное слагаемое
        отличает эту ветвь от формулы нагнетания; ``f/F`` безразмерно.
    """
    ratio = branch_area_m2 / main_area_m2
    return 0.4 + 0.7 * ratio ** 2


def confuser_coefficient(length_to_diameter, angle_deg, trace=None):
    """Выбирает табличный КМС конфузора по длине и углу сужения.

    Относительная длина ``l/d`` безразмерна: длина конфузора и его диаметр
    должны быть предварительно выражены в одинаковых единицах. Для
    прямоугольного сечения вызывающий расчет передает уже вычисленное
    отношение длины к эквивалентному диаметру.

    Строки таблицы выбираются по верхним включительным границам:
    ``l/d <= 0.1``, ``0.1 < l/d <= 0.15`` и ``l/d > 0.15``. В каждой строке
    столбцы соответствуют углам ``<= 10°``, ``<= 20°``, ``<= 30°`` и
    ``<= 180°``. Значения не интерполируются: возвращается первый коэффициент,
    чьи обе верхние границы удовлетворены.

    Args:
        length_to_diameter (float): Относительная длина ``l/d``, безразмерно.
        angle_deg (float): Угол сужения, градусы.
        trace (CalculationTrace): Необязательный получатель выбранной ячейки.

    Returns:
        float: Безразмерный табличный КМС; запасной результат ``0``, если
        ни одна табличная ветвь не вернула значение.
    """
    lookup = (_lookup_data(CONFUSER_TABLE, 'l/d', CONFUSER_ANGLE_LIMITS, 'α', '°')
              if trace is not None else None)
    inputs = (['l/d = {0}'.format(number_text(length_to_diameter)),
               'α = {0}°'.format(number_text(angle_deg))]
              if trace is not None else [])
    # Порядок строк и столбцов задает левые границы интервалов: предыдущая
    # верхняя граница уже исключена предыдущей проверкой.
    for row_index, (length_limit, coefficients) in enumerate(CONFUSER_TABLE):
        if length_to_diameter <= length_limit:
            for column_index, angle_limit in enumerate(CONFUSER_ANGLE_LIMITS):
                if angle_deg <= angle_limit:
                    result = coefficients[column_index]
                    _record_lookup(trace, 'КМС конфузора', lookup, result,
                                   'Таблица КМС конфузора текущего алгоритма',
                                   row_index, column_index, inputs)
                    return result
    _record_lookup(trace, 'КМС конфузора', lookup, 0,
                   'Значение по умолчанию текущего алгоритма', inputs=inputs)
    return 0


def diffuser_coefficient(area_ratio, angle_deg, is_circular, trace=None):
    """Выбирает табличный КМС диффузора по сечению, углу и форме.

    ``F`` — отношение площади входа диффузора к площади выхода, безразмерно.
    Строки для обеих форм сечения имеют включительные границы ``F <= 0.2``,
    ``0.2 < F <= 0.25``, ``0.25 < F <= 0.4`` и ``F > 0.4``.

    Для круглого сечения четыре значения строки соответствуют углам
    ``<= 16°``, ``<= 24°``, ``<= 30°`` и ``<= 180°``. Для прямоугольного —
    ``<= 20°``, ``<= 24°``, ``<= 32°`` и ``<= 180°``. Выбирается первая
    подходящая ячейка без интерполяции между табличными значениями.

    Args:
        area_ratio (float): Отношение площадей ``Fвход/Fвыход``, безразмерно.
        angle_deg (float): Угол расширения, градусы.
        is_circular (bool): ``True`` для круглого сечения, ``False`` для
            прямоугольного; определяет и набор коэффициентов, и угловые границы.
        trace (CalculationTrace): Необязательный получатель выбранной ячейки.

    Returns:
        float: Безразмерный табличный КМС; запасной результат ``0``, если
        ни одна табличная ветвь не вернула значение.
    """
    angle_limits = DIFFUSER_ANGLE_LIMITS[is_circular]
    table = DIFFUSER_TABLE[is_circular]
    title = 'КМС круглого диффузора' if is_circular else 'КМС прямоугольного диффузора'
    lookup = (_lookup_data(table, 'F', angle_limits, 'α', '°')
              if trace is not None else None)
    inputs = (['F = Fвход/Fвыход = {0}'.format(number_text(area_ratio)),
               'α = {0}°'.format(number_text(angle_deg))]
              if trace is not None else [])
    # Бесконечная последняя граница охватывает любое конечное F, превышающее
    # 0.4; zip связывает коэффициенты с углами именно выбранной формы сечения.
    for row_index, (area_limit, coefficients) in enumerate(table):
        if area_ratio <= area_limit:
            for column_index, (angle_limit, coefficient) in enumerate(zip(angle_limits, coefficients)):
                if angle_deg <= angle_limit:
                    _record_lookup(trace, title, lookup, coefficient,
                                   'Таблица КМС диффузора текущего алгоритма',
                                   row_index, column_index, inputs)
                    return coefficient
    _record_lookup(trace, title, lookup, 0,
                   'Значение по умолчанию текущего алгоритма', inputs=inputs)
    return 0


def side_hole_coefficient(area_ratio, flow_ratio, trace=None):
    """Выбирает табличный КМС среднего бокового отверстия.

    Отношение площадей ``Fo/F`` сравнивает сечение отверстия и воздуховода;
    отношение расходов ``Lo/L`` сравнивает расход через отверстие с расходом
    в воздуховоде. Оба аргумента безразмерны и не являются скоростями.

    Строки выбираются по ``Fo/F``: ``<= 0.1``, ``<= 0.2``, ``<= 0.4`` и
    ``> 0.4``. Внутри строки пять значений соответствуют включительным
    границам ``Lo/L``: ``<= 0.1``, ``<= 0.2``, ``<= 0.3``, ``<= 0.4`` и
    ``> 0.4``. Переход к следующей границе происходит только после отказа
    предыдущей проверки, поэтому интервалы не перекрываются по результату.

    Args:
        area_ratio (float): Отношение площади отверстия к площади воздуховода,
            ``Fo/F``, безразмерно.
        flow_ratio (float): Отношение расхода отверстия к расходу воздуховода,
            ``Lo/L``, безразмерно.
        trace (CalculationTrace): Необязательный получатель выбранной ячейки.

    Returns:
        float или None: Безразмерный табличный КМС; ``None`` как запасной
        результат, если цикл по выбранной строке не вернул коэффициент.
    """
    lookup = (_lookup_data(SIDE_HOLE_TABLE, 'Fo/F', SIDE_HOLE_FLOW_LIMITS, 'Lo/L')
              if trace is not None else None)
    inputs = (['Fo/F = {0}'.format(number_text(area_ratio)),
               'Lo/L = {0}'.format(number_text(flow_ratio))]
              if trace is not None else [])
    row_index = len(SIDE_HOLE_TABLE) - 1
    for index, (area_limit, coefficients) in enumerate(SIDE_HOLE_TABLE):
        if area_ratio <= area_limit:
            row_index = index
            break
    coefficients = SIDE_HOLE_TABLE[row_index][1]
    for column_index, flow_limit in enumerate(SIDE_HOLE_FLOW_LIMITS):
        if flow_ratio <= flow_limit:
            result = coefficients[column_index]
            _record_lookup(trace, 'КМС среднего бокового отверстия', lookup, result,
                           'Таблица 22.33', row_index, column_index, inputs)
            return result
    _record_lookup(trace, 'КМС среднего бокового отверстия', lookup, None,
                   'Значение по умолчанию текущего алгоритма', inputs=inputs)
    return None


def call_with_trace(function, args, trace=None):
    """Выполняет формулу и записывает фактически выбранное представление в trace."""
    if trace is None:
        return function(*args)
    if function.__name__ in LOOKUP_FUNCTION_NAMES:
        return function(*args, trace=trace)
    result = function(*args)
    _describe_formula(trace, function.__name__, args, result)
    return result


def _describe_formula(trace, name, args, result, title=None):
    n = number_text
    title = title or FORMULA_TITLES.get(name, 'Расчёт КМС')
    source = 'Расчетная формула текущего алгоритма'
    if name in ['supply_pass_coefficient', 'supply_round_branch_coefficient',
                'supply_rectangular_branch_coefficient']:
        source = 'ВСН, приложение 1'
    elif name == 'supply_separation_coefficient':
        source = 'Идельчик, формула 7-29'
    elif name == 'rectangular_elbow_coefficient':
        source = 'Краснов, приложение 25.11'
    if name == 'calculate_tee_coefficient':
        case_name, lo_value, lp_value, lc_value, fp_value, fo_value, fc_value = args
        legend = [
            legend_item('Lo', lo_value, 'м³/ч', 'Расход выбранного ответвления'),
            legend_item('Lp', lp_value, 'м³/ч', 'Расход прохода'),
            legend_item('Lc', lc_value, 'м³/ч', 'Общий расход ствола'),
            legend_item('Fp', fp_value, 'м²', 'Площадь прохода'),
            legend_item('Fo', fo_value, 'м²', 'Площадь ответвления'),
            legend_item('Fc', fc_value, 'м²', 'Площадь общего потока')
        ]
        fp = fp_value / fc_value
        fo = fo_value / fc_value
        lo = lo_value / lc_value
        case_functions = {
            TEE_SUPPLY_PASS_NAME: ('supply_pass_coefficient', (fp, lo)),
            CROSS_SUPPLY_PASS_RECT_NAME: ('supply_pass_coefficient', (fp, lo)),
            CROSS_SUPPLY_PASS_ROUND_NAME: ('supply_pass_coefficient', (fp, lo)),
            TEE_SUPPLY_BRANCH_ROUND_NAME: ('supply_round_branch_coefficient', (fo, lo)),
            CROSS_SUPPLY_BRANCH_ROUND_NAME: ('supply_round_branch_coefficient', (fo, lo)),
            TEE_SUPPLY_BRANCH_RECT_NAME: ('supply_rectangular_branch_coefficient', (fo, lo)),
            CROSS_SUPPLY_BRANCH_RECT_NAME: ('supply_rectangular_branch_coefficient', (fo, lo)),
            TEE_SUPPLY_SEPARATION_NAME: ('supply_separation_coefficient', (fo, lo)),
            TEE_EXHAUST_PASS_ROUND_NAME: ('exhaust_round_pass_coefficient', (fp, fo, lo)),
            CROSS_EXHAUST_PASS_ROUND_NAME: ('exhaust_round_pass_coefficient', (fp, fo, lo)),
            TEE_EXHAUST_PASS_RECT_NAME: ('exhaust_rectangular_pass_coefficient', (fp, fo, lo)),
            CROSS_EXHAUST_PASS_RECT_NAME: ('exhaust_rectangular_pass_coefficient', (fp, fo, lo)),
            TEE_EXHAUST_BRANCH_ROUND_NAME: ('exhaust_round_branch_coefficient', (fp, fo, lo)),
            CROSS_EXHAUST_BRANCH_ROUND_NAME: ('exhaust_round_branch_coefficient', (fp, fo, lo)),
            TEE_EXHAUST_BRANCH_RECT_NAME: ('exhaust_rectangular_branch_coefficient', (fp, fo, lo)),
            CROSS_EXHAUST_BRANCH_RECT_NAME: ('exhaust_rectangular_branch_coefficient', (fp, fo, lo)),
            TEE_EXHAUST_MERGER_NAME: ('exhaust_merger_coefficient', (fo, lo))
        }
        selected = case_functions.get(case_name)
        if selected is not None:
            _describe_formula(trace, selected[0], selected[1], result, title=case_name)
            item = trace.elements[trace.current_element_id]['coefficient_calculations'][-1]
            ratios = ('Fp/Fc = {0}/{1} = {2}; Fo/Fc = {3}/{1} = {4}; '
                      'Lo/Lc = {5}/{6} = {7}').format(
                          n(fp_value), n(fc_value), n(fp), n(fo_value), n(fo),
                          n(lo_value), n(lc_value), n(lo))
            item['substitution'] = ratios + '; ' + item['substitution']
            item['legend'] = legend + item['legend']
            item['branch'] = case_name
        return

    if name == 'supply_pass_coefficient':
        fp, lo = args
        a = fp / (1 - lo)
        formula = ('ζ = 0.45*a² + (0.6 - 1.7*(Fp/Fc))*a '
                   '- (0.25 - 0.9*(Fp/Fc)²) + 0.19*(1 - Lo/Lc)/(Fp/Fc); '
                   'a = (Fp/Fc)/(1 - Lo/Lc)')
        substitution = ('a = {0}/(1 - {1}) = {2}; ζ = 0.45*{2}² + '
                        '(0.6 - 1.7*{0})*{2} - (0.25 - 0.9*{0}²) + '
                        '0.19*(1 - {1})/{0} = {3}').format(n(fp), n(lo), n(a), n(result))
        legend = _ratio_legend(fp=fp, lo=lo)
        legend.append(legend_item('a', a, '—', 'Промежуточное отношение из формулы'))
    elif name in ['supply_round_branch_coefficient', 'supply_rectangular_branch_coefficient']:
        fo, lo = args
        factor = 0.58 if name == 'supply_round_branch_coefficient' else 0.42
        constant = 0.54 if name == 'supply_round_branch_coefficient' else 0.81
        last = 0.025 if name == 'supply_round_branch_coefficient' else -0.06
        formula = ('ζ = ((Fo/Fc)/(Lo/Lc))² - {0}*(Fo/Fc)/(Lo/Lc) + '
                   '{1} + {2}*(Lo/Lc)/(Fo/Fc)').format(factor, constant, last)
        substitution = 'ζ = ({0}/{1})² - {2}*({0}/{1}) + {3} + {4}*({1}/{0}) = {5}'.format(
            n(fo), n(lo), n(factor), n(constant), n(last), n(result))
        legend = _ratio_legend(fo=fo, lo=lo)
    elif name == 'supply_separation_coefficient':
        fo, lo = args
        formula = 'ζ = 1 + 0.3*((Lo/Lc)/(Fo/Fc))²'
        substitution = 'ζ = 1 + 0.3*({0}/{1})² = {2}'.format(n(lo), n(fo), n(result))
        legend = _ratio_legend(fo=fo, lo=lo)
    elif name in ['exhaust_round_pass_coefficient', 'exhaust_rectangular_pass_coefficient']:
        fp, fo, lo = args
        factor = 1.7 if name == 'exhaust_round_pass_coefficient' else 1.5
        formula = ('ζ = ((1 - √(Fp/Fc)) + 0.5*(Lo/Lc) + 0.05) * '
                   '(A + (1/(2*(Fo/Fc)) - 1)*(Lo/Lc) - √((Fp/Fc + Fo/Fc)*(Lo/Lc))) * '
                   '((Fp/Fc)/(1 - Lo/Lc))²')
        substitution = ('ζ = ((1 - √{0}) + 0.5*{2} + 0.05) * '
                        '({3} + (1/(2*{1}) - 1)*{2} - √(({0} + {1})*{2})) * '
                        '({0}/(1 - {2}))² = {4}').format(n(fp), n(fo), n(lo), n(factor), n(result))
        legend = _ratio_legend(fp=fp, fo=fo, lo=lo)
        legend.append(legend_item('A', factor, '—', 'Коэффициент формы сечения в выбранной формуле'))
    elif name == 'exhaust_round_branch_coefficient':
        fp, fo, lo = args
        formula = ('ζ = (-0.7 - 6.05*(1 - Fp/Fc)³)*((Fo/Fc)/(Lo/Lc))² + '
                   '(1.32 + 3.23*(1 - Fp/Fc)²)*(Fo/Fc)/(Lo/Lc) + '
                   '(0.5 + 0.42*(Fp/Fc)) - 0.167*(Lo/Lc)/(Fo/Fc)')
        substitution = ('ζ = (-0.7 - 6.05*(1 - {0})³)*({1}/{2})² + '
                        '(1.32 + 3.23*(1 - {0})²)*({1}/{2}) + '
                        '(0.5 + 0.42*{0}) - 0.167*({2}/{1}) = {3}').format(
                            n(fp), n(fo), n(lo), n(result))
        legend = _ratio_legend(fp=fp, fo=fo, lo=lo)
    elif name == 'exhaust_rectangular_branch_coefficient':
        fp, fo, lo = args
        formula = ('ζ = ((Fo/Fc)/(Lo/Lc))² * (4.1*(Fp/Fo)¹·²⁵*(Lo/Lc)¹·⁵ * '
                   '(Fp/Fc + Fo/Fc)^((0.3/(Lo/Lc))*√((Fo/Fc)/(Fp/Fc)) - 2) - 0.5*(Fp/Fo))')
        substitution = ('ζ = ({1}/{2})² * (4.1*({0}/{1})¹·²⁵*{2}¹·⁵ * '
                        '({0} + {1})^((0.3/{2})*√({1}/{0}) - 2) - 0.5*({0}/{1})) = {3}').format(
                            n(fp), n(fo), n(lo), n(result))
        legend = _ratio_legend(fp=fp, fo=fo, lo=lo)
    elif name == 'exhaust_merger_coefficient':
        fo, lo = args
        if fo <= 0.35:
            factor_expression = '1'
            factor_value = 1.0
            branch = 'Fo/Fc ≤ 0.35'
        elif lo <= 0.4:
            factor_expression = '0.9*(1 - {0})'.format(n(lo))
            factor_value = 0.9 * (1 - lo)
            branch = 'Fo/Fc > 0.35; Lo/Lc ≤ 0.4'
        else:
            factor_expression = '0.55'
            factor_value = 0.55
            branch = 'Fo/Fc > 0.35; Lo/Lc > 0.4'
        base = 1 + (1 / fo) ** 2 + 3 * (1 / fo) ** 2 * (lo ** 2 - lo)
        formula = ('ζ = K*(1 + (Fo/Fc)⁻² + 3*(Fo/Fc)⁻²*((Lo/Lc)² - Lo/Lc)); '
                   'K выбирается по границам Fo/Fc и Lo/Lc')
        substitution = 'K = {0}; базовая часть = {1}; ζ = ({0})*{1} = {2}'.format(
            factor_expression, n(base), n(result))
        legend = _ratio_legend(fo=fo, lo=lo)
        legend.append(legend_item('K', factor_value, '—', 'Множитель выбранной ветви'))
        _traced(result, trace, title, formula, substitution, legend, branch, source)
        return
    elif name == 'rectangular_elbow_coefficient':
        width, height, angle, rounding = args
        factor = 0.708 if angle <= 60 else 1.0
        branch = 'угол ≤ 60°: дополнительный множитель 0.708' if angle <= 60 else 'угол > 60°: множитель 1'
        formula = ('ζ = K*(0.25*(b/h)⁰·²⁵) * '
                   '(1.07*exp(2/(2*(r + b/2)/b + 1)) - 1)²')
        substitution = ('K = {4}; ζ = {4}*(0.25*({0}/{1})⁰·²⁵) * '
                        '(1.07*exp(2/(2*({3} + {0}/2)/{0} + 1)) - 1)² = {5}').format(
                            n(width), n(height), n(angle), n(rounding), n(factor), n(result))
        legend = [
            legend_item('b', width, 'мм', 'Ширина сечения'),
            legend_item('h', height, 'мм', 'Высота сечения'),
            legend_item('r', rounding, 'мм', 'Радиус закругления'),
            legend_item('α', angle, '°', 'Угол поворота'),
            legend_item('K', factor, '—', 'Поправка на угол')
        ]
        _traced(result, trace, title, formula, substitution, legend, branch, source)
        return
    elif name in ['supply_transition_elbow_coefficient', 'exhaust_transition_elbow_coefficient']:
        branch_area, main_area = args
        if name == 'supply_transition_elbow_coefficient':
            formula = 'ζ = 1.7*(f/F)²'
            substitution = 'ζ = 1.7*({0}/{1})² = {2}'.format(n(branch_area), n(main_area), n(result))
        else:
            formula = 'ζ = 0.4 + 0.7*(f/F)²'
            substitution = 'ζ = 0.4 + 0.7*({0}/{1})² = {2}'.format(n(branch_area), n(main_area), n(result))
        legend = [
            legend_item('f', branch_area, 'м²', 'Площадь ответвления'),
            legend_item('F', main_area, 'м²', 'Площадь магистрали')
        ]
    else:
        formula = name
        substitution = '{0}({1}) = {2}'.format(name, ', '.join(n(value) for value in args), n(result))
        legend = []
    _traced(result, trace, title, formula, substitution, legend, source=source)


def velocity_m_s(flow_m3_h, area_m2):
    """Вычисляет среднюю скорость воздуха в живом сечении.

    Деление расхода на ``3600`` переводит м3/ч в м3/с; последующее деление на
    площадь в м2 дает м/с. Формула: ``v = L/(3600*F)``.

    Args:
        flow_m3_h (float): Объемный расход воздуха ``L``, м3/ч.
        area_m2 (float): Площадь живого сечения ``F``, м2.

    Returns:
        float: Средняя скорость потока ``v``, м/с.
    """
    return flow_m3_h / (3600 * area_m2)


def pressure_loss_pa(coefficient, density_kg_m3, velocity_m_s_value):
    """Вычисляет потери давления через КМС и скоростной напор.

    Формула ``Δp = ζ*ρ*v²/2``: ``ζ`` — безразмерный коэффициент местного
    сопротивления, ``ρ`` — плотность воздуха в кг/м3, ``v`` — выбранная для
    данного КМС скорость в м/с. Произведение ``ρ*v²/2`` имеет размерность Па.

    Args:
        coefficient (float): Безразмерный КМС ``ζ``.
        density_kg_m3 (float): Плотность воздуха ``ρ``, кг/м3.
        velocity_m_s_value (float): Скорость ``v`` в сечении, к которому
            отнесен коэффициент, м/с.

    Returns:
        float: Потери давления ``Δp``, Па.
    """
    # Скорость возводится в квадрат вместе со своей единицей измерения:
    # кг/м3 * (м/с)² = кг/(м*с²) = Па.
    return coefficient * density_kg_m3 * velocity_m_s_value ** 2 / 2
