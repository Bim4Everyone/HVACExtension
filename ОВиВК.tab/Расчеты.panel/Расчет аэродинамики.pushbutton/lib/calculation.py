# -*- coding: utf-8 -*-
"""Оркестрация аэродинамического расчета одной системы и явный результат запуска.

AerodynamicsCalculation связывает чтение Revit, подготовку исходных данных, расчет КМС и
построение отчета. Запись разделена на транзакции установки метода и коэффициентов. После
них система читается повторно, чтобы путь, секции и давления соответствовали документу.

raw_data и snapshot_records сохраняют неокругленные значения. Округление длин, площадей,
скоростей, КМС и давлений выполняется только в display_data; итоги берутся из report_data.
"""

import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
clr.AddReference('dosymep.Revit.dll')
clr.AddReference('dosymep.Bim4Everyone.dll')
import dosymep
clr.ImportExtensions(dosymep.Revit)
clr.ImportExtensions(dosymep.Bim4Everyone)

from pyrevit import forms, revit

import formulas
import report
from calculation_inputs import CalculationInputPreparer
from calculation_trace import CalculationTrace, legend_item, number_text
from revit_io import RevitIO


PASS_NAMES = [
    formulas.TEE_SUPPLY_PASS_NAME,
    formulas.TEE_EXHAUST_PASS_ROUND_NAME,
    formulas.TEE_EXHAUST_PASS_RECT_NAME,
    formulas.CROSS_SUPPLY_PASS_RECT_NAME,
    formulas.CROSS_EXHAUST_PASS_RECT_NAME,
    formulas.CROSS_SUPPLY_PASS_ROUND_NAME,
    formulas.CROSS_EXHAUST_PASS_ROUND_NAME
]


class CalculationResult(object):
    """Полный результат запуска, включая точные и отображаемые представления.

    Attributes:
        selected_system (SelectedSystem): Система, повторно прочитанная после транзакций.
        density_kg_m3 (float): Плотность воздуха, кг/м3.
        raw_data (list): Строки критического пути с неокругленными значениями.
        report_data (list): Сгруппированные строки с накопленными потерями, Па.
        display_data (list): Копия report_data после форматирования для pyRevit.
        snapshot_records (list): Точные записи элементов для JSON-снимков.
        coefficients (dict): Рассчитанные КМС по ElementId.
        inputs (CalculationInputPreparer): Подготовленные исходные данные и кэши.
        api (RevitIO): Адаптер Revit с индексами последнего чтения системы.
        element_errors (dict): Ошибки интерактивного расчёта по числовому ID элемента.
        total_pa (float): Сумма потерь рассчитанных элементов критического пути, Па.
        total_with_reserve_pa (float): Сумма потерь рассчитанных элементов с запасом, Па.
    """
    def __init__(self, selected_system, density, raw_data, report_data,
                 display_data, snapshot_records, coefficients, inputs, api,
                 trace=None, row_element_ids=None, element_errors=None):
        """Сохраняет результаты этапов и извлекает два итоговых давления.

        Args:
            selected_system (SelectedSystem): Актуальная система Revit.
            density (float): Плотность воздуха, кг/м3.
            raw_data (list): Неокругленные строки элементов.
            report_data (list): Данные с итогами в двух последних строках.
            display_data (list): Отформатированные строки отчета.
            snapshot_records (list): Записи точных результатов элементов.
            coefficients (dict): КМС по ElementId.
            inputs (CalculationInputPreparer): Исходные данные расчета.
            api (RevitIO): Использованный адаптер Revit.
        """
        self.selected_system = selected_system
        self.density_kg_m3 = density
        self.raw_data = raw_data
        self.report_data = report_data
        self.display_data = display_data
        self.snapshot_records = snapshot_records
        self.coefficients = coefficients
        self.inputs = inputs
        self.api = api
        self.trace = trace
        self.row_element_ids = row_element_ids or []
        self.element_errors = element_errors or {}
        self.total_pa = float(report_data[-2][8])
        self.total_with_reserve_pa = float(report_data[-1][8])


class AerodynamicsCalculation(object):
    """Выполняет полный цикл расчета и не переносит состояние между запусками.

    Перед каждым run заново создаются RevitIO и CalculationInputPreparer, очищаются КМС,
    список обработанных элементов и snapshot_records. Поэтому кэши одной экспортируемой сети
    не могут участвовать в расчете следующей.
    """
    def __init__(self, doc, uidoc, view):
        """Создает расчет для контекста активного документа Revit.

        Args:
            doc (Document): Документ проекта.
            uidoc (UIDocument): UI-документ с пользовательским выбором.
            view (View): Активный вид Revit.
        """
        self.doc = doc
        self.uidoc = uidoc
        self.view = view
        self._reset_run()

    def _reset_run(self):
        """Сбрасывает состояние и создает новые вспомогательные объекты.

        Returns:
            None. Вызывается из конструктора и повторно в начале каждого run.
        """
        self.io = RevitIO(self.doc, self.uidoc, self.view)
        self.inputs = CalculationInputPreparer(self.io)
        self.coefficients = {}
        self.passed_elements = []
        self.snapshot_records = []
        self.element_errors = {}
        self.path_element_ids = []
        self.trace = None
        self.inputs.trace = None

    def _record_element_error(self, element, stage, error):
        element_id = element.Id.GetIdValue()
        self.trace.start_element(element_id, element.Id)
        try:
            name = self.get_network_element_name(element)
        except Exception:
            name = 'Элемент {}'.format(element_id)
        self.trace.set_values(name=name)
        self.element_errors[element_id] = '{}: {}'.format(stage, str(error) or type(error).__name__)

    def calculate_local_coefficient(self, element):
        """Вычисляет и кэширует коэффициент местного сопротивления элемента.

        Args:
            element (Element): Фитинг или воздухораспределитель. Ветка TapAdjustable различает
                одиночную врезку, пару с соседним фитингом, отвод, тройник и крестовину.

        Returns:
            float: Безразмерный КМС. Неподдерживаемый PartType получает 0. Значение сохраняется
            по ElementId; для терминала возврат выполняется сразу после кэширования.
        """
        if self.trace is not None:
            self.trace.start_element(element.Id.GetIdValue(), element.Id)
        if element.Category.IsId(self.io.categories.OST_DuctTerminal):
            coefficient = self.inputs.get_side_hole_coefficient(element)
            self.coefficients[element.Id] = coefficient
            return coefficient
        part_type = element.MEPModel.PartType
        if part_type == self.io.part_types.Elbow:
            coefficient = self.inputs.get_elbow_coefficient(element)
        elif part_type == self.io.part_types.Transition:
            coefficient = self.inputs.get_transition_coefficient(element)
        elif part_type == self.io.part_types.Tee:
            coefficient = self.inputs.get_tee_coefficient(element)
        elif part_type == self.io.part_types.TapAdjustable:
            collector_coefficient = self.inputs.get_collector_joint_coefficient(element)
            if collector_coefficient is not None:
                self.coefficients[element.Id] = collector_coefficient
                return collector_coefficient
            partner = self.inputs.get_tap_partner_if_exists(element)
            if partner:
                # Пара врезок представляет один узел: второй фитинг исключается после расчета пары.
                fitting_2, duct_element = partner
                if self.inputs.is_tap_pair_elbow(element, fitting_2, duct_element):
                    if element.Id in self.inputs.tap_crosses_filtered:
                        coefficient = 0
                    else:
                        coefficient = self.inputs.get_tap_elbow_coefficient(
                            element, fitting_2, duct_element)
                        self.inputs.tap_crosses_filtered.append(fitting_2.Id)
                elif self.inputs.is_tap_elbow(element) or self.inputs.is_tap_elbow(fitting_2):
                    coefficient = self.inputs.get_double_tap_tee_coefficient(
                        element, fitting_2, duct_element)
                else:
                    coefficient = self.inputs.get_tap_cross_coefficient(
                        element, fitting_2, duct_element)
            elif self.inputs.is_tap_elbow(element):
                coefficient = self.inputs.get_tap_elbow_coefficient(element)
            else:
                coefficient = self.inputs.get_tap_tee_coefficient(element)
        elif part_type == self.io.part_types.Cross:
            coefficient = self.inputs.get_cross_coefficient(element)
        else:
            coefficient = 0
        self.coefficients[element.Id] = coefficient
        return coefficient

    def process_method_setup(self, selected_system, method, snapshot_mode=False, snapshot_capture=None):
        """Проверяет сеть, записывает метод и КМС, затем читает критический путь.

        Args:
            selected_system (SelectedSystem): Система и элементы первоначального чтения.
            method (CalculationMethod): Сервер заданного коэффициента и его схема хранения.
            snapshot_mode (bool): При True отсутствие пути вызывает ValueError вместо диалога,
                чтобы экспорт зафиксировал ошибку конкретной системы.

        Returns:
            None. Worksharing-отчет блокирует недоступную сеть до записи. Первая транзакция меняет
            метод, затем RevitIO получает систему и секции заново. Вторая записывает КМС; окончательное
            обновление selected_system выполняется в run.
        """
        if selected_system.elements is None:
            forms.alert('Не найдены элементы в системе.', 'Ошибка', exitscript=True)
        network_elements = self.io.get_fittings_and_accessory(selected_system.elements)
        self.io.editor_report.show_report()
        # Метод записывается отдельно: до чтения критического пути Revit должен завершить транзакцию.
        with revit.Transaction('BIM: Установка метода расчета'):
            for element in network_elements:
                self.io.set_calculation_method(element, method)
        # Объект системы и ее секции читаются заново после изменения метода потерь.
        system = self.doc.GetElement(selected_system.system.Id)
        self.io.get_critical_path(system)
        if not self.io.critical_path_numbers:
            if snapshot_mode:
                raise ValueError('Critical path not found')
            forms.alert('Не найден диктующий путь, проверьте расчетность системы.',
                        'Ошибка', exitscript=True)
        if snapshot_capture is not None:
            snapshot_capture('before_coefficients', system, self.io)
        for element in network_elements:
            if element.InAnyCategory([self.io.categories.OST_DuctFitting,
                                      self.io.categories.OST_DuctTerminal]):
                filtered_count = len(self.inputs.tap_crosses_filtered)
                try:
                    self.coefficients[element.Id] = self.calculate_local_coefficient(element)
                except Exception as error:
                    if self.trace is None or snapshot_mode:
                        raise
                    del self.inputs.tap_crosses_filtered[filtered_count:]
                    self.coefficients.pop(element.Id, None)
                    self._record_element_error(element, 'Расчёт КМС', error)
        # КМС записываются после чтения пути: расчет коэффициентов использует обновленную сеть.
        with revit.Transaction('BIM: Установка коэффициентов'):
            for element in network_elements:
                if element.Id.GetIdValue() in self.element_errors:
                    continue
                if element.InAnyCategory([self.io.categories.OST_DuctFitting,
                                          self.io.categories.OST_DuctAccessory]):
                    self.io.set_coefficient_value(
                        element, method, self.coefficients,
                        write_zero=element.Id in self.inputs.collector_zero_loss_ids)

    def get_network_element_name(self, element):
        """Формирует русское наименование элемента для строки отчета.

        Args:
            element (Element): Элемент критического пути.

        Returns:
            str: Специальное имя из inputs.element_names с добавкой либо название по категории
            и PartType. Для нефитингов добавка выбирается из краткого наименования и марки.
        """
        element_type = element.GetElementType()

        def get_name_addon():
            """Возвращает добавку к имени из параметров экземпляра или типа.

            Returns:
                str: Краткое наименование либо марка; для фитингов добавка не требуется.
            """
            if element.Category.IsId(self.io.categories.OST_DuctFitting):
                return ''
            mark = (element.GetParamValueOrDefault('ADSK_Марка')
                    or element_type.GetParamValueOrDefault('ADSK_Марка', ''))
            short_name = (element.GetParamValueOrDefault('ADSK_Наименование краткое')
                          or element_type.GetParamValueOrDefault('ADSK_Наименование краткое'))
            return short_name or mark or ''

        name_addon = get_name_addon()
        element_name = self.inputs.element_names.get(element.Id)
        if not name_addon:
            name_addon = element_type.GetParamValueOrDefault('ADSK_Марка', '')
        if element_name is not None:
            return element_name + name_addon
        if element.Category.IsId(self.io.categories.OST_DuctCurves):
            return 'Воздуховод'
        if element.Category.IsId(self.io.categories.OST_FlexDuctCurves):
            return 'Гибкий воздуховод'
        if element.Category.IsId(self.io.categories.OST_DuctTerminal):
            return 'Воздухораспределитель' + name_addon
        if element.Category.IsId(self.io.categories.OST_MechanicalEquipment):
            return 'Оборудование ' + name_addon
        if element.Category.IsId(self.io.categories.OST_DuctAccessory):
            return 'Арматура ' + name_addon
        if element.Category.IsId(self.io.categories.OST_DuctFitting):
            if element.MEPModel.PartType == self.io.part_types.Elbow:
                return 'Отвод воздуховода'
            if element.MEPModel.PartType == self.io.part_types.Transition:
                return 'Переход между сечениями'
            if element.MEPModel.PartType == self.io.part_types.Tee:
                return 'Тройник'
            if element.MEPModel.PartType == self.io.part_types.TapAdjustable:
                if self.inputs.is_tap_elbow(element):
                    return 'Отвод'
                return 'Боковое ответвление'
        return 'Неопознанный элемент'

    def get_network_element_coefficient(self, element):
        """Выбирает КМС из параметра элемента или результатов текущего расчета.

        Args:
            element (Element): Элемент сети.

        Returns:
            object: Число, строка '0' для арматуры без параметра либо '-' для воздуховодов.
            Нулевой или отсутствующий параметр фитинга и терминала заменяется рассчитанным КМС.
            Форматирование числа в строку отчета оставлено модулю report.
        """
        coefficient = element.GetParamValueOrDefault(self.io.coefficient_param)
        if element.InAnyCategory([self.io.categories.OST_DuctCurves,
                                  self.io.categories.OST_FlexDuctCurves]):
            if self.trace is not None:
                self.trace.set_coefficient_source('not_applicable', '-', 'Для воздуховода КМС не применяется')
            return '-'
        if coefficient is None and element.InAnyCategory([
                self.io.categories.OST_DuctAccessory,
                self.io.categories.OST_MechanicalEquipment]):
            if self.trace is not None:
                self.trace.set_coefficient_source('fallback', '0', 'Параметр КМС отсутствует; принят 0')
            return '0'
        if ((coefficient is None or coefficient == 0)
                and element.InAnyCategory([self.io.categories.OST_DuctFitting,
                                           self.io.categories.OST_DuctTerminal])):
            coefficient = self.coefficients.get(element.Id, 0)
            if self.trace is not None:
                self.trace.set_coefficient_source(
                    'calculated', coefficient,
                    'Нулевой или отсутствующий параметр заменен результатом текущего расчета')
        elif self.trace is not None:
            self.trace.set_coefficient_source(
                'parameter', coefficient,
                'Общий параметр {}'.format(self.io.coefficient_param))
        return coefficient

    def get_network_element_real_size(self, element, element_type):
        """Определяет площадь живого сечения, используемую для скорости.

        Args:
            element (Element): Элемент сети.
            element_type (ElementType): Тип; параметр сечения ищется после экземпляра.

        Returns:
            float: Площадь в м2. Для тройника и врезки выбирается проходное fp либо ответвление fo
            по сценарию PASS_NAMES; при отсутствии параметра площадь определяется коннекторами.
        """
        if element.Category.IsId(self.io.categories.OST_DuctTerminal):
            return self.inputs.duct_terminals_sizes.get(
                element.Id, self.io.get_element_area(element))
        if element.Category.IsId(self.io.categories.OST_DuctFitting):
            if element.MEPModel.PartType in [self.io.part_types.TapAdjustable, self.io.part_types.Tee]:
                tee_params = self.inputs.cross_tee_params.get(element.Id)
                if tee_params is not None:
                    return tee_params.fp if tee_params.name in PASS_NAMES else tee_params.fo
            return self.io.get_element_area(element)
        size = element.GetParamValueOrDefault(self.io.cross_section_param)
        if not size:
            size = element_type.GetParamValueOrDefault(self.io.cross_section_param)
        if not size:
            size = self.io.get_element_area(element)
        return size

    def get_network_element_flow(self, section, element):
        """Выбирает расход, соответствующий проходу или ответвлению элемента.

        Args:
            section (Section): Текущая секция критического пути.
            element (Element): Элемент сети.

        Returns:
            float: Расход в м3/ч без преобразования к int. Для тройников используются Lp или Lo,
            для терминалов — подготовленное значение либо параметр Revit, для остальных — section.Flow.
        """
        if element.Category.IsId(self.io.categories.OST_DuctFitting):
            if element.MEPModel.PartType in [self.io.part_types.TapAdjustable, self.io.part_types.Tee]:
                tee_params = self.inputs.cross_tee_params.get(element.Id)
                if tee_params is not None:
                    return tee_params.Lp if tee_params.name in PASS_NAMES else tee_params.Lo
        if element.Category.IsId(self.io.categories.OST_DuctTerminal):
            terminal_flow = self.inputs.duct_terminals_flows.get(element.Id)
            if terminal_flow is not None:
                return terminal_flow
            return self.io.terminal_flow_m3_h(element)
        return self.io.flow_m3_h(section.Flow)

    def get_network_element_pressure_drop(self, section, element, density, velocity, coefficient,
                                          length=None):
        """Возвращает потери давления элемента по приоритету доступных источников.

        Args:
            section (Section): Секция Revit; источник потерь для обычных и гибких воздуховодов.
            element (Element): Элемент сети.
            density (float): Плотность воздуха, кг/м3.
            velocity (float): Скорость в живом сечении, м/с.
            coefficient: Безразмерный КМС либо служебное значение '-'.

        Returns:
            float: Потери в Па. Для воздуховода приоритет всегда у GetPressureDrop. Для остальных
            сначала используется ненулевой общий параметр; нулевой параметр принимается, только если
            нет ненулевого КМС. Иначе потери вычисляются по КМС, плотности и скорости. Терминал без
            заданных потерь и без ненулевого КМС получает резервные 10 Па.
        """
        if element.InAnyCategory([self.io.categories.OST_DuctCurves,
                                  self.io.categories.OST_FlexDuctCurves]):
            return self.io.get_duct_pressure_drop_pa(section, element, self.trace, length)
        # Сначала читается заданный параметр; расчет по КМС нужен только при отсутствии его значения.
        pressure_drop = element.GetParamValueOrDefault(self.io.pressure_loss_param)
        has_coefficient = coefficient not in [None, '-'] and float(coefficient) != 0
        if pressure_drop is not None and (pressure_drop != 0 or not has_coefficient):
            if self.trace is not None:
                source = 'Общий параметр {}'.format(self.io.pressure_loss_param)
                self.trace.record_value(
                    'Потери давления', pressure_drop, result_unit='Па', source=source)
            return pressure_drop
        if element.Category.IsId(self.io.categories.OST_DuctTerminal):
            # 10 Па — резервное значение текущего алгоритма, а не прочитанный параметр Revit.
            if has_coefficient:
                result = formulas.pressure_loss_pa(float(coefficient), density, velocity)
            else:
                result = 10
                if self.trace is not None:
                    self.trace.record_value(
                        'Потери давления терминала', result, result_unit='Па',
                        source='Значение по умолчанию текущего алгоритма',
                        detail='Нет заданных потерь и ненулевого КМС')
                return result
        elif element.InAnyCategory([self.io.categories.OST_DuctFitting,
                                    self.io.categories.OST_DuctAccessory,
                                    self.io.categories.OST_MechanicalEquipment]):
            result = formulas.pressure_loss_pa(float(coefficient), density, velocity)
        else:
            if self.trace is not None:
                self.trace.record_value(
                    'Резервные потери давления', 0, result_unit='Па',
                    source='Значение по умолчанию текущего алгоритма',
                    detail='Неподдерживаемая категория элемента')
            return 0
        if self.trace is not None:
            self.trace.record(
                'Потери давления по КМС', 'Δp = ζ*ρ*v²/2',
                'Δp = {0}*{1}*{2}²/2 = {3} Па'.format(
                    number_text(coefficient), number_text(density), number_text(velocity),
                    number_text(result)),
                [legend_item('ζ', coefficient, '—', 'Коэффициент местного сопротивления'),
                 legend_item('ρ', density, 'кг/м³', 'Плотность воздуха'),
                 legend_item('v', velocity, 'м/с', 'Скорость в живом сечении')],
                result, source='Собственная формула расчета', result_unit='Па')
        return result

    def prepare_section_elements(self, section):
        """Получает элементы секции и упорядочивает их для построения отчета.

        Args:
            section (Section): Секция критического пути.

        Returns:
            list: Сначала терминалы, затем гибкие и обычные воздуховоды, фитинги и прочие элементы;
            внутри одинакового ранга порядок задается UniqueId. Повторы пропускаются через
            passed_elements.
        """
        def sort_key(element):
            """Возвращает приоритет категории для сортировки внутри секции.

            Args:
                element (Element): Элемент секции.

            Returns:
                int: 0 для терминала, 1 для гибкого и 2 для обычного воздуховода,
                3 для фитинга, 4 для остальных категорий."""
            if element.Category.IsId(self.io.categories.OST_DuctTerminal):
                return 0
            if element.Category.IsId(self.io.categories.OST_FlexDuctCurves):
                return 1
            if element.Category.IsId(self.io.categories.OST_DuctCurves):
                return 2
            if element.Category.IsId(self.io.categories.OST_DuctFitting):
                return 3
            return 4

        segment_elements = []
        for element_id in section.GetElementIds():
            # Фитинги и терминалы могут входить в несколько секций, но учитываются один раз.
            if element_id in self.passed_elements:
                continue
            element = self.doc.GetElement(element_id)
            if not element.Category.IsId(self.io.categories.OST_DuctCurves):
                self.passed_elements.append(element_id)
            segment_elements.append(element)
        segment_elements.sort(key=lambda e: (sort_key(e), e.UniqueId))
        return segment_elements

    def pass_data_filter(self, element, section):
        """Проверяет, должен ли элемент попасть в расчетную строку отчета.

        Args:
            element (Element): Проверяемый элемент секции.
            section (Section): Секция, по расходу которой проверяется обычный воздуховод.

        Returns:
            bool: False для заглушек, соединений, воздуховодов с нулевым расходом и второго
            элемента уже обработанной пары врезок; иначе True.
        """
        if (element.Category.IsId(self.io.categories.OST_DuctFitting)
                and element.MEPModel.PartType in [self.io.part_types.Cap, self.io.part_types.Union]):
            return False
        if (element.Category.IsId(self.io.categories.OST_DuctCurves)
                and self.get_network_element_flow(section, element) == 0):
            return False
        return element.Id not in self.inputs.tap_crosses_filtered

    def form_raw_data_list(self, system, density, output, snapshot_mode=False):
        """Формирует точные строки элементов критического пути и записи снимка.

        Args:
            system (MechanicalSystem): Актуальная система после транзакций.
            density (float): Плотность воздуха, кг/м3.
            output: Объект pyRevit с linkify; в PlainOutput снимка ссылка заменяется строкой Id.
            snapshot_mode (bool): Прерывает экспорт при ошибке элемента.

        Returns:
            list: Строки [номер, имя, длина_м, площадь_м2, расход_м3_ч, скорость_м_с, КМС,
            потери_Па, накопленные_потери, ссылка]. Номер и накопленные потери заполняются позже
            в report. Здесь значения не округляются, чтобы точность не потерялась до суммирования.
        """
        data = []
        critical_path_numbers = list(system.GetCriticalPathSectionNumbers())
        if system.SystemType == self.io.duct_system_types.SupplyAir:
            critical_path_numbers.reverse()
        for number in critical_path_numbers:
            section = system.GetSectionByNumber(number)
            for element in self.prepare_section_elements(section):
                element_id = element.Id.GetIdValue()
                if element_id in self.element_errors:
                    self.path_element_ids.append(element_id)
                    continue
                try:
                    if self.pass_data_filter(element, section):
                        data.append(self._calculate_report_row(element, section, density, output))
                        self.path_element_ids.append(element_id)
                except Exception as error:
                    if self.trace is None or snapshot_mode:
                        raise
                    self._record_element_error(element, 'Расчёт потерь давления', error)
                    self.path_element_ids.append(element_id)
        return data

    def _calculate_report_row(self, element, section, density, output):
        if self.trace is not None:
            self.trace.start_element(element.Id.GetIdValue(), element.Id)
        element_type = element.GetElementType()
        length = self.io.get_segment_length_m(section, element.Id)
        coefficient = self.get_network_element_coefficient(element)
        real_size = self.get_network_element_real_size(element, element_type)
        flow = self.get_network_element_flow(section, element)
        # Скорость и давление остаются с полной точностью до накопления итогов в report.
        velocity = formulas.velocity_m_s(flow, real_size)
        name = self.get_network_element_name(element)
        if self.trace is not None:
            self.trace.set_values(
                name=name, section_number=section.Number, length_m=length,
                area_m2=real_size, flow_m3_h=flow, velocity_m_s=velocity,
                coefficient=coefficient)
            self.trace.record(
                'Скорость в живом сечении', 'v = L/(3600*F)',
                'v = {0}/(3600*{1}) = {2} м/с'.format(
                    number_text(flow), number_text(real_size), number_text(velocity)),
                [legend_item('L', flow, 'м³/ч', 'Объемный расход воздуха'),
                 legend_item('F', real_size, 'м²', 'Площадь живого сечения'),
                 legend_item('3600', 3600, 'с/ч', 'Перевод расхода в м³/с'),
                 legend_item('v', velocity, 'м/с', 'Средняя скорость воздуха')],
                velocity, source='Собственная формула расчета', result_unit='м/с')
        pressure_drop = self.get_network_element_pressure_drop(
            section, element, density, velocity, coefficient, length)
        if self.trace is not None:
            self.trace.set_values(pressure_drop_pa=pressure_drop)
        report_element_id = (element.Id.GetIdValue() if self.trace is not None
                             else output.linkify(element.Id))
        self.snapshot_records.append({
            'section_number': section.Number,
            'element_unique_id': element.UniqueId,
            'element_id': element.Id.GetIdValue(),
            'name': name,
            'length_m': length,
            'area_m2': real_size,
            'flow_m3_h': flow,
            'velocity_m_s': velocity,
            'coefficient': coefficient,
            'pressure_drop_pa': pressure_drop
        })
        return [0, name, length, real_size, flow, velocity,
                coefficient, pressure_drop, 0, report_element_id]

    def run(self, selected_system, output, snapshot_mode=False, trace=False, snapshot_capture=None):
        """Выполняет настройку Revit, расчет критического пути и подготовку отчета.

        Args:
            selected_system (SelectedSystem): Одна выбранная система воздуховодов.
            output: Объект вывода pyRevit или PlainOutput при экспорте снимка.
            snapshot_mode (bool): Переключает отсутствие пути с диалога на исключение.

        Returns:
            CalculationResult: Точные исходные строки, сгруппированный и отформатированный отчеты,
            итоги, КМС и состояние вспомогательных объектов. Метод сам не откатывает транзакции:
            обычный запуск сохраняет запись параметров, а экспорт оборачивает run в TransactionGroup
            и выполняет RollBack после сохранения ожидаемого результата.
        """
        self._reset_run()
        if trace:
            self.trace = CalculationTrace()
            self.inputs.trace = self.trace
        self.io.setup_params()
        method = self.io.get_loss_methods()
        if method is None:
            raise ValueError('Specified coefficient calculation server not found')
        self.process_method_setup(selected_system, method, snapshot_mode, snapshot_capture)
        # Обе транзакции завершены: теперь нужен новый DuctNetwork и новый объект системы.
        selected_system = self.io.refresh_system(selected_system)
        system = self.doc.GetElement(selected_system.system.Id)
        density = self.io.density_kg_m3()
        if snapshot_capture is not None:
            snapshot_capture('after_coefficients', system, self.io)
        raw_data = self.form_raw_data_list(system, density, output, snapshot_mode=snapshot_mode)
        # Копии строк защищают raw_data от сортировки и объединения; display_data округляется отдельно.
        report_rows = [list(row) for row in raw_data]
        row_element_ids = []
        if self.trace is None:
            report_data = report.prepare_data_to_demonstration(report_rows)
        else:
            report_data = report.prepare_data_to_demonstration(
                report_rows,
                element_ids=[record['element_id'] for record in self.snapshot_records],
                row_element_ids=row_element_ids)
        display_data = report.format_report(report_data)
        if self.element_errors:
            failed_names = {element_id: self.trace.elements[element_id]['values']['name']
                            for element_id in self.element_errors}
            report.place_failed_rows(display_data, row_element_ids,
                                     self.path_element_ids, failed_names)
        return CalculationResult(selected_system, density, raw_data, report_data,
                                 display_data, self.snapshot_records,
                                 self.coefficients, self.inputs, self.io,
                                 self.trace, row_element_ids, self.element_errors)
