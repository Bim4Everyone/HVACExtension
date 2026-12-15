# -*- coding: utf-8 -*-
"""Подготовка исходных данных для расчёта аэродинамических коэффициентов.

В тройниках и крестовинах различаются ствол (общий поток, ``Lc``, ``fc``),
проход (``Lp``, ``fp``) и ответвление (``Lo``, ``fo``). Расходы задаются в
м³/ч, площади — в м², линейные размеры — в мм, если прямо не указаны внутренние
единицы Revit. Углы в расчётных методах выражаются в градусах.

Геометрические оси коннекторов служат для поиска противоположных концов и
проверки формы соединения. Они не задают направление движения воздуха: сторона
потока определяется направлением коннектора, типом системы и положением элемента
на упорядоченном критическом пути.
"""
import math

try:
    import clr
except ImportError:
    pass
else:
    clr.AddReference('RevitAPI')
    clr.AddReference('RevitAPIUI')
    clr.AddReference('dosymep.Revit.dll')
    clr.AddReference('dosymep.Bim4Everyone.dll')
    import dosymep
    clr.ImportExtensions(dosymep.Revit)
    clr.ImportExtensions(dosymep.Bim4Everyone)

import formulas


class MulticonElementCharacteristic(object):
    """Хранит расходы, площади и расчётное имя тройника или крестовины."""

    def __init__(self, Lo, Lc, Lp, fo, fc, fp, name):
        """
        Инициализирует характеристики сложного фитинга.

        Args:
            Lo (float): Расход в выбранном ответвлении, м³/ч.
            Lc (float): Расход в стволе до разделения или после слияния, м³/ч.
            Lp (float): Расход в проходе после разделения или до слияния, м³/ч.
            fo (float): Площадь выбранного ответвления, м².
            fc (float): Площадь ствола, м².
            fp (float): Площадь прохода, м².
            name (str): Имя расчётного случая из модуля ``formulas``.
        """
        self.name = name
        self.Lo = Lo
        self.Lc = Lc
        self.Lp = Lp
        self.fo = fo
        self.fc = fc
        self.fp = fp


class CalculationInputPreparer(object):
    """Определяет расчётные роли элементов и готовит аргументы формул.

    Объект не рассчитывает сеть заново, а приводит данные Revit к единой схеме:
    вход/выход, ствол/проход/ответвление, расходы в м³/ч и площади в м².
    Критический путь упорядочен по ходу расчёта, поэтому его позиции также
    используются для однозначного выбора диктующего направления.
    """

    TEE_SUPPLY_PASS_NAME = formulas.TEE_SUPPLY_PASS_NAME

    def __init__(self, doc_or_io, uidoc=None, view=None):
        """
        Создаёт подготовитель данных поверх Revit API или готового адаптера.

        Args:
            doc_or_io: Документ Revit либо объект с интерфейсом ``RevitIO``.
            uidoc: Активный UI-документ; нужен при передаче документа Revit.
            view: Активный вид; нужен при передаче документа Revit.
        """
        if uidoc is None and view is None:
            self.api = doc_or_io
        else:
            from revit_io import RevitIO
            self.api = RevitIO(doc_or_io, uidoc, view)
        self.tap_crosses_filtered = []
        self.collector_zero_loss_ids = set()
        self.duct_terminals_flows = {}
        self.duct_terminals_sizes = {}
        self.element_names = {}
        self.cross_tee_params = {}
        self._critical_path_positions = None
        self._tap_flow_calculators = {}
        self.trace = None

    def _formula(self, function, *args):
        return formulas.call_with_trace(function, args, self.trace)

    @property
    def system(self):
        """Возвращает текущую систему воздуховодов."""
        return self.api.system

    @system.setter
    def system(self, value):
        self.api.system = value
        self._reset_system_stage()

    @property
    def system_is_supply(self):
        """Возвращает ``True`` для приточной и ``False`` для вытяжной системы."""
        return self.api.system_is_supply

    @system_is_supply.setter
    def system_is_supply(self, value):
        self.api.system_is_supply = value

    @property
    def critical_path_numbers(self):
        """Возвращает упорядоченные номера секций критического пути."""
        return self.api.critical_path_numbers

    @critical_path_numbers.setter
    def critical_path_numbers(self, value):
        self.api.critical_path_numbers = value
        self._critical_path_positions = None

    def _reset_system_stage(self):
        """Сбрасывает кеши, зависящие от выбранной системы и её пути."""
        self._critical_path_positions = None
        self._tap_flow_calculators = {}

    def get_critical_path(self, system):
        """
        Загружает критический путь системы и очищает производные кеши.

        Args:
            system: Система воздуховодов Revit.
        """
        self.api.get_critical_path(system)
        self._reset_system_stage()

    def _get_critical_path_position(self, element):
        """
        Возвращает порядковую позицию элемента на критическом пути.

        Позиция — это индекс секции в ``critical_path_numbers``, а не геометрическая
        координата. Если элемент встретился в нескольких секциях, сохраняется его
        первая позиция: именно она участвует в разрешении равнозначных вариантов.

        Args:
            element: Элемент системы.

        Returns:
            int или None: Позиция на пути; ``None``, если элемента там нет.
        """
        if hasattr(self.api, 'get_critical_path_position'):
            return self.api.get_critical_path_position(element.Id)
        if self._critical_path_positions is None:
            self._critical_path_positions = {}
            for position, number in enumerate(self.critical_path_numbers):
                section = self.system.GetSectionByNumber(number)
                for element_id in section.GetElementIds():
                    self._critical_path_positions.setdefault(element_id, position)
        return self._critical_path_positions.get(element.Id)

    def _first_on_critical_path(self, elements):
        """
        Находит элемент, раньше остальных встречающийся на критическом пути.

        Args:
            elements (list): Кандидаты в заранее заданном порядке приоритета.

        Returns:
            int или None: Индекс кандидата в исходном списке. При одинаковой
            позиции секции выигрывает более ранний элемент списка; если ни один
            кандидат не принадлежит пути, возвращается ``None``.
        """
        candidates = []
        for priority, element in enumerate(elements):
            position = self._get_critical_path_position(element)
            if position is not None:
                candidates.append((position, priority))
        # Второй член кортежа сохраняет порядок вызывающего метода при ничьей.
        return min(candidates)[1] if candidates else None

    def _get_tap_flow_calculator(self, duct, additional_branches=None):
        """
        Возвращает кешированный расчётчик локальных расходов воздуховода.

        Дополнительные ответвления входят в ключ кеша: например, вторая сторона
        крестовины должна изменять расход той же позиции, а не другого воздуховода.

        Args:
            duct: Магистральный воздуховод.
            additional_branches (list, optional): Дополнительные врезки или
                терминалы, которые нужно учесть в балансе.

        Returns:
            TapDuctFlowCalculator: Расчётчик пар расходов ``(Lc, Lp)`` в м³/ч.
        """
        additional_branches = additional_branches or []
        branch_ids = tuple(sorted(branch.Id.GetIdValue() for branch in additional_branches))
        key = duct.Id.GetIdValue(), branch_ids
        if key not in self._tap_flow_calculators:
            self._tap_flow_calculators[key] = TapDuctFlowCalculator(
                self, duct, additional_branches=additional_branches)
        return self._tap_flow_calculators[key]

    def get_connectors(self, element):
        """Возвращает коннекторы элемента через используемый адаптер Revit."""
        return self.api.get_connectors(element)

    def get_connector_data_instances(self, element):
        """
        Возвращает данные коннекторов с расходами, сечениями и направлениями.

        Args:
            element: Элемент системы воздуховодов.

        Returns:
            list: Объекты данных коннекторов; расходы в м³/ч, площади в м²,
            линейные размеры в мм.
        """
        return self.api.get_connector_data_instances(element)

    def get_element_area(self, element):
        """
        Возвращает расчётную площадь сечения элемента или коннектора.

        Args:
            element: Элемент Revit, коннектор или его данные.

        Returns:
            float: Площадь сечения, м².
        """
        return self.api.get_element_area(element)

    def get_element_sections_flows(self, element, return_terminal_flow=True):
        """
        Собирает расходы секций, к которым относится элемент.

        Args:
            element: Элемент системы.
            return_terminal_flow (bool): Для терминала при ``True`` возвращать его
                собственный расход, при ``False`` — расходы связанных секций.

        Returns:
            list: Расходы в м³/ч.
        """
        return self.api.get_element_sections_flows(element, return_terminal_flow)

    def find_input_output_connector(self, element):
        """
        Определяет входной и выходной коннекторы по направлению потока.

        У терминала один коннектор выполняет обе роли. У воздуховода торцы
        ранжируются по расходу, поскольку боковые ответвления меняют расход по
        длине; тип системы задаёт, какой торец считать входом. У прочих элементов
        используются активные направления ``In`` и ``Out``. Сосед на критическом
        пути имеет приоритет, затем учитываются больший расход и большая площадь.

        Args:
            element: Элемент, через который проходит воздух.

        Returns:
            tuple: Пара ``(input_connector, output_connector)``.

        Raises:
            ValueError: Если у воздуховода меньше двух концов или у фитинга не
                найдены активные вход и выход.
        """
        connectors = self.get_connector_data_instances(element)
        if element.Category.IsId(self.api.categories.OST_DuctTerminal):
            return connectors[0], connectors[0]

        def geometry_key(connector):
            origin = connector.connector_element.Origin
            return origin.X, origin.Y, origin.Z, connector.connector_element.Id

        if element.Category.IsId(self.api.categories.OST_DuctCurves):
            ranked = sorted(connectors, key=lambda c: (-c.flow, geometry_key(c)))
            if len(ranked) < 2:
                raise ValueError('Duct must have two end connectors')
            if self.system.SystemType == self.api.duct_system_types.SupplyAir:
                return ranked[0], ranked[-1]
            return ranked[-1], ranked[0]

        def rank(connector):
            on_path = (connector.connected_element is not None
                       and self._get_critical_path_position(connector.connected_element) is not None)
            return not on_path, -connector.flow, -connector.area, geometry_key(connector)

        inputs = [c for c in connectors
                  if c.flow > 0 and c.direction == self.api.flow_directions.In]
        outputs = [c for c in connectors
                   if c.flow > 0 and c.direction == self.api.flow_directions.Out]
        if not inputs or not outputs:
            raise ValueError('Cannot find active inlet/outlet for element {0}'.format(
                element.Id.GetIdValue()))
        # Координаты и Id разрешают только оставшуюся ничью; направлением потока
        # они не являются и не могут заменить In/Out или критический путь.
        return min(inputs, key=rank), min(outputs, key=rank)

    def is_rectangular(self, element):
        """
        Проверяет прямоугольную форму сечения.

        Args:
            element: Элемент, коннектор или данные коннектора.

        Returns:
            bool: ``True`` для прямоугольного сечения.
        """
        return self.api.is_rectangular(element)

    def remember_element_name(self, element, base_name, connector_data_elements, length=None, angle=None):
        """
        Формирует и сохраняет имя элемента с размерами, длиной и углом.

        Args:
            element: Рассчитываемый элемент.
            base_name (str): Название расчётного случая.
            connector_data_elements (list): Коннекторы, размеры которых войдут в
                имя; диаметр и стороны указываются в мм.
            length (float, optional): Дополнительная длина для подписи.
            angle (float, optional): Фактический угол в градусах; в подписи он
                округляется вверх до ближайшего значения из 30, 45, 60 и 90°.
        """
        size_parts = []
        for connector in sorted(connector_data_elements,
                                key=lambda c: (c.connector_element.Origin.X,
                                               c.connector_element.Origin.Y,
                                               c.connector_element.Origin.Z,
                                               c.connector_element.Id)):
            if connector.radius:
                size_parts.append(str(int(connector.radius * 2)))
            else:
                size_parts.append('{0}x{1}'.format(int(connector.width), int(connector.height)))
        size = '-'.join(size_parts)
        if length:
            base_name += ', ' + str(length)
        if angle is not None:
            if angle <= 30:
                angle_value = 30
            elif angle <= 45:
                angle_value = 45
            elif angle <= 60:
                angle_value = 60
            else:
                angle_value = 90
            base_name += ' {0}°'.format(angle_value)
        self.element_names[element.Id] = base_name + ' ' + size

    def calculate_coefficient(self, tee_type_name, Lo, Lp, Lc, fp, fo, fc):
        """
        Передаёт подготовленные параметры в формулу тройника или крестовины.

        Args:
            tee_type_name (str): Имя расчётного случая.
            Lo (float): Расход ответвления, м³/ч.
            Lp (float): Расход прохода, м³/ч.
            Lc (float): Расход ствола, м³/ч.
            fp (float): Площадь прохода, м².
            fo (float): Площадь ответвления, м².
            fc (float): Площадь ствола, м².

        Returns:
            float: Коэффициент местного сопротивления.
        """
        return self._formula(formulas.calculate_tee_coefficient,
                             tee_type_name, Lo, Lp, Lc, fp, fo, fc)

    def _get_angle_between_connectors(self, element, connector_1, connector_2):
        """
        Вычисляет угол между геометрическими осями двух коннекторов.

        Векторы направлены от точки вставки элемента к центрам коннекторов.
        Это геометрия фитинга, а не векторы скорости воздуха.

        Args:
            element: Фитинг с точкой вставки ``Location.Point``.
            connector_1: Данные первого коннектора.
            connector_2: Данные второго коннектора.

        Returns:
            float: Угол между осями в градусах.
        """
        input_origin = connector_1.connector_element.Origin
        output_origin = connector_2.connector_element.Origin
        location = element.Location.Point
        vec_input_location = input_origin - location
        vec_output_location = output_origin - location
        dot_product = vec_input_location.DotProduct(vec_output_location)
        norm1 = vec_input_location.GetLength()
        norm2 = vec_output_location.GetLength()
        # Ограничение косинуса исключает ошибку acos из-за округления координат.
        cosine = max(-1.0, min(1.0, dot_product / (norm1 * norm2)))
        return math.degrees(math.acos(cosine))

    def get_tap_partner_if_exists(self, element):
        """
        Ищет парную боковую врезку на том же магистральном воздуховоде.

        Врезки считаются парными, если линия между их точками подключения
        перпендикулярна оси воздуховода с допуском 10°. Проверка основана на
        геометрии; магистральная сторона исходной врезки выбирается по направлению
        потока: вход для притока и выход для вытяжки.

        Args:
            element: Исходная врезка.

        Returns:
            tuple или None: ``(партнёрская_врезка, воздуховод)`` либо ``None``,
            если подходящей пары нет.
        """
        def angle_between_vectors(v1, v2):
            dot = v1.DotProduct(v2)
            len1 = v1.GetLength()
            len2 = v2.GetLength()
            if len1 == 0 or len2 == 0:
                return None
            return math.acos(max(min(dot / (len1 * len2), 1), -1))

        def find_right_angle_pair(tap_xyz, con_xyz, duct_connectors, tolerance_deg=10):
            if len(duct_connectors) != 2:
                return None
            base_vec = duct_connectors[1].Origin - duct_connectors[0].Origin
            angle_rad = angle_between_vectors(con_xyz - tap_xyz, base_vec)
            if angle_rad is None:
                return None
            if abs(math.degrees(angle_rad) - 90) <= tolerance_deg:
                return con_xyz
            return None

        input_connector, output_connector = self.find_input_output_connector(element)
        if self.system.SystemType == self.api.duct_system_types.SupplyAir:
            tap_to_duct_connector = input_connector
            duct_element = input_connector.connected_element
        else:
            tap_to_duct_connector = output_connector
            duct_element = output_connector.connected_element
        duct_connectors = self.get_connectors(duct_element)
        tap_xyz = tap_to_duct_connector.connector_element.Origin
        for connector in duct_element.ConnectorManager.Connectors:
            skip_connector = False
            owner = None
            for ref_connector in connector.AllRefs:
                if ref_connector.Owner.Id == element.Id:
                    skip_connector = True
                    break
                owner = ref_connector.Owner
            if skip_connector:
                # Соединение с самой исходной врезкой не может быть её партнёром.
                continue
            if owner is not None and find_right_angle_pair(tap_xyz, connector.Origin, duct_connectors):
                flow_calculator = self._get_tap_flow_calculator(duct_element)
                if (flow_calculator.is_capped_collector()
                        and flow_calculator._is_flow_source(owner)
                        and self.get_side_to_side_pair(duct_element) is None):
                    continue
                return owner, duct_element
        return None

    def get_double_tap_tee_coefficient(self, element_1, element_2, duct):
        """
        Рассчитывает КМС тройника, образованного двумя парными врезками.

        Обе ветви занимают одну позицию на магистрали и совместно уменьшают её
        расход, поэтому используется разделение для притока или слияние для
        вытяжки. Диктующее ответвление выбирается по критическому пути; если обе
        ветви находятся в одной секции, приоритет у ``element_1``. Вне пути
        выбирается ветвь с большим расходом.

        Args:
            element_1: Первая врезка.
            element_2: Парная врезка на противоположной стороне.
            duct: Воздуховод, к которому подключены обе врезки.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        input_connector_1, output_connector_1 = self.find_input_output_connector(element_1)
        input_connector_2, output_connector_2 = self.find_input_output_connector(element_2)
        if self.system.SystemType != self.api.duct_system_types.SupplyAir:
            duct = output_connector_1.connected_element
            branch_duct_1 = input_connector_1.connected_element
            branch_duct_2 = input_connector_2.connected_element
        else:
            duct = input_connector_1.connected_element
            branch_duct_1 = output_connector_1.connected_element
            branch_duct_2 = output_connector_2.connected_element
        flow_calculator = self._get_tap_flow_calculator(duct)
        branch_flow_1 = flow_calculator.branch_flow_for_coefficient(element_1, branch_duct_1)
        branch_flow_2 = flow_calculator.branch_flow_for_coefficient(element_2, branch_duct_2)
        # Парные врезки вычитаются одной станцией: Lc и Lp относятся к участкам
        # непосредственно до и после обеих ветвей, а не к воздуховоду в целом.
        common_flow, pass_flow = flow_calculator.get_flows(element_1)
        first_path_element = self._first_on_critical_path([branch_duct_1, branch_duct_2])
        branch_1_critical = first_path_element == 0
        branch_2_critical = first_path_element == 1
        result_name = (formulas.TEE_SUPPLY_SEPARATION_NAME if self.system_is_supply
                       else formulas.TEE_EXHAUST_MERGER_NAME)
        common_area = self.get_element_area(duct)
        pass_area = common_area
        branch_area_1 = self.get_element_area(input_connector_1)
        branch_area_2 = self.get_element_area(input_connector_2)
        if branch_1_critical or (not branch_2_critical and branch_flow_1 > branch_flow_2):
            branch_area = branch_area_1
            branch_flow = branch_flow_1
        else:
            branch_area = branch_area_2
            branch_flow = branch_flow_2
        if element_1.Id not in self.tap_crosses_filtered and element_2.Id not in self.tap_crosses_filtered:
            # Второй элемент уже учтён в характеристиках первого и не должен
            # повторно попасть в отчёт как самостоятельный фитинг.
            self.tap_crosses_filtered.append(element_2.Id)
        connector_data_1 = self.get_connector_data_instances(element_1)
        connector_data_2 = self.get_connector_data_instances(element_2)
        connector_data_duct = self.get_connector_data_instances(duct)
        self.cross_tee_params[element_1.Id] = MulticonElementCharacteristic(
            branch_flow, common_flow, pass_flow, branch_area, common_area, pass_area, result_name)
        self.remember_element_name(element_1, result_name,
                                   [connector_data_1[0], connector_data_2[0], connector_data_duct[0]])
        return self.calculate_coefficient(
            result_name, branch_flow, pass_flow, common_flow, pass_area, branch_area, common_area)

    def get_tap_cross_coefficient(self, element_1, element_2, duct):
        """
        Рассчитывает КМС крестовины из двух боковых элементов и воздуховода.

        Элементами могут быть врезки или боковые терминалы. Расчётная сторона
        выбирается по упорядоченному критическому пути: сначала магистраль, затем
        ответвления в порядке их передачи. Если ни один элемент не входит в путь,
        сторона определяется сравнением расходов ответвлений и прохода. При
        почти нулевом проходе весь расход уходит в ветви, и применяется случай
        разделения/слияния вместо проходной крестовины.

        Args:
            element_1: Первая врезка или терминал.
            element_2: Вторая врезка или терминал.
            duct: Общий магистральный воздуховод.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        input_connector_1, output_connector_1 = self.find_input_output_connector(element_1)
        input_connector_2, output_connector_2 = self.find_input_output_connector(element_2)
        is_supply_air = self.system.SystemType == self.api.duct_system_types.SupplyAir
        duct = input_connector_1.connected_element if is_supply_air else output_connector_1.connected_element

        def get_branch_duct(element, input_element, output_element):
            if element.Category.IsId(self.api.categories.OST_DuctTerminal):
                return element
            return output_element if is_supply_air else input_element

        branch_duct_1 = get_branch_duct(element_1, input_connector_1.connected_element,
                                       output_connector_1.connected_element)
        branch_duct_2 = get_branch_duct(element_2, input_connector_2.connected_element,
                                       output_connector_2.connected_element)
        duct_connectors = self.get_connectors(duct)
        flow_calculator = self._get_tap_flow_calculator(duct, additional_branches=[element_2])
        branch_flow_1 = flow_calculator.branch_flow_for_coefficient(element_1, branch_duct_1)
        branch_flow_2 = flow_calculator.branch_flow_for_coefficient(element_2, branch_duct_2)
        # Вторая ветвь передаётся явно, чтобы обе стороны крестовины попали в
        # одну станцию и получили одинаковые расходы до и после узла.
        common_flow, pass_flow = flow_calculator.get_flows(element_1)
        first_path_element = self._first_on_critical_path([duct, branch_duct_1, branch_duct_2])
        duct_critical = first_path_element == 0
        branch_1_critical = first_path_element == 1
        branch_2_critical = first_path_element == 2
        is_rectangular = self.is_rectangular(duct_connectors[0])
        name_map = {
            True: {
                'PASS': {True: formulas.CROSS_SUPPLY_PASS_RECT_NAME,
                         False: formulas.CROSS_SUPPLY_PASS_ROUND_NAME},
                'BRANCH': {True: formulas.CROSS_SUPPLY_BRANCH_RECT_NAME,
                           False: formulas.CROSS_SUPPLY_BRANCH_ROUND_NAME}
            },
            False: {
                'PASS': {True: formulas.CROSS_EXHAUST_PASS_RECT_NAME,
                         False: formulas.CROSS_EXHAUST_PASS_ROUND_NAME},
                'BRANCH': {True: formulas.CROSS_EXHAUST_BRANCH_RECT_NAME,
                           False: formulas.CROSS_EXHAUST_BRANCH_ROUND_NAME}
            }
        }
        if duct_critical:
            kind = 'PASS'
        elif branch_1_critical or branch_2_critical:
            kind = 'BRANCH'
        else:
            kind = 'BRANCH' if (branch_flow_1 > pass_flow or branch_flow_2 > pass_flow) else 'PASS'
        if pass_flow <= 0.01:
            # При Lp <= 0,01 м³/ч проход фактически закрыт потоком в ветви;
            # обычная проходная зависимость для этого предельного случая не нужна.
            result_name = (formulas.TEE_SUPPLY_SEPARATION_NAME if self.system_is_supply
                           else formulas.TEE_EXHAUST_MERGER_NAME)
        else:
            result_name = name_map[self.system_is_supply][kind][is_rectangular]
        common_area = self.get_element_area(duct)
        pass_area = common_area
        branch_area_1 = self.get_element_area(input_connector_1)
        branch_area_2 = self.get_element_area(input_connector_2)
        if branch_1_critical or (not branch_2_critical and branch_flow_1 > branch_flow_2):
            branch_area = branch_area_1
            branch_flow = branch_flow_1
        else:
            branch_area = branch_area_2
            branch_flow = branch_flow_2
        if element_1.Id not in self.tap_crosses_filtered and element_2.Id not in self.tap_crosses_filtered:
            self.tap_crosses_filtered.append(element_2.Id)
        connector_data_1 = self.get_connector_data_instances(element_1)
        connector_data_2 = self.get_connector_data_instances(element_2)
        connector_data_duct = self.get_connector_data_instances(duct)
        self.cross_tee_params[element_1.Id] = MulticonElementCharacteristic(
            branch_flow, common_flow, pass_flow, branch_area, common_area, pass_area, result_name)
        self.remember_element_name(element_1, result_name,
                                   [connector_data_1[0], connector_data_2[0],
                                    connector_data_duct[0], connector_data_duct[0]])
        return self.calculate_coefficient(
            result_name, branch_flow, pass_flow, common_flow, pass_area, branch_area, common_area)

    def get_cross_coefficient(self, element):
        """
        Определяет роли коннекторов крестовины и рассчитывает её КМС.

        Стволом становится коннектор с наибольшим расходом. Проход ищется на
        противоположной геометрической оси, при угле 180° с допуском 5°, а два
        оставшихся коннектора считаются ответвлениями. Какой именно расчётный
        случай выбрать, определяет не геометрия, а совпадение прохода или ветви
        с выходом для притока и со входом для вытяжки.

        Args:
            element: Крестовина.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        connector_data_instances = self.get_connector_data_instances(element)
        body_connector = max(connector_data_instances, key=lambda c: c.flow)
        other_connectors = [c for c in connector_data_instances if c != body_connector]
        pass_connector = next(
            (connector for connector in other_connectors
             if abs(self._get_angle_between_connectors(element, body_connector, connector) - 180) <= 5),
            None)
        excluded_ids = {body_connector.connector_element.Id, pass_connector.connector_element.Id}
        branch_connectors = [c for c in connector_data_instances
                             if c.connector_element.Id not in excluded_ids]
        branch_connector_1 = branch_connectors[0] if branch_connectors else None
        branch_connector_2 = branch_connectors[1] if len(branch_connectors) > 1 else None
        input_connector, output_connector = self.find_input_output_connector(element)
        common_flow = body_connector.flow
        common_area = body_connector.area
        pass_flow = pass_connector.flow
        pass_area = pass_connector.area
        cross_name = None
        branch_flow = None
        branch_area = None
        if self.system_is_supply:
            if pass_connector.connector_element.Id == output_connector.connector_element.Id:
                # Поток продолжается по проходу; для второй ветви в отчёт
                # передаём большее из двух оставшихся ответвлений.
                cross_name = (formulas.CROSS_SUPPLY_PASS_RECT_NAME
                              if self.is_rectangular(input_connector)
                              else formulas.CROSS_SUPPLY_PASS_ROUND_NAME)
                main_branch = max([branch_connector_1, branch_connector_2], key=lambda c: c.flow)
                branch_flow = main_branch.flow
                branch_area = main_branch.area
            if branch_connector_1.connector_element.Id == output_connector.connector_element.Id:
                cross_name = (formulas.CROSS_EXHAUST_BRANCH_RECT_NAME
                              if self.is_rectangular(input_connector)
                              else formulas.CROSS_EXHAUST_BRANCH_ROUND_NAME)
                branch_flow = branch_connector_1.flow
                branch_area = branch_connector_1.area
            if branch_connector_2.connector_element.Id == output_connector.connector_element.Id:
                cross_name = (formulas.CROSS_EXHAUST_BRANCH_RECT_NAME
                              if self.is_rectangular(input_connector)
                              else formulas.CROSS_EXHAUST_BRANCH_ROUND_NAME)
                branch_flow = branch_connector_2.flow
                branch_area = branch_connector_2.area
        else:
            # На вытяжке расчётный путь идёт навстречу физическому слиянию,
            # поэтому роль выбранной ветви проверяется через входной коннектор.
            if pass_connector.connector_element.Id == input_connector.connector_element.Id:
                cross_name = (formulas.CROSS_EXHAUST_PASS_RECT_NAME
                              if self.is_rectangular(input_connector)
                              else formulas.CROSS_EXHAUST_PASS_ROUND_NAME)
                main_branch = max([branch_connector_1, branch_connector_2], key=lambda c: c.flow)
                branch_flow = main_branch.flow
                branch_area = main_branch.area
            if branch_connector_1.connector_element.Id == input_connector.connector_element.Id:
                cross_name = (formulas.CROSS_EXHAUST_BRANCH_RECT_NAME
                              if self.is_rectangular(input_connector)
                              else formulas.CROSS_EXHAUST_BRANCH_ROUND_NAME)
                branch_flow = branch_connector_1.flow
                branch_area = branch_connector_1.area
            if branch_connector_2.connector_element.Id == input_connector.connector_element.Id:
                cross_name = (formulas.CROSS_EXHAUST_BRANCH_RECT_NAME
                              if self.is_rectangular(input_connector)
                              else formulas.CROSS_EXHAUST_BRANCH_ROUND_NAME)
                branch_flow = branch_connector_2.flow
                branch_area = branch_connector_2.area
        self.cross_tee_params[element.Id] = MulticonElementCharacteristic(
            branch_flow, common_flow, pass_flow, branch_area, common_area, pass_area, cross_name)
        self.remember_element_name(element, cross_name, connector_data_instances)
        return self.calculate_coefficient(
            cross_name, branch_flow, pass_flow, common_flow, pass_area, branch_area, common_area)

    def get_tee_coefficient(self, element):
        """
        Подготавливает параметры и рассчитывает КМС обычного тройника.

        Нулевой расход обозначает закрытое ответвление: оно назначается проходом
        нулевого расхода, а два активных коннектора сортируются по площади и
        направлению. В открытом тройнике ствол выбирается по максимальному
        расходу, проход — по противоположной оси 180° ± 5°. Если противоположного
        коннектора нет (Y-образное разделение или слияние), больший из оставшихся
        потоков назначается ответвлением, а оставшийся формально используется как
        проход; отсутствие геометрического прохода выбирает специальный случай
        разделения/слияния независимо от фактического расхода в этом коннекторе.

        Направление ствола уточняет фактическое разделение либо слияние даже там,
        где оно не совпадает с общим типом системы. Для закрытой ветви сохраняется
        классификация по типу системы, поскольку два активных конца сами по себе
        не образуют полноценное разделение или слияние.

        Args:
            element: Тройник.

        Returns:
            float: Коэффициент местного сопротивления.

        Raises:
            ValueError: Если у закрытого тройника не два активных коннектора или
                сочетание ролей не удалось классифицировать.
        """
        connector_data_instances = sorted(
            self.get_connector_data_instances(element),
            key=lambda c: (c.connector_element.Origin.X, c.connector_element.Origin.Y,
                           c.connector_element.Origin.Z, c.connector_element.Id))
        body_connector = branch_connector = pass_connector = None
        other_connectors = None
        has_zero_flow = any(c.flow == 0 for c in connector_data_instances)
        if has_zero_flow:
            pass_connector = next((c for c in connector_data_instances if c.flow == 0), None)
            non_zero_connectors = sorted(
                (c for c in connector_data_instances if c.flow > 0),
                key=lambda c: (-c.area,
                               c.direction != (self.api.flow_directions.In if self.system_is_supply
                                               else self.api.flow_directions.Out),
                               c.connector_element.Origin.X, c.connector_element.Origin.Y,
                               c.connector_element.Origin.Z, c.connector_element.Id))
            if len(non_zero_connectors) != 2:
                raise ValueError('Tee with a closed branch must have two active connectors')
            body_connector, branch_connector = non_zero_connectors[:2]
        else:
            body_connector = max(connector_data_instances, key=lambda c: c.flow)
            other_connectors = [c for c in connector_data_instances if c != body_connector]
            pass_connector = next(
                (c for c in other_connectors
                 if abs(self._get_angle_between_connectors(element, body_connector, c) - 180) <= 5),
                None)
        tee_name = None
        if has_zero_flow:
            is_supply = self.system_is_supply
        elif body_connector.direction == self.api.flow_directions.In:
            # Вход в общий ствол означает местное разделение потока.
            is_supply = True
        elif body_connector.direction == self.api.flow_directions.Out:
            # Выход из общего ствола означает местное слияние потоков.
            is_supply = False
        else:
            is_supply = self.system_is_supply
        is_exhaust = not is_supply
        pass_is_zero = pass_connector is None or pass_connector.flow == 0
        if is_supply and pass_is_zero:
            tee_name = formulas.TEE_SUPPLY_SEPARATION_NAME
        elif is_exhaust and pass_is_zero:
            tee_name = formulas.TEE_EXHAUST_MERGER_NAME
        if pass_connector is None and other_connectors:
            # Y-образный узел не имеет геометрически прямого прохода. Назначение
            # оставшихся ролей нужно для параметров формулы, а не для смены потока.
            branch_connector = max(other_connectors, key=lambda c: c.flow)
            pass_connector = next(c for c in other_connectors if c != branch_connector)
        elif branch_connector is None and other_connectors:
            branch_connector = next(c for c in other_connectors if c != pass_connector)
        input_connector, output_connector = self.find_input_output_connector(element)
        common_flow, common_area = body_connector.flow, body_connector.area
        pass_flow, pass_area = pass_connector.flow, pass_connector.area
        branch_flow, branch_area = branch_connector.flow, branch_connector.area
        if tee_name is None:
            output_id = output_connector.connector_element.Id
            input_id = input_connector.connector_element.Id
            pass_id = pass_connector.connector_element.Id
            branch_id = branch_connector.connector_element.Id
            is_rect = self.is_rectangular(input_connector)
            if is_supply:
                if pass_id == output_id:
                    tee_name = formulas.TEE_SUPPLY_PASS_NAME
                elif branch_id == output_id:
                    tee_name = (formulas.TEE_SUPPLY_BRANCH_RECT_NAME if is_rect
                                else formulas.TEE_SUPPLY_BRANCH_ROUND_NAME)
            else:
                if pass_id == input_id:
                    tee_name = (formulas.TEE_EXHAUST_PASS_RECT_NAME if is_rect
                                else formulas.TEE_EXHAUST_PASS_ROUND_NAME)
                elif branch_id == input_id:
                    tee_name = (formulas.TEE_EXHAUST_BRANCH_RECT_NAME if is_rect
                                else formulas.TEE_EXHAUST_BRANCH_ROUND_NAME)
        if tee_name is None:
            raise ValueError('Unclassified tee {0}: system={1}, connectors={2}'.format(
                element.Id.GetIdValue(), self.system.SystemType,
                [(c.connector_element.Id, c.flow, str(c.direction), c.area)
                 for c in connector_data_instances]))
        self.cross_tee_params[element.Id] = MulticonElementCharacteristic(
            branch_flow, common_flow, pass_flow, branch_area, common_area, pass_area, tee_name)
        self.remember_element_name(element, tee_name, connector_data_instances)
        return self.calculate_coefficient(
            tee_name, branch_flow, pass_flow, common_flow, pass_area, branch_area, common_area)

    def get_tap_tee_coefficient(self, element):
        """
        Рассчитывает КМС тройника, образованного воздуховодом и одной врезкой.

        Магистраль находится на входе врезки для притока и на выходе для вытяжки.
        Роль прохода или ответвления выбирается по первому из них на критическом
        пути; при равной позиции приоритет у магистрали. Вне критического пути
        сравниваются расходы ветви и прохода. Расход прохода не более 0,01 м³/ч
        переводит узел в расчётный случай разделения/слияния.

        Args:
            element: Боковая врезка.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        input_connector, output_connector = self.find_input_output_connector(element)
        if self.system.SystemType != self.api.duct_system_types.SupplyAir:
            duct = output_connector.connected_element
            branch_duct = input_connector.connected_element
        else:
            duct = input_connector.connected_element
            branch_duct = output_connector.connected_element
        duct_connectors = self.get_connectors(duct)
        flow_calculator = self._get_tap_flow_calculator(duct)
        branch_flow = flow_calculator.branch_flow_for_coefficient(element, branch_duct)
        common_flow, pass_flow = flow_calculator.get_flows(element)
        first_path_element = self._first_on_critical_path([duct, branch_duct])
        duct_critical = first_path_element == 0
        branch_critical = first_path_element == 1
        is_rectangular = self.is_rectangular(duct_connectors[0])
        name_map = {
            True: {
                'PASS': {True: formulas.TEE_SUPPLY_PASS_NAME,
                         False: formulas.TEE_SUPPLY_PASS_NAME},
                'BRANCH': {True: formulas.TEE_SUPPLY_BRANCH_RECT_NAME,
                           False: formulas.TEE_SUPPLY_BRANCH_ROUND_NAME}
            },
            False: {
                'PASS': {True: formulas.TEE_EXHAUST_PASS_RECT_NAME,
                         False: formulas.TEE_EXHAUST_PASS_ROUND_NAME},
                'BRANCH': {True: formulas.TEE_EXHAUST_BRANCH_RECT_NAME,
                           False: formulas.TEE_EXHAUST_BRANCH_ROUND_NAME}
            }
        }
        if duct_critical:
            kind = 'PASS'
        elif branch_critical:
            kind = 'BRANCH'
        else:
            kind = 'BRANCH' if branch_flow > pass_flow else 'PASS'
        if pass_flow <= 0.01:
            result_name = (formulas.TEE_SUPPLY_SEPARATION_NAME if self.system_is_supply
                           else formulas.TEE_EXHAUST_MERGER_NAME)
        else:
            result_name = name_map[self.system_is_supply][kind][is_rectangular]
        common_area = self.get_element_area(duct)
        pass_area = common_area
        branch_area = self.get_element_area(input_connector)
        connector_data = self.get_connector_data_instances(element)
        connector_data_duct = self.get_connector_data_instances(duct)
        self.cross_tee_params[element.Id] = MulticonElementCharacteristic(
            branch_flow, common_flow, pass_flow, branch_area, common_area, pass_area, result_name)
        self.remember_element_name(element, result_name,
                                   [connector_data[0], connector_data_duct[0], connector_data_duct[0]])
        return self.calculate_coefficient(
            result_name, branch_flow, pass_flow, common_flow, pass_area, branch_area, common_area)

    def get_side_hole_coefficient(self, terminal):
        """
        Различает конечный терминал и промежуточное боковое отверстие.

        Терминал первой секции критического пути и терминал вне этого пути
        получают КМС из собственного параметра. Терминал последней секции также
        использует параметр, если на конце нет открытого воздуховода. В остальных
        случаях элемент рассматривается как боковое отверстие, и КМС вычисляется
        по отношениям площадей и расходов терминала и магистрали.

        Args:
            terminal: Воздухораспределитель или воздухозаборное устройство.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        def is_open_end_exists(last_section_ids):
            """Проверяет наличие неподключённого конца воздуховода в последней секции."""
            for element_id in last_section_ids:
                element = self.api.doc.GetElement(element_id)
                if element.Category.IsId(self.api.categories.OST_DuctCurves):
                    if any(not connector.IsConnected for connector in self.get_connectors(element)):
                        return True
            return False

        element_id = terminal.Id
        terminal_critical = self._get_critical_path_position(terminal) is not None
        first_section = self.system.GetSectionByNumber(self.critical_path_numbers[0])
        last_section = self.system.GetSectionByNumber(self.critical_path_numbers[-1])
        first_elements_ids = first_section.GetElementIds()
        last_elements_ids = last_section.GetElementIds()
        local_coefficient = terminal.GetParamValueOrDefault(self.api.coefficient_param, 0.0)
        connector_element = self.get_connectors(terminal)[0]
        if element_id in first_elements_ids or not terminal_critical:
            self.element_names[terminal.Id] = formulas.START_TERMINAL_NAME
            return local_coefficient
        if element_id in last_elements_ids and not is_open_end_exists(last_elements_ids):
            # Открытый конец меняет схему: последний терминал нельзя автоматически
            # считать конечным выбросом или воздухозабором.
            name = (formulas.END_TERMINAL_NAME_SUPPLY if self.system_is_supply
                    else formulas.END_TERMINAL_NAME_EXHAUST)
            self.element_names[terminal.Id] = name
            return local_coefficient
        self.element_names[terminal.Id] = formulas.HOLE_NAME
        duct = None
        for reference in connector_element.AllRefs:
            if reference.Owner.Category.IsId(self.api.categories.OST_DuctCurves):
                duct = reference.Owner
        duct_area = self.get_element_area(duct)
        terminal_area = self.get_element_area(terminal)
        duct_flow = max(self.get_element_sections_flows(terminal, return_terminal_flow=False))
        terminal_flow = self.api.terminal_flow_m3_h(terminal)
        area_ratio = terminal_area / duct_area
        flow_ratio = terminal_flow / duct_flow
        coefficient = self._formula(formulas.side_hole_coefficient, area_ratio, flow_ratio)
        self.duct_terminals_flows[terminal.Id] = duct_flow
        self.duct_terminals_sizes[terminal.Id] = duct_area
        return coefficient

    def get_side_to_side_pair(self, duct):
        """
        Находит пару врезок, через которые поток обходит заглушённый воздуховод.

        Оба торца должны иметь расход по модулю не более 0,01 м³/ч. На боковых
        подключениях должно быть ровно две врезки без терминалов. Входная и
        выходная врезки различаются по направлению потока и стороне подключения
        ветви, а их расходы должны совпадать с допуском ``max(1 м³/ч; 0,5 %)``.

        Args:
            duct: Проверяемый воздуховод.

        Returns:
            tuple или None: ``(source, sink, flow, source_branch, sink_branch)``;
            ``flow`` — расход в м³/ч, ветви — элементы до входа и после выхода.
            ``None`` означает, что геометрия, направления или баланс не подходят.
        """
        location = duct.Location
        if location is None or not hasattr(location, 'Curve') or location.Curve is None:
            return None
        endpoints = [location.Curve.GetEndPoint(0), location.Curve.GetEndPoint(1)]
        connectors = list(duct.ConnectorManager.Connectors)
        if not connectors:
            return None
        ends = [min(connectors, key=lambda c: c.Origin.DistanceTo(point)) for point in endpoints]
        if (ends[0] == ends[1]
                or any(abs(self.api.flow_m3_h(c.Flow)) > 0.01 for c in ends)):
            return None
        taps = {}
        for connector in connectors:
            if any(connector.Origin.IsAlmostEqualTo(end.Origin) for end in ends):
                continue
            for reference in connector.AllRefs:
                tap = reference.Owner
                if (tap.Category is not None
                        and (tap.Category.IsId(self.api.categories.OST_DuctTerminal)
                             or (tap.Category.IsId(self.api.categories.OST_DuctFitting)
                                 and tap.MEPModel.PartType == self.api.part_types.TapAdjustable))):
                    taps[tap.Id.GetIdValue()] = tap
        if (len(taps) != 2
                or any(tap.Category.IsId(self.api.categories.OST_DuctTerminal) for tap in taps.values())):
            return None
        source = sink = source_branch = sink_branch = None
        is_supply = self.system.SystemType == self.api.duct_system_types.SupplyAir
        for tap in taps.values():
            input_connector, output_connector = self.find_input_output_connector(tap)
            duct_side = input_connector if is_supply else output_connector
            branch_side = output_connector if is_supply else input_connector
            if duct_side.connected_element is not None and duct_side.connected_element.Id == duct.Id:
                sink = tap
                sink_branch = branch_side.connected_element
            elif branch_side.connected_element is not None and branch_side.connected_element.Id == duct.Id:
                source = tap
                source_branch = duct_side.connected_element
        if source is None or sink is None or source_branch is None or sink_branch is None:
            return None
        flow_calculator = self._get_tap_flow_calculator(duct)
        if flow_calculator.is_capped_collector():
            flow = flow_calculator._get_collector_port_flow(source)
            sink_flow = flow_calculator._get_collector_port_flow(sink)
            if flow > 0 and abs(flow - sink_flow) <= max(1.0, flow * 0.005):
                return source, sink, flow, source_branch, sink_branch
            return None
        source_flows = self.get_element_sections_flows(source_branch)
        sink_flows = self.get_element_sections_flows(sink_branch)
        if not source_flows:
            source_flows = self.get_element_sections_flows(source)
        if not sink_flows:
            sink_flows = self.get_element_sections_flows(sink)
        if not source_flows or not sink_flows:
            return None
        flow = max(source_flows)
        if flow <= 0 or abs(flow - max(sink_flows)) > max(1.0, flow * 0.005):
            return None
        return source, sink, flow, source_branch, sink_branch

    def get_collector_joint_coefficient(self, element):
        """Обрабатывает узел бокового входа коллектора один раз, на входной врезке."""
        input_connector, output_connector = self.find_input_output_connector(element)
        for connector in (input_connector, output_connector):
            duct = connector.connected_element
            if duct is None or not duct.Category.IsId(self.api.categories.OST_DuctCurves):
                continue
            flows = self._get_tap_flow_calculator(duct)
            if not flows.is_capped_collector():
                continue
            joint = flows.get_inlet_joint()
            if joint is None:
                continue
            source, outlet, angle, side_branches = joint
            if element.Id not in (source.Id, outlet.Id):
                continue
            if element.Id == outlet.Id:
                # Второй фитинг не создаёт ещё одну потерю того же узла.
                return 0.0
            flows.get_flows(outlet)  # До назначения КМС проверяем баланс всей сборки.
            if angle <= 5.0 and not side_branches:
                # Вход и встречная врезка образуют прямой проход без ответвлений.
                coefficient = 0.0
                self.tap_crosses_filtered.append(source.Id)
                self.collector_zero_loss_ids.add(source.Id)
            elif angle <= 5.0:
                coefficient = self._get_collector_cross_coefficient(duct, flows, source, outlet, side_branches)
            else:
                # При единственном угловом выходе узел работает как отвод.
                coefficient = self.get_tap_elbow_coefficient(source, outlet, duct, angle=angle)
            self.tap_crosses_filtered.append(outlet.Id)
            self.collector_zero_loss_ids.add(outlet.Id)
            return coefficient
        return None

    def _get_collector_cross_coefficient(self, duct, flows, source, outlet, branches):
        source_in, source_out = self.find_input_output_connector(source)
        outlet_in, outlet_out = self.find_input_output_connector(outlet)
        common = source_in if self.system_is_supply else source_out
        passage = outlet_out if self.system_is_supply else outlet_in
        pass_flow = flows._get_collector_port_flow(outlet)
        common_flow = flows._get_collector_port_flow(source)
        # Продолжение навстречу входу — проход, а поток вдоль оси коллектора
        # даёт одну или две боковые ветви. Для КМС важен расход всей выбранной стороны.
        side_flows = {}
        for tap, side in branches:
            side_flows[side] = side_flows.get(side, 0.0) + flows._get_collector_port_flow(tap)
        candidates = [outlet] + [tap for tap, _ in branches]
        position = self._first_on_critical_path(candidates)
        side = max(sorted(side_flows), key=side_flows.get)
        if position is None:
            on_pass = pass_flow >= side_flows[side]
        else:
            on_pass = position == 0
            if not on_pass:
                side = branches[position - 1][1]
        branch_flow = side_flows[side]
        branch_area = self.get_element_area(duct)
        names = {
            (True, True): (formulas.CROSS_SUPPLY_PASS_ROUND_NAME, formulas.CROSS_SUPPLY_PASS_RECT_NAME),
            (True, False): (formulas.CROSS_SUPPLY_BRANCH_ROUND_NAME, formulas.CROSS_SUPPLY_BRANCH_RECT_NAME),
            (False, True): (formulas.CROSS_EXHAUST_PASS_ROUND_NAME, formulas.CROSS_EXHAUST_PASS_RECT_NAME),
            (False, False): (formulas.CROSS_EXHAUST_BRANCH_ROUND_NAME, formulas.CROSS_EXHAUST_BRANCH_RECT_NAME)
        }
        name = names[self.system_is_supply, on_pass][int(self.is_rectangular(common))]
        self.cross_tee_params[source.Id] = MulticonElementCharacteristic(
            branch_flow, common_flow, pass_flow, branch_area, common.area, passage.area, name)
        self.remember_element_name(source, name, [common, passage, self.get_connector_data_instances(duct)[0]])
        return self.calculate_coefficient(name, branch_flow, pass_flow, common_flow,
                                          passage.area, branch_area, common.area)

    def _calculate_elbow_coefficient(self, connector, rounding=150):
        """
        Выбирает формулу отвода по профилю диктующего коннектора.

        Args:
            connector: Данные коннектора с размерами в мм и углом в градусах.
            rounding (float): Радиус закругления в мм; по умолчанию 150 мм.

        Returns:
            tuple: ``(КМС, базовое_имя_отвода)``. Для неизвестного профиля
            возвращается нулевой коэффициент и соответствующее имя.
        """
        if connector.shape == self.api.connector_profiles.Rectangular:
            return (self._formula(formulas.rectangular_elbow_coefficient,
                                  connector.width, connector.height, connector.angle, rounding),
                    formulas.ELBOW_RECT_NAME)
        if connector.shape == self.api.connector_profiles.Round:
            return (self._formula(formulas.round_elbow_coefficient, connector.angle),
                    formulas.ELBOW_ROUND_NAME)
        if self.trace is not None:
            self.trace.record_coefficient_value(
                'КМС отвода', 0, source='Значение по умолчанию текущего алгоритма',
                detail='Неизвестная форма сечения', branch=formulas.ELBOW_UNKNOWN_NAME)
        return 0, formulas.ELBOW_UNKNOWN_NAME

    def get_transition_coefficient(self, element):
        """
        Вычисляет КМС конфузора или диффузора по сторонам потока.

        Длина определяется расстоянием между центрами коннекторов и переводится
        в мм. Угол раскрытия вычисляется по разности характерных ширин в градусах.
        Сужение по ходу потока обрабатывается как конфузор, расширение — как
        диффузор; для прямоугольного конфузора используется эквивалентный диаметр.

        Args:
            element: Переход с входным и выходным коннекторами.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        input_conn, output_conn = self.find_input_output_connector(element)
        in_width = input_conn.radius * 2 if input_conn.radius else input_conn.width
        out_width = output_conn.radius * 2 if output_conn.radius else output_conn.width
        length = self.api.length_mm(input_conn.connector_element.Origin.DistanceTo(
            output_conn.connector_element.Origin))
        angle = math.degrees(math.atan(abs(in_width - out_width) / float(length)))
        base_name = (formulas.TRANSITION_NARROW_NAME if input_conn.area > output_conn.area
                     else formulas.TRANSITION_WIDEN_NAME)
        self.remember_element_name(element, base_name, [input_conn, output_conn])
        is_confuser = input_conn.area > output_conn.area
        is_circular = bool(output_conn.radius if is_confuser else input_conn.radius)
        if is_confuser:
            diameter = (output_conn.radius * 2 if is_circular else
                        (4.0 * output_conn.width * output_conn.height)
                        / (2 * (output_conn.width + output_conn.height)))
            length_to_diameter = length / float(diameter)
            return self._formula(formulas.confuser_coefficient, length_to_diameter, angle)
        area_ratio = input_conn.area / float(output_conn.area)
        return self._formula(formulas.diffuser_coefficient, area_ratio, angle, is_circular)

    def is_tap_pair_elbow(self, element, partner, duct):
        """
        Проверяет, образуют ли две боковые врезки поворот потока на 90°.

        Сначала подтверждается схема с нулевыми торцами и согласованными
        расходами. Затем сравниваются геометрические направления от точки на
        воздуховоде к ветви каждой врезки. Угол 90° ± 10° между этими осями
        означает поворот; сами оси не заменяют фактические направления In/Out,
        которые уже учтены при поиске входной и выходной врезок.

        Args:
            element: Первая врезка.
            partner: Предполагаемая парная врезка.
            duct: Заглушённый с торцов воздуховод между ними.

        Returns:
            bool: ``True``, если пару следует рассчитывать как отвод.
        """
        pair = self.get_side_to_side_pair(duct)
        if pair is None:
            return False
        source, sink = pair[0], pair[1]
        if set([source.Id, sink.Id]) != set([element.Id, partner.Id]):
            return False
        directions = []
        for tap in (element, partner):
            connectors = self.get_connectors(tap)
            duct_connector = next((connector for connector in connectors
                                   if any(ref.Owner.Id == duct.Id for ref in connector.AllRefs)), None)
            branch_connector = next((connector for connector in connectors
                                     if connector != duct_connector), None)
            if duct_connector is None or branch_connector is None:
                return False
            direction = branch_connector.Origin - duct_connector.Origin
            if direction.GetLength() <= 1e-9:
                return False
            directions.append(direction.Normalize())
        angle = math.degrees(math.acos(max(-1.0, min(1.0, directions[0].DotProduct(directions[1])))))
        return abs(angle - 90.0) <= 10.0

    def get_tap_elbow_coefficient(self, element, partner=None, duct=None, angle=90):
        """
        Вычисляет КМС отвода, выполненного одной или двумя врезками.

        Для пары врезок направление от источника к выходу уже определено методом
        ``get_side_to_side_pair``. Разные площади ветвей требуют формулы отвода с
        переходом, равные — обычного отвода 90°. Для одиночной врезки магистраль
        выбирается по типу системы, а формула перехода — по стороне потока.
        Площади передаются в м².

        Args:
            element: Основная врезка, для которой сохраняется результат.
            partner: Вторая врезка парного отвода или ``None``.
            duct: Воздуховод между парными врезками.
            angle: Геометрический угол поворота парной врезки, в градусах.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        if partner is not None:
            pair = self.get_side_to_side_pair(duct)
            if pair is None:
                raise ValueError('Не удалось определить ветви отвода коллектора ID {}'.format(duct.Id))
            source_branch, sink_branch = pair[3], pair[4]
            source_area = self.get_element_area(source_branch)
            sink_area = self.get_element_area(sink_branch)
            connector = self.get_connector_data_instances(pair[1])[0]
            if abs(source_area - sink_area) > 1e-9:
                coefficient = self._formula(
                    formulas.exhaust_transition_elbow_coefficient, sink_area, source_area)
                self.remember_element_name(element, formulas.ELBOW_TRANSITION_RECT_NAME,
                                           [connector, connector], angle=angle)
                return coefficient
            connector.angle = angle
            coefficient, base_name = self._calculate_elbow_coefficient(connector)
            self.remember_element_name(element, base_name, [connector, connector], angle=angle)
            return coefficient
        connector = self.get_connector_data_instances(element)[0]
        input_connector, output_connector = self.find_input_output_connector(element)
        input_element = input_connector.connected_element
        output_element = output_connector.connected_element
        main_element = (input_element if self.system.SystemType == self.api.duct_system_types.SupplyAir
                        else output_element)
        second_element = output_element if main_element == input_element else input_element
        secondary_area = self.get_element_area(second_element)
        main_area = self.get_element_area(main_element)
        if secondary_area != main_area:
            # Одна и та же геометрия врезки требует разных формул на подаче и
            # вытяжке, поэтому выбор зависит от стороны основного элемента.
            coefficient_function = (formulas.supply_transition_elbow_coefficient
                                    if output_element == main_element
                                    else formulas.exhaust_transition_elbow_coefficient)
            coefficient = self._formula(coefficient_function, secondary_area, main_area)
            duct_input = self.find_input_output_connector(main_element)[0]
            duct_output = self.find_input_output_connector(second_element)[0]
            self.remember_element_name(element, formulas.ELBOW_TRANSITION_RECT_NAME,
                                       [duct_output, duct_input])
            return coefficient
        connector.angle = 90
        coefficient, base_name = self._calculate_elbow_coefficient(connector)
        self.remember_element_name(element, base_name, [connector, connector], angle=connector.angle)
        return coefficient

    def get_elbow_coefficient(self, element):
        """
        Вычисляет КМС обычного отвода и сохраняет его подпись.

        Args:
            element: Отвод. Размеры коннектора и закругление используются в мм,
                угол — в градусах.

        Returns:
            float: Коэффициент местного сопротивления.
        """
        connector = self.get_connector_data_instances(element)[0]
        rounding = element.GetElementType().GetParamValueOrDefault('Закругление', 150.0)
        if rounding != 150:
            # Найденный параметр Revit хранится во внутренних единицах длины;
            # численное значение по умолчанию уже задано непосредственно в мм.
            rounding = self.api.length_mm(rounding)
        coefficient, base_name = self._calculate_elbow_coefficient(connector, rounding)
        self.remember_element_name(element, base_name, [connector, connector], angle=connector.angle)
        return coefficient

    def is_tap_elbow(self, element):
        """
        Проверяет, работает ли врезка как концевой поворот, а не как тройник.

        Args:
            element: Проверяемый фитинг.

        Returns:
            bool: ``True`` только для регулируемой врезки, после которой расход
            магистрали не превышает 0,01 м³/ч.
        """
        if (element.Category is None
                or not element.Category.IsId(self.api.categories.OST_DuctFitting)
                or element.MEPModel.PartType != self.api.part_types.TapAdjustable):
            return False
        input_connector, output_connector = self.find_input_output_connector(element)
        main_element = (input_connector.connected_element
                        if self.system.SystemType == self.api.duct_system_types.SupplyAir
                        else output_connector.connected_element)
        pass_flow = self._get_tap_flow_calculator(main_element).get_flows(element)[1]
        # Отсутствие проходного расхода означает, что магистраль заканчивается
        # поворотом в ответвление; проходной тройник здесь не моделирует схему.
        return pass_flow <= 0.01


class TapDuctFlowCalculator(object):
    """Определяет локальные расходы магистрали для врезок одного воздуховода.

    Для каждой позиции возвращаются расход до неё ``Lc`` и остаточный расход
    прохода после неё ``Lp`` в м³/ч. Порядок обхода задаётся геометрическим
    расстоянием от выбранного источника, а роль источника — направлением потока.
    """

    def __init__(self, calculator, duct, additional_branches=None):
        """
        Инициализирует расчётчик локальных расходов одного воздуховода.

        Args:
            calculator: Подготовитель данных с методами доступа к секциям,
                коннекторам, системе и преобразованию единиц.
            duct: Магистральный воздуховод.
            additional_branches (list, optional): Дополнительные элементы ветвей,
                например вторая сторона крестовины.
        """
        self.calculator = calculator
        self.api = calculator.api
        self.duct = duct
        self.additional_branches = additional_branches or []
        self._tap_flows = None

    def _get_end_connectors(self):
        """
        Находит два торцевых коннектора по концам осевой линии воздуховода.

        Returns:
            list: Два разных торцевых коннектора.

        Raises:
            ValueError: Если осевая линия или два разных конца не найдены.
        """
        connectors = self.calculator.get_connectors(self.duct)
        location = self.duct.Location
        if location is None or not hasattr(location, 'Curve') or location.Curve is None:
            raise ValueError('У воздуховода ID {} не найдена осевая линия'.format(self.duct.Id))
        endpoints = [location.Curve.GetEndPoint(0), location.Curve.GetEndPoint(1)]
        result = []
        for endpoint in endpoints:
            connector = min(connectors, key=lambda item: item.Origin.DistanceTo(endpoint))
            if connector not in result:
                result.append(connector)
        if len(result) != 2:
            raise ValueError('У воздуховода ID {} не найдены два торцевых коннектора'.format(self.duct.Id))
        return result

    def _is_flow_source(self, tap):
        """
        Проверяет, подаёт ли боковая врезка поток в текущий воздуховод.

        Для притока воздуховод-источник оказывается на выходе врезки, для вытяжки —
        на входе. Таким образом учитывается физическое направление потока, а не
        взаимное расположение коннекторов в пространстве.

        Args:
            tap: Проверяемый элемент.

        Returns:
            bool: ``True``, если это регулируемая врезка, питающая воздуховод.
        """
        if (tap.Category is None
                or not tap.Category.IsId(self.api.categories.OST_DuctFitting)
                or tap.MEPModel.PartType != self.api.part_types.TapAdjustable):
            return False
        input_connector, output_connector = self.calculator.find_input_output_connector(tap)
        if self.calculator.system.SystemType == self.api.duct_system_types.SupplyAir:
            source_element = output_connector.connected_element
        else:
            source_element = input_connector.connected_element
        return source_element is not None and source_element.Id == self.duct.Id

    def is_capped_collector(self):
        """Проверяет отсутствие торцевого потока и заглушки на обоих концах."""
        if len(list(self.duct.ConnectorManager.Connectors)) < 4:
            return False  # Два торца, боковой вход и хотя бы один боковой выход.
        for connector in self._get_end_connectors():
            if abs(self.api.flow_m3_h(connector.Flow)) > 0.01:
                return False
            owners = [reference.Owner for reference in connector.AllRefs]
            if not any(owner.Category is not None
                       and owner.Category.IsId(self.api.categories.OST_DuctFitting)
                       and owner.MEPModel.PartType == self.api.part_types.Cap for owner in owners):
                return False
        return True

    def _get_collector_port(self, element):
        """Находит коннектор врезки, присоединённый к коллектору."""
        for connector in self.calculator.get_connectors(element):
            if any(reference.Owner.Id == self.duct.Id for reference in connector.AllRefs):
                return connector
        raise ValueError('Не найден коннектор элемента ID {} со стороны коллектора ID {}'.format(
            element.Id, self.duct.Id))

    def _get_collector_port_flow(self, element):
        return abs(self.api.flow_m3_h(self._get_collector_port(element).Flow))

    def get_inlet_joint(self):
        """Находит встречную врезку или единственный угловой выход заглушённого коллектора."""
        sources = self._get_flow_sources()
        if len(sources) != 1:
            return None
        source = sources[0]
        outlets = [tap for tap in self._get_connected_taps()
                   if self._get_collector_port_flow(tap) > 0.01]
        if not outlets:
            return None
        ends = self._get_end_connectors()
        axis = (ends[1].Origin - ends[0].Origin).Normalize()
        inlet = self._get_collector_port(source)

        def branch_direction(tap, port):
            external = next((connector for connector in self.calculator.get_connectors(tap)
                             if connector.Id != port.Id), None)
            if external is None:
                return None
            direction = external.Origin - port.Origin
            return direction.Normalize() if direction.GetLength() > 1e-9 else None

        def axial_half_width(port):
            frame = port.CoordinateSystem
            x = axis.DotProduct(frame.BasisX)
            y = axis.DotProduct(frame.BasisY)
            if port.Shape == self.api.connector_profiles.Round:
                return port.Radius * math.sqrt(x * x + y * y)
            return 0.5 * (abs(x) * port.Width + abs(y) * port.Height)

        inlet_direction = branch_direction(source, inlet)
        if inlet_direction is None:
            return None
        candidates = []
        angled = []
        for tap in outlets:
            if (not tap.Category.IsId(self.api.categories.OST_DuctFitting)
                    or tap.MEPModel.PartType != self.api.part_types.TapAdjustable):
                continue
            port = self._get_collector_port(tap)
            direction = branch_direction(tap, port)
            if direction is None:
                continue
            dot = inlet_direction.DotProduct(direction)
            angle = 180.0 - math.degrees(math.acos(max(-1.0, min(1.0, dot))))
            offset = abs((port.Origin - inlet.Origin).DotProduct(axis))
            # Встречные отверстия могут быть смещены: их проекции на ось
            # должны перекрываться. Допуск 5° совпадает с обычной крестовиной.
            if angle <= 5.0 and offset < axial_half_width(inlet) + axial_half_width(port):
                candidates.append((offset, tap.Id.GetIdValue(), tap, angle))
            elif angle > 5.0:
                angled.append((tap, angle))
        if not candidates:
            if len(outlets) == 1 and angled:
                outlet, angle = angled[0]
                return source, outlet, angle, []
            return None
        _, _, outlet, angle = min(candidates)
        branches = []
        for tap in outlets:
            if tap.Id != outlet.Id:
                offset = (self._get_collector_port(tap).Origin - inlet.Origin).DotProduct(axis)
                branches.append((tap, -1 if offset < 0 else 1))
        return source, outlet, angle, branches

    def branch_flow_for_coefficient(self, tap, branch):
        if self.is_capped_collector():
            return self._get_collector_port_flow(tap)
        return max(self.calculator.get_element_sections_flows(branch))

    def _get_connected_taps(self):
        """
        Собирает уникальные ответвления, уменьшающие локальный расход магистрали.

        Торцевые подключения исключаются: их расход уже содержится в расходе
        соответствующего торца. Боковые терминалы учитываются наравне с врезками.
        Входная боковая врезка также исключается из потребителей, поскольку она
        служит источником начального расхода.

        Returns:
            list: Врезки, боковые терминалы и дополнительные ответвления.
        """
        taps = {}
        end_connectors = self._get_end_connectors()

        def is_connected_to_end(element):
            return any(any(reference.Owner.Id == element.Id for reference in end_connector.AllRefs)
                       for end_connector in end_connectors)

        for connector in self.duct.ConnectorManager.Connectors:
            for reference in connector.AllRefs:
                owner = reference.Owner
                if owner.Id == self.duct.Id or owner.Category is None:
                    continue
                is_end_connector = any(connector.Origin.IsAlmostEqualTo(item.Origin)
                                       for item in end_connectors)
                is_side_tap = (owner.Category.IsId(self.api.categories.OST_DuctFitting)
                               and owner.MEPModel.PartType == self.api.part_types.TapAdjustable
                               and not is_end_connector)
                is_side_terminal = (owner.Category.IsId(self.api.categories.OST_DuctTerminal)
                                    and not is_end_connector)
                if not is_side_tap and not is_side_terminal:
                    continue
                if is_side_tap and self._is_flow_source(owner):
                    continue
                taps[owner.Id.GetIdValue()] = owner
        for element in self.additional_branches:
            if not is_connected_to_end(element) and not self._is_flow_source(element):
                taps[element.Id.GetIdValue()] = element
        return list(taps.values())

    def _get_flow_sources(self):
        """
        Возвращает уникальные боковые врезки, питающие текущий воздуховод.

        Returns:
            list: Входные врезки на боковых, не торцевых подключениях.
        """
        sources = {}
        end_connectors = self._get_end_connectors()
        for connector in self.duct.ConnectorManager.Connectors:
            if any(connector.Origin.IsAlmostEqualTo(item.Origin) for item in end_connectors):
                continue
            for reference in connector.AllRefs:
                owner = reference.Owner
                if self._is_flow_source(owner):
                    sources[owner.Id.GetIdValue()] = owner
        return list(sources.values())

    def _get_tap_connection_point(self, tap):
        """
        Возвращает координату подключения ответвления к магистрали.

        Args:
            tap: Врезка или дополнительный элемент ответвления.

        Returns:
            XYZ: Координата коннектора со стороны ответвления.

        Raises:
            ValueError: Если соединение с текущим воздуховодом не найдено.
        """
        for connector in self.calculator.get_connectors(tap):
            for reference in connector.AllRefs:
                if reference.Owner.Id == self.duct.Id:
                    return connector.Origin
        raise ValueError('Врезка ID {} не подключена к воздуховоду ID {}'.format(tap.Id, self.duct.Id))

    def _get_branch_flow(self, tap):
        """
        Определяет расход одного ответвления по секциям сети.

        Для терминала берётся его собственный расход. Для врезки сначала
        используются секции подключённого воздуховода ветви; если их нет, резервным
        источником служат секции самой врезки.

        Args:
            tap: Врезка или терминал ответвления.

        Returns:
            float: Максимальный найденный расход ответвления, м³/ч.
        """
        if tap.Category.IsId(self.api.categories.OST_DuctTerminal):
            return max(self.calculator.get_element_sections_flows(tap))
        input_connector, output_connector = self.calculator.find_input_output_connector(tap)
        if self.calculator.system.SystemType == self.api.duct_system_types.SupplyAir:
            branch_element = output_connector.connected_element
        else:
            branch_element = input_connector.connected_element
        flows = self.calculator.get_element_sections_flows(branch_element) if branch_element else []
        if not flows:
            flows = self.calculator.get_element_sections_flows(tap)
        return max(flows)

    def _calculate_capped_collector(self, source, end_connectors):
        """Распределяет поток от входной врезки к заглушкам по двум сторонам оси."""
        direction = (end_connectors[1].Origin - end_connectors[0].Origin).Normalize()
        origin = self._get_tap_connection_point(source)
        tolerance = self.api.length_mm_to_internal(1.0)
        before, after, at_source = [], [], []
        for tap in self._get_connected_taps():
            offset = (self._get_tap_connection_point(tap) - origin).DotProduct(direction)
            item = {'tap': tap, 'distance': abs(offset), 'branch_flow': self._get_collector_port_flow(tap)}
            if offset < -tolerance:
                before.append(item)
            elif offset > tolerance:
                after.append(item)
            else:
                at_source.append(item)

        outlet_flow = sum(item['branch_flow'] for item in before + after + at_source)
        inlet_flow = self._get_collector_port_flow(source)
        if abs(inlet_flow - outlet_flow) > max(1.0, inlet_flow * 0.005):
            raise ValueError('Не сходится баланс расходов коллектора ID {}: вход {}, выходы {}'.format(
                self.duct.Id, inlet_flow, outlet_flow))

        result = {}
        for taps in (before, after):
            side_flow = sum(item['branch_flow'] for item in taps)
            side_result, _ = self._calculate_stations(taps, side_flow)
            result.update(side_result)
        remaining = sum(item['branch_flow'] for item in before + after)
        for item in at_source:
            result[item['tap'].Id.GetIdValue()] = outlet_flow, remaining
        return result

    def _calculate(self):
        """
        Рассчитывает расходы магистрали непосредственно до и после каждой станции.

        При отсутствии бокового источника началом служит торец с наибольшим
        расходом. Для коллектора с одним боковым источником и двумя заглушками
        расходы по сторонам от входа определяются по присоединённым выходам.
        Для остальных воздуховодов с одним боковым источником начальный расход
        выбирается как максимум параметра воздуховода, торцевого расхода и расходов секций.

        Ответвления сортируются по евклидову расстоянию от начальной точки. Это
        геометрический порядок обхода; направление расчёта уже задано источником.
        Если расстояния врезок от начальной точки различаются не более чем на
        1 мм, они образуют одну станцию. Их расходы суммируются до вычитания,
        поэтому все врезки станции получают одинаковую пару ``(Lc, Lp)``.

        Returns:
            dict: Соответствие числового Id врезки паре расходов ``(Lc, Lp)``,
            м³/ч.

        Raises:
            ValueError: Если найдено несколько источников, суммарный расход ветвей
                превышает текущий расход более чем на 0,01 м³/ч или итог не
                сходится с противоположным торцом.
        """
        end_connectors = self._get_end_connectors()
        start_connector = max(end_connectors, key=lambda item: item.Flow)
        start_point = start_connector.Origin
        start_flow = self.api.flow_m3_h(start_connector.Flow)
        flow_sources = self._get_flow_sources()
        if len(flow_sources) > 1:
            raise ValueError('У воздуховода ID {} найдено несколько входных врезок: {}'.format(
                self.duct.Id, [element.Id.GetIdValue() for element in flow_sources]))
        if flow_sources and self.is_capped_collector():
            return self._calculate_capped_collector(flow_sources[0], end_connectors)
        if flow_sources:
            source = flow_sources[0]
            start_point = self._get_tap_connection_point(source)
            duct_param_flow = self.api.duct_flow_m3_h(self.duct)
            section_flows = self.calculator.get_element_sections_flows(self.duct)
            # У бокового источника один торцевой расход может не отражать полный
            # расход после входа, поэтому учитываются все доступные данные секций.
            start_flow = max([duct_param_flow, start_flow] + section_flows)
        tap_data = []
        for tap in self._get_connected_taps():
            point = self._get_tap_connection_point(tap)
            tap_data.append({'tap': tap, 'distance': point.DistanceTo(start_point),
                             'branch_flow': self._get_branch_flow(tap)})
        result, current_flow = self._calculate_stations(tap_data, start_flow)
        if flow_sources:
            positive_end_connectors = [connector for connector in end_connectors if connector.Flow > 0]
            end_connector = min(positive_end_connectors or end_connectors, key=lambda item: item.Flow)
        else:
            end_connector = min(end_connectors, key=lambda item: item.Flow)
        end_flow = self.api.flow_m3_h(end_connector.Flow)
        # Абсолютный допуск для малых расходов и относительный для крупных.
        balance_tolerance = max(1.0, start_flow * 0.005)
        if abs(current_flow - end_flow) > balance_tolerance:
            raise ValueError('Не сходится баланс расходов воздуховода ID {}: расчёт {}, коннектор {}'.format(
                self.duct.Id, current_flow, end_flow))
        return result

    def _calculate_stations(self, tap_data, start_flow):
        tap_data.sort(key=lambda item: item['distance'])
        station_tolerance = self.api.length_mm_to_internal(1.0)
        stations = []
        for item in tap_data:
            if not stations or abs(stations[-1][0]['distance'] - item['distance']) > station_tolerance:
                stations.append([item])
            else:
                # Расстояния сравниваются во внутренних единицах Revit; 1 мм
                # переведён заранее, чтобы не смешивать системы единиц.
                stations[-1].append(item)
        result = {}
        current_flow = start_flow
        for station in stations:
            station_branch_flow = sum(item['branch_flow'] for item in station)
            if station_branch_flow > current_flow + 0.01:
                raise ValueError('Расход ответвлений {} превышает расход магистрали {} у воздуховода ID {}'.format(
                    station_branch_flow, current_flow, self.duct.Id))
            next_flow = max(0.0, current_flow - station_branch_flow)
            for item in station:
                result[item['tap'].Id.GetIdValue()] = current_flow, next_flow
            current_flow = next_flow
        return result, current_flow

    def get_flows(self, tap):
        """
        Возвращает локальные расходы до и после заданной врезки.

        Полный баланс воздуховода рассчитывается один раз и кешируется. Врезка на
        торце не входит в список боковых станций: для неё возвращается расход
        торцевого коннектора и нулевой проход.

        Args:
            tap: Врезка, для которой требуются локальные расходы.

        Returns:
            tuple: Пара ``(Lc, Lp)`` в м³/ч; для торцевой врезки ``Lp = 0``.

        Raises:
            ValueError: Если врезка не найдена среди подключений воздуховода.
        """
        if self._tap_flows is None:
            self._tap_flows = self._calculate()
        tap_id = tap.Id.GetIdValue()
        if tap_id not in self._tap_flows:
            for end_connector in self._get_end_connectors():
                if any(reference.Owner.Id == tap.Id for reference in end_connector.AllRefs):
                    return self.api.flow_m3_h(end_connector.Flow), 0.0
            raise ValueError('Врезка ID {} не найдена на воздуховоде ID {}'.format(tap.Id, self.duct.Id))
        return self._tap_flows[tap_id]
