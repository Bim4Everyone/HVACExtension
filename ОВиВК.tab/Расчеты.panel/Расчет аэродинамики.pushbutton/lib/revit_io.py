#! /usr/bin/env python
# -*- coding: utf-8 -*-
"""Доступ к Revit API и преобразование единиц для аэродинамического расчета.

Revit возвращает числовые значения во внутренних единицах. Этот модуль явно переводит
расход в м3/ч, длину в мм или м, давление в Па, плотность в кг/м3; площади коннекторов
вычисляются в м2. Округление здесь не выполняется: оно относится только к показу отчета.

RevitIO хранит индексы секций и кэши текущего чтения системы. После транзакций, меняющих
метод и коэффициенты потерь, систему нужно получить из документа заново и перестроить кэши;
прежние DuctNetwork и Section нельзя считать гарантированно обновленными.
"""

import math

import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
clr.AddReference('dosymep.Revit.dll')
clr.AddReference('dosymep.Bim4Everyone.dll')
clr.AddReference('dosymep.SimpleServices.dll')
clr.AddReference('Ninject')
import dosymep
clr.ImportExtensions(dosymep.Revit)
clr.ImportExtensions(dosymep.Bim4Everyone)

from Autodesk.Revit.DB import *
from Autodesk.Revit.DB.ExternalService import *
from Autodesk.Revit.DB.ExtensibleStorage import *
from Autodesk.Revit.DB.Mechanical import *
from dosymep.Bim4Everyone.SharedParams import SharedParamsConfig
from dosymep.Bim4Everyone.SimpleServices import ServicesProvider, IElementEditorTrackerFactory
from dosymep.Bim4Everyone.SimpleServices.ElementEditorTracker import NinjectElementEditorTrackerExtensions
from dosymep.Bim4Everyone.Templates import ProjectParameters
from pyrevit import forms

from calculation_trace import number_text


LOSS_GUID_CONST = '46245996-eebb-4536-ac17-9c1cd917d8cf'
COEFF_GUID_CONST = '5a598293-1504-46cc-a9c0-de55c82848b9'


def _unit_type(new_name, old_name):
    """Возвращает идентификатор единицы для нового или старого Revit API.

    Args:
        new_name (str): Имя члена UnitTypeId.
        old_name (str): Имя члена DisplayUnitType для старых версий Revit.

    Returns:
        object: Значение UnitTypeId либо DisplayUnitType для UnitUtils.
    """
    try:
        return getattr(UnitTypeId, new_name)
    except (NameError, AttributeError):
        return getattr(DisplayUnitType, old_name)


FLOW_UNIT = _unit_type('CubicMetersPerHour', 'DUT_CUBIC_METERS_PER_HOUR')
LENGTH_MM_UNIT = _unit_type('Millimeters', 'DUT_MILLIMETERS')
LENGTH_M_UNIT = _unit_type('Meters', 'DUT_METERS')
PRESSURE_UNIT = _unit_type('Pascals', 'DUT_PASCALS')
DENSITY_UNIT = _unit_type('KilogramsPerCubicMeter', 'DUT_KILOGRAMS_PER_CUBIC_METER')


class SelectedSystem(object):
    """Контейнер выбранной системы и коллекции ее элементов Revit.

    Attributes:
        name (str): Имя из RBS_SYSTEM_NAME_PARAM.
        elements: Коллекция DuctNetwork на момент создания контейнера.
        system (MechanicalSystem): Объект системы Revit.
    """
    def __init__(self, name, elements, system):
        """Сохраняет прочитанные данные без копирования.

        Args:
            name (str): Имя системы.
            elements: Коллекция элементов сети.
            system (MechanicalSystem): Система воздуховодов Revit.
        """
        self.name = name
        self.system = system
        self.elements = elements


class CalculationMethod(object):
    """Сведения о сервере Revit, рассчитывающем потери по заданному КМС.

    Схема Extensible Storage и поле Coefficient получаются один раз и затем используются
    при записи коэффициента в фитинг или арматуру.

    Attributes:
        name (str): Отображаемое имя сервера.
        server: Экземпляр сервера внешней службы Revit.
        server_id (Guid): Идентификатор зарегистрированного сервера.
        schema (Schema): Схема данных сервера.
        coefficient_field (Field): Поле коэффициента в схеме.
    """
    def __init__(self, name, server, server_id):
        """Инициализирует метод и получает схему хранения коэффициента.

        Args:
            name (str): Название метода расчета.
            server: Сервер внешней службы потерь давления.
            server_id (Guid): Идентификатор сервера.
        """
        self.name = name
        self.server = server
        self.server_id = server_id
        self.schema = server.GetDataSchema()
        self.coefficient_field = self.schema.GetField('Coefficient')


class EditorReport(object):
    """Накапливает сведения о доступности элементов при совместной работе.

    Проверка выполняется через IElementEditorTracker: он учитывает владение элементами и
    состояние локального файла. show_report останавливает запись до транзакции, если хотя бы
    один элемент недоступен.

    Attributes:
        element_editor_tracker: Трекер редактирования, связанный с документом Revit.
        edited_reports (list): Имена владельцев занятых элементов без повторов.
        unavailable (bool): Признак хотя бы одной недоступной позиции.
    """
    def __init__(self, doc):
        """Создает трекер доступности редактирования для документа.

        Args:
            doc (Document): Документ Revit, элементы которого будут проверяться.

        При отсутствии привязки в ServicesProvider она регистрируется расширением
        UseElementEditorTracker; существующая привязка повторно не регистрируется.
        """
        # Сначала проверяем DI-привязку: повторная регистрация трекера не нужна.
        factory_type = clr.GetClrType(IElementEditorTrackerFactory)
        if not list(ServicesProvider.Instance.GetBindings(factory_type)):
            NinjectElementEditorTrackerExtensions.UseElementEditorTracker(ServicesProvider.Instance)
        tracker_factory = ServicesProvider.GetPlatformService[IElementEditorTrackerFactory]()
        self.element_editor_tracker = tracker_factory.Create(doc)
        self.edited_reports = []
        self.unavailable = False

    def is_element_edited(self, element):
        """Проверяет элемент и запоминает признак недоступности редактирования.

        Args:
            element (Element): Проверяемый элемент системы.

        Returns:
            bool: True, если трекер запрещает редактирование; False, если элемент доступен.
        """
        # IsEditAvailable имеет обратный смысл относительно имени is_element_edited.
        if self.element_editor_tracker.IsEditAvailable(element):
            return False
        self.unavailable = True
        return True

    def show_report(self):
        """Показывает сообщение и прерывает команду при недоступных элементах.

        Returns:
            None. При устаревшем локальном файле добавляется требование синхронизации, владельцы
            занятых элементов перечисляются без повторов. Без недоступностей расчет продолжается.
        """
        messages = []
        if self.unavailable:
            unavailability_info = self.element_editor_tracker.GetUnavailabilityInfo()
            if unavailability_info.Item1:
                messages.append('Вы владеете элементами, но ваш файл устарел. Выполните синхронизацию.')
            for owner in unavailability_info.Item2:
                if owner not in self.edited_reports:
                    self.edited_reports.append(owner)
        if self.edited_reports:
            messages.append(
                'Часть элементов системы занята пользователями: {}'.format(
                    ', '.join(self.edited_reports)))
        elif self.unavailable:
            messages.append('Часть элементов системы недоступна для редактирования.')
        if messages:
            forms.alert('\n'.join(messages), 'Ошибка', exitscript=True)


class ConnectorData(object):
    """Снимок геометрии и расхода одного коннектора в расчетных единицах.

    Attributes:
        flow (float): Расход, м3/ч.
        angle (float): Угол коннектора, градусы; Revit возвращает радианы.
        radius, height, width (float): Размеры сечения, мм.
        area (float): Площадь живого сечения, м2.
        connected_element: Подходящий присоединенный элемент либо None.
    """
    def __init__(self, connector):
        """Читает коннектор и переводит его значения в расчетные единицы.

        Args:
            connector (Connector): Коннектор Revit. Для круга читается радиус, для остальных форм —
                высота и ширина; площадь всегда сохраняется в м2.
        """
        self.connector_element = connector
        self.shape = connector.Shape
        self.radius = None
        self.height = None
        self.width = None
        self.area = None
        self.connected_element = None
        self.flow = UnitUtils.ConvertFromInternalUnits(connector.Flow, FLOW_UNIT)
        self.direction = connector.Direction
        # Далее нужны градусы, тогда как свойство Angle возвращает радианы Revit API.
        self.angle = connector.Angle * (180 / math.pi)
        self._get_connected_element()
        if connector.Shape == ConnectorProfileType.Round:
            self.radius = UnitUtils.ConvertFromInternalUnits(connector.Radius, LENGTH_MM_UNIT)
            self.area = math.pi * ((self.radius / 1000) ** 2)
        else:
            self.height = UnitUtils.ConvertFromInternalUnits(connector.Height, LENGTH_MM_UNIT)
            self.width = UnitUtils.ConvertFromInternalUnits(connector.Width, LENGTH_MM_UNIT)
            self.area = self.height / 1000 * self.width / 1000

    def _get_connected_element(self):
        """Находит присоединенный элемент поддерживаемой категории HVAC.

        Returns:
            None. Результат сохраняется в connected_element. Сортировка AllRefs по UniqueId
            владельца и Id коннектора делает выбор повторяемым.
        """
        # AllRefs не задает порядок выбора, поэтому владельцы и ссылки сортируются явно.
        for reference in sorted(self.connector_element.AllRefs,
                                key=lambda c: (c.Owner.UniqueId, c.Id)):
            if reference.Owner.InAnyCategory([BuiltInCategory.OST_DuctCurves,
                                              BuiltInCategory.OST_DuctFitting,
                                              BuiltInCategory.OST_MechanicalEquipment,
                                              BuiltInCategory.OST_DuctAccessory]):
                self.connected_element = reference.Owner


class RevitIO(object):
    """Адаптер Revit для чтения системы, записи КМС и получения исходных величин.

    Преобразования единиц сосредоточены в методах flow_m3_h, length_mm, length_m, pressure_pa
    и density_kg_m3. _element_section_flows хранит расходы всех секций для ElementId, а
    _critical_path_positions — первую позицию элемента на пути. Это кэши конкретного чтения
    системы, а не долговременное состояние документа.

    Методы записи не открывают собственных транзакций: вызывающий расчет отдельно группирует
    установку метода и установку коэффициентов.
    """
    LOSS_GUID_CONST = LOSS_GUID_CONST
    COEFF_GUID_CONST = COEFF_GUID_CONST

    def __init__(self, doc, uidoc, view):
        """Создает адаптер и инициализирует пустые кэши системы.

        Args:
            doc (Document): Активный документ Revit.
            uidoc (UIDocument): UI-документ, из выбора которого читается система.
            view (View): Активный вид; сохраняется для совместимости с вызывающим кодом.
        """
        self.doc = doc
        self.uidoc = uidoc
        self.view = view
        self.system = None
        self.system_is_supply = None
        self.critical_path_numbers = []
        self.section_indexes = []
        self._element_section_flows = {}
        self._critical_path_positions = {}
        self.categories = BuiltInCategory
        self.part_types = PartType
        self.flow_directions = FlowDirectionType
        self.duct_system_types = DuctSystemType
        self.connector_profiles = ConnectorProfileType
        self.coefficient_param = SharedParamsConfig.Instance.VISLocalResistanceCoef
        self.cross_section_param = SharedParamsConfig.Instance.VISCrossSection
        self.pressure_loss_param = SharedParamsConfig.Instance.VISPressureLoss
        self.editor_report = EditorReport(doc)

    def flow_m3_h(self, internal_value):
        """Переводит внутренний расход Revit в м3/ч.

        Args:
            internal_value (float): Расход во внутренних единицах Revit.

        Returns:
            float: Расход в м3/ч без округления.
        """
        return UnitUtils.ConvertFromInternalUnits(internal_value, FLOW_UNIT)

    def terminal_flow_m3_h(self, terminal):
        """Возвращает расход воздухораспределителя в м3/ч.

        Args:
            terminal (Element): Воздухораспределитель с RBS_DUCT_FLOW_PARAM.

        Returns:
            float: Значение параметра, переведенное из внутренних единиц Revit.
        """
        return self.flow_m3_h(terminal.GetParamValue(BuiltInParameter.RBS_DUCT_FLOW_PARAM))

    def duct_flow_m3_h(self, duct):
        """Возвращает расход воздуховода в м3/ч.

        Args:
            duct (MEPCurve): Воздуховод с RBS_DUCT_FLOW_PARAM.

        Returns:
            float: Значение параметра расхода без округления.
        """
        return self.flow_m3_h(duct.GetParamValue(BuiltInParameter.RBS_DUCT_FLOW_PARAM))

    def length_mm(self, internal_value):
        """Переводит внутреннюю длину Revit в миллиметры.

        Args:
            internal_value (float): Длина во внутренних единицах Revit.

        Returns:
            float: Длина в мм.
        """
        return UnitUtils.ConvertFromInternalUnits(internal_value, LENGTH_MM_UNIT)

    def length_m(self, internal_value):
        """Переводит внутреннюю длину Revit в метры.

        Args:
            internal_value (float): Длина во внутренних единицах Revit.

        Returns:
            float: Длина в м без округления.
        """
        return UnitUtils.ConvertFromInternalUnits(internal_value, LENGTH_M_UNIT)

    def length_mm_to_internal(self, value):
        """Переводит длину из миллиметров во внутренние единицы Revit.

        Args:
            value (float): Длина в мм.

        Returns:
            float: Длина, пригодная для передачи в свойства и параметры Revit API.
        """
        return UnitUtils.ConvertToInternalUnits(value, LENGTH_MM_UNIT)

    def pressure_pa(self, internal_value):
        """Переводит внутреннее давление Revit в паскали.

        Args:
            internal_value (float): Давление или потеря давления во внутренних единицах Revit.

        Returns:
            float: Давление в Па без округления.
        """
        return UnitUtils.ConvertFromInternalUnits(internal_value, PRESSURE_UNIT)

    def density_kg_m3(self):
        """Читает плотность воздуха из настроек воздуховодов проекта.

        Returns:
            float: Плотность в кг/м3, переведенная из DuctSettings.AirDensity.
        """
        settings = DuctSettings.GetDuctSettings(self.doc)
        return UnitUtils.ConvertFromInternalUnits(settings.AirDensity, DENSITY_UNIT)

    def _selected_system(self, system):
        """Создает контейнер из актуального объекта системы Revit.

        Args:
            system (MechanicalSystem): Система, полученная из текущего документа.

        Returns:
            SelectedSystem: Имя, текущая коллекция DuctNetwork и сама система.
        """
        system_name = system.GetParamValue(BuiltInParameter.RBS_SYSTEM_NAME_PARAM)
        return SelectedSystem(system_name, system.DuctNetwork, system)

    def get_system_elements(self):
        """Проверяет выбор пользователя и возвращает одну систему воздуховодов.

        Returns:
            SelectedSystem: Выбранная система и ее элементы. Неверное количество элементов, другая
            категория или овальные коннекторы вызывают сообщение с exitscript.
        """
        selected_ids = self.uidoc.Selection.GetElementIds()
        if selected_ids.Count != 1:
            forms.alert('Должна быть выделена одна система воздуховодов.', 'Ошибка', exitscript=True)
        system = self.doc.GetElement(selected_ids[0])
        if not system.Category.IsId(BuiltInCategory.OST_DuctSystem):
            forms.alert('Должна быть выделена одна система воздуховодов.', 'Ошибка', exitscript=True)
        selected = self._selected_system(system)
        self.validate_connector_shapes(selected.elements)
        return selected

    def refresh_system(self, selected):
        """Повторно читает ранее выбранную систему после изменения документа.

        Args:
            selected (SelectedSystem): Контейнер предыдущего чтения; используется только Id системы.

        Returns:
            SelectedSystem: Новый контейнер с заново полученными system и DuctNetwork. Повторный
            GetElement нужен потому, что запись метода и КМС может изменить рассчитанные секции.
        """
        # После записи параметров нельзя полагаться на прежний DuctNetwork: секции пересчитываются Revit.
        return self._selected_system(self.doc.GetElement(selected.system.Id))

    def validate_connector_shapes(self, elements):
        """Отклоняет систему, содержащую овальные коннекторы.

        Args:
            elements: Проверяемые элементы сети.

        Returns:
            None. Для неподдерживаемой формы показывается ошибка с exitscript=True.
        """
        if any(connector.Shape == ConnectorProfileType.Oval
               for element in elements
               for connector in self.get_connectors(element)):
            forms.alert('Не предусмотрена обработка овальных коннекторов.',
                        title='Ошибка', exitscript=True)

    def setup_params(self):
        """Создает или проверяет общие параметры, необходимые расчету.

        Настраиваются площадь живого сечения, КМС и потери давления. Управление транзакциями
        делегировано ProjectParameters и вызывающему коду.

        Returns:
            None.
        """
        project_parameters = ProjectParameters.Create(self.doc.Application)
        project_parameters.SetupRevitParams(
            self.doc, [self.cross_section_param, self.coefficient_param, self.pressure_loss_param])

    def get_loss_methods(self):
        """Находит сервер потерь давления с требуемым идентификатором КМС.

        Returns:
            CalculationMethod или None: Метод с Guid COEFF_GUID_CONST. Другие серверы игнорируются,
            поскольку их схема хранения коэффициента может отличаться.
        """
        service_id = ExternalServices.BuiltInExternalServices.DuctFittingAndAccessoryPressureDropService
        service = ExternalServiceRegistry.GetService(service_id)
        for server_id in service.GetRegisteredServerIds():
            server = service.GetServer(server_id)
            if server is not None and str(server_id) == COEFF_GUID_CONST:
                return CalculationMethod(server.GetName(), server, server_id)
        return None

    def set_calculation_method(self, element, method):
        """Устанавливает фитингу или арматуре метод расчета по коэффициенту.

        Args:
            element (Element): Изменяемый элемент; вызывается внутри открытой транзакции.
            method (CalculationMethod): Выбранный сервер расчета.

        Returns:
            None. Запись пропускается, если параметр уже содержит LOSS_GUID_CONST.
        """
        param = element.get_Parameter(BuiltInParameter.RBS_DUCT_FITTING_LOSS_METHOD_SERVER_PARAM)
        if param.AsString() != LOSS_GUID_CONST:
            param.Set(method.server_id.ToString())

    def set_coefficient_value(self, element, method, element_coefficients, write_zero=False):
        """Записывает КМС в Extensible Storage сервера расчета.

        Args:
            element (Element): Для фитинга значение берется из словаря, для арматуры — из параметра.
            method (CalculationMethod): Метод, задающий Schema и Field.
            element_coefficients (dict): Рассчитанные коэффициенты по ElementId фитингов.
            write_zero (bool): Очищает прежний КМС у врезок, исключённых из расчёта коллектора.

        Returns:
            None. Метод вызывается внутри транзакции. Элемент читается из документа повторно, чтобы
            Entity записывалось на актуальный объект, а не на экземпляр старой коллекции.
        """
        local_coefficient = 0
        if element.Category.IsId(BuiltInCategory.OST_DuctFitting):
            local_coefficient = element_coefficients[element.Id]
        if element.Category.IsId(BuiltInCategory.OST_DuctAccessory):
            local_coefficient = element.GetParamValueOrDefault(self.coefficient_param, 0.0)
        param = element.get_Parameter(BuiltInParameter.RBS_DUCT_FITTING_LOSS_METHOD_SERVER_PARAM)
        if (local_coefficient != 0 or write_zero) and param.AsString() != LOSS_GUID_CONST:
            # Повторный GetElement отделяет запись Entity от экземпляра старой DuctNetwork.
            stored_element = self.doc.GetElement(element.Id)
            entity = stored_element.GetEntity(method.schema)
            entity.Set(method.coefficient_field, str(local_coefficient))
            stored_element.SetEntity(entity)

    def get_fittings_and_accessory(self, system_elements):
        """Отбирает фитинги, арматуру и воздухораспределители системы.

        Args:
            system_elements: Элементы DuctNetwork.

        Returns:
            list: Элементы поддерживаемых категорий в порядке UniqueId. До фильтрации каждый элемент
            передается worksharing-трекеру, чтобы проверить доступность всей сети.
        """
        elements = []
        for element in sorted(system_elements, key=lambda e: e.UniqueId):
            self.editor_report.is_element_edited(element)
            if element.InAnyCategory([BuiltInCategory.OST_DuctFitting,
                                      BuiltInCategory.OST_DuctAccessory,
                                      BuiltInCategory.OST_DuctTerminal]):
                elements.append(element)
        return elements

    def get_critical_path(self, system):
        """Читает критический путь и перестраивает производные индексы системы.

        Args:
            system (MechanicalSystem): Актуальный объект системы после требуемых транзакций.

        Returns:
            None. Для приточной системы номера секций разворачиваются; затем заново заполняются
            расходы элементов и позиции на пути.
        """
        self.system = system
        self.critical_path_numbers = list(system.GetCriticalPathSectionNumbers())
        self.system_is_supply = system.SystemType == DuctSystemType.SupplyAir
        if self.system_is_supply:
            self.critical_path_numbers.reverse()
        self.section_indexes = self._get_all_sections_in_system()
        self._rebuild_system_indexes()

    def _rebuild_system_indexes(self):
        """Полностью заменяет кэши расходов секций и позиций критического пути.

        Returns:
            None. Очистка словарей предотвращает смешивание прежнего и нового чтения системы.
            setdefault для позиции сохраняет первое вхождение элемента на пути.
        """
        self._element_section_flows = {}
        self._critical_path_positions = {}
        # Кэш заполняется после очистки: после транзакции старые расходы недопустимы.
        for section_index in self.section_indexes:
            section = self.system.GetSectionByIndex(section_index)
            section_flow = self.flow_m3_h(section.Flow)
            for element_id in section.GetElementIds():
                key = element_id.GetIdValue()
                self._element_section_flows.setdefault(key, []).append(section_flow)
        for position, number in enumerate(self.critical_path_numbers):
            section = self.system.GetSectionByNumber(number)
            for element_id in section.GetElementIds():
                # Элемент может встречаться в нескольких секциях; отчету нужна его первая позиция.
                self._critical_path_positions.setdefault(element_id.GetIdValue(), position)

    def get_critical_path_position(self, element_id):
        """Возвращает сохраненную позицию элемента на критическом пути.

        Args:
            element_id (ElementId): Идентификатор элемента Revit.

        Returns:
            int или None: Нулевая позиция в critical_path_numbers либо None, если элемента нет
            в построенном индексе.
        """
        return self._critical_path_positions.get(element_id.GetIdValue())

    def _get_all_sections_in_system(self):
        """Определяет доступные индексы секций текущей системы.

        Returns:
            list[int]: Отсортированный непрерывный набор индексов. Перебор ограничен 500 и
            прекращается на первой ошибке GetSectionByIndex, поэтому исключение не превращается
            в пустую секцию в середине списка.
        """
        found = set()
        for number in range(0, 500):
            try:
                section = self.system.GetSectionByIndex(number)
            except Exception:
                section = None
            if section is None:
                break
            found.add(number)
        return sorted(found)

    def get_connectors(self, element):
        """Возвращает используемые расчетом коннекторы в стабильном порядке.

        Args:
            element (Element): Семейство MEP, воздуховод, труба или гибкий воздуховод.

        Returns:
            list[Connector]: Коннекторы, отсортированные по Origin и Id. Для обычного воздуховода
            технический ConnectorType.Curve исключается из списка.
        """
        connectors = []
        if isinstance(element, FamilyInstance) and element.MEPModel.ConnectorManager is not None:
            connectors.extend(element.MEPModel.ConnectorManager.Connectors)
        if (element.InAnyCategory([BuiltInCategory.OST_DuctCurves,
                                   BuiltInCategory.OST_PipeCurves,
                                   BuiltInCategory.OST_FlexDuctCurves])
                and isinstance(element, MEPCurve) and element.ConnectorManager is not None):
            if element.Category.IsId(BuiltInCategory.OST_DuctCurves):
                for connector in element.ConnectorManager.Connectors:
                    if connector.ConnectorType != ConnectorType.Curve:
                        connectors.append(connector)
            else:
                connectors.extend(element.ConnectorManager.Connectors)
        return sorted(connectors, key=lambda c: (c.Origin.X, c.Origin.Y, c.Origin.Z, c.Id))

    def get_connector_data_instances(self, element):
        """Создает расчетные представления отобранных коннекторов элемента.

        Args:
            element (Element): Элемент сети.

        Returns:
            list[ConnectorData]: Размеры, площади и расходы в расчетных единицах.
        """
        return [ConnectorData(connector) for connector in self.get_connectors(element)]

    def is_rectangular(self, element):
        """Проверяет, имеет ли элемент или коннектор прямоугольное сечение.

        Args:
            element: Connector, ConnectorData либо элемент, у которого берется первый коннектор
                из детерминированно отсортированного списка get_connectors.

        Returns:
            bool: True только для ConnectorProfileType.Rectangular.
        """
        if isinstance(element, Connector):
            return element.Shape == ConnectorProfileType.Rectangular
        if isinstance(element, ConnectorData):
            return element.connector_element.Shape == ConnectorProfileType.Rectangular
        return self.get_connectors(element)[0].Shape == ConnectorProfileType.Rectangular

    def _get_connector_area(self, connector):
        """Вычисляет площадь круглого или прямоугольного коннектора.

        Args:
            connector (Connector): Коннектор с размерами во внутренних единицах Revit.

        Returns:
            float или None: Площадь в м2; None для необрабатываемой формы.
        """
        if connector.Shape == ConnectorProfileType.Round:
            radius = self.length_mm(connector.Radius)
            return math.pi * ((radius / 1000) ** 2)
        if connector.Shape == ConnectorProfileType.Rectangular:
            height = self.length_mm(connector.Height)
            width = self.length_mm(connector.Width)
            return height / 1000 * width / 1000
        return None

    def get_element_area(self, element):
        """Определяет расчетную площадь живого сечения элемента в м2.

        Args:
            element: ConnectorData, Connector либо элемент с HVAC-коннекторами.

        Returns:
            float: Для обычного элемента — минимальная площадь среди DomainHvac-коннекторов.
            Если таких коннекторов нет, команда прерывается с указанием Id элемента.
        """
        if isinstance(element, ConnectorData):
            return element.area
        if isinstance(element, Connector):
            return self._get_connector_area(element)
        hvac_connectors = [connector for connector in self.get_connectors(element)
                           if connector.Domain == Domain.DomainHvac]
        if not hvac_connectors:
            forms.alert('Не удалось определить площадь одного из элементов. ID: '
                        + str(element.Id), 'Ошибка', exitscript=True)
        # Для скорости используется наименьшее живое сечение среди HVAC-коннекторов элемента.
        return min(self._get_connector_area(connector) for connector in hvac_connectors)

    def get_element_sections_flows(self, element, return_terminal_flow=True):
        """Возвращает расходы элемента из построенного индекса секций.

        Args:
            element (Element): Элемент системы.
            return_terminal_flow (bool): Для терминала при True возвращать RBS_DUCT_FLOW_PARAM
                вместо списка расходов секций.

        Returns:
            list[float]: Значения в м3/ч. Пустой список означает отсутствие элемента в кэше.
        """
        if element.Category.IsId(BuiltInCategory.OST_DuctTerminal) and return_terminal_flow:
            return [self.terminal_flow_m3_h(element)]
        return list(self._element_section_flows.get(element.Id.GetIdValue(), []))

    def get_segment_length_m(self, section, element_id):
        """Читает длину сегмента элемента в указанной секции.

        Args:
            section (Section): Секция системы Revit.
            element_id (ElementId): Идентификатор элемента.

        Returns:
            float или str: Длина в м без округления; символ '-' при ошибке Revit API.
        """
        try:
            return self.length_m(section.GetSegmentLength(element_id))
        except Exception:
            return '-'

    def get_duct_pressure_drop_pa(self, section, element, trace=None, length_m=None):
        """Возвращает рассчитанные Revit потери давления воздуховода в секции.

        Args:
            section (Section): Секция, содержащая воздуховод.
            element (Element): Воздуховод, для которого вызывается GetPressureDrop.
            trace (CalculationTrace): Необязательный получатель фактического источника и значения.
            length_m (float): Уже прочитанная длина сегмента для контекста отчета.

        Returns:
            float: Потери давления в Па без округления.
        """
        internal_value = section.GetPressureDrop(element.Id)
        result = self.pressure_pa(internal_value)
        if trace is not None:
            trace.record_value(
                'Потери давления воздуховода', result, result_unit='Па',
                source='Revit MEPSection.GetPressureDrop, преобразовано в Па',
                detail=('GetPressureDrop({0}) = {1} (внутренние единицы Revit); '
                        'секция {2}; длина {3} м').format(
                            element.Id.GetIdValue(), number_text(internal_value),
                            section.Number, number_text(length_m)))
        return result
