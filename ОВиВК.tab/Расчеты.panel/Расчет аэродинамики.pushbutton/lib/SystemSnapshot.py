# -*- coding: utf-8 -*-
"""Локальные эталоны аэродинамики. Совместимо с IronPython 2.7 / Revit 2022.

Экспорт сохраняет исходную сеть, ожидаемые результаты и фактически записанные параметры.
Числа параметров, геометрия коннекторов, длины кривых и flow_internal остаются во внутренних
единицах Revit; поля _m, _m2, _m3_h, _m_s, _pa и density_kg_m3 выражены в указанных единицах.

Для каждой системы создается новый AerodynamicsCalculation. Все изменения объединяются
TransactionGroup и откатываются после снятия output_network: JSON фиксирует результат записи,
но проект пользователя остается без этих изменений.
"""

import datetime
import hashlib
import io
import json
import os
import subprocess
import traceback
import clr
import dosymep

clr.ImportExtensions(dosymep.Revit)
clr.ImportExtensions(dosymep.Bim4Everyone)


def write_json(path, data):
    # allow_nan=False: NaN и Infinity не должны незаметно стать числовым эталоном.
    """Сохраняет данные в UTF-8 JSON с детерминированным порядком ключей.

    Args:
        path (str): Полный путь к создаваемому или перезаписываемому файлу.
        data: Объект, сериализуемый стандартным json.dumps.

    Returns:
        None. allow_nan=False запрещает NaN и Infinity: поврежденные числа не должны стать
        эталоном. sort_keys и indent облегчают сравнение снимков.
    """
    text = json.dumps(data, ensure_ascii=False, sort_keys=True, indent=2,
                      allow_nan=False)
    with io.open(path, 'w', encoding='utf-8') as stream:
        stream.write(text if isinstance(text, type(u'')) else text.decode('utf-8'))


def code_metadata(script_path):
    """Собирает хэши исходников и идентификаторы текущей ревизии Git.

    Args:
        script_path (str): Путь к script.py; каталог lib сканируется рядом с ним.

    Returns:
        dict: SHA-256 script.py и каждого lib/*.py, а также code_commit и code_branch.
        Хэши описывают фактически экспортируемый рабочий код, включая незакоммиченные правки;
        невозможность определить Git-ревизию считается ошибкой экспорта.
    """
    folder = os.path.dirname(script_path)
    paths = [script_path] + [os.path.join(folder, 'lib', name)
                            for name in sorted(os.listdir(os.path.join(folder, 'lib')))
                            if name.endswith('.py')]
    hashes = {}
    for path in paths:
        with open(path, 'rb') as stream:
            hashes[os.path.relpath(path, folder).replace('\\', '/')] = hashlib.sha256(stream.read()).hexdigest()
    info = {'source_sha256': hashes}
    for key, args in [('code_commit', ['rev-parse', 'HEAD']),
                      ('code_branch', ['rev-parse', '--abbrev-ref', 'HEAD'])]:
        try:
            startup = subprocess.STARTUPINFO()
            startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            info[key] = subprocess.check_output(['git'] + args, cwd=folder,
                                                startupinfo=startup).decode('utf-8').strip()
        except Exception as error:
            raise RuntimeError('Cannot identify Git revision: ' + str(error))
    return info


def identity(element):
    """Возвращает стабильную и числовую идентичность элемента Revit.

    Args:
        element (Element): Элемент модели.

    Returns:
        dict: UniqueId в unique_id и целочисленный ElementId в element_id.
    """
    return {'unique_id': element.UniqueId, 'element_id': element.Id.GetIdValue()}


def parameters(element):
    """Сохраняет исходные значения параметров в единицах Revit без форматирования проекта.

    Args:
        element (Element): Экземпляр, тип или система Revit.

    Returns:
        list[dict]: Параметры, отсортированные по Id и имени. Double, Integer, ElementId и
        String читаются соответствующим методом As*; отсутствующее значение записывается None.
        Для общего параметра сохраняется GUID. AsValueString не используется, поэтому результат
        не зависит от настроек отображения единиц.
    """
    result = []
    for param in element.Parameters:
        item = {'id': param.Id.GetIdValue(), 'name': param.Definition.Name,
                'storage_type': str(param.StorageType), 'has_value': param.HasValue}
        storage = str(param.StorageType)
        if not param.HasValue:
            item['value'] = None
        elif storage == 'Double':
            item['value'] = param.AsDouble()
        elif storage == 'Integer':
            item['value'] = param.AsInteger()
        elif storage == 'ElementId':
            item['value'] = param.AsElementId().GetIdValue()
        elif storage == 'String':
            item['value'] = param.AsString()
        else:
            item['value'] = None
        if param.IsShared:
            item['guid'] = str(param.GUID)
        result.append(item)
    return sorted(result, key=lambda p: (p['id'], p['name']))


def xyz(point):
    """Преобразует точку или вектор Revit в список трех координат.

    Args:
        point (XYZ): Точка или базисный вектор.

    Returns:
        list[float]: [X, Y, Z] во внутренних единицах точки либо в компонентах вектора.
    """
    return [point.X, point.Y, point.Z]


def connector_data(connector):
    """Сохраняет свойства коннектора и его ссылки на соседние элементы.

    Args:
        connector (Connector): Коннектор элемента сети.

    Returns:
        dict: Идентификатор, домен, тип, доступные свойства и отсортированные references.
        Origin, Radius, Width, Height и Flow остаются во внутренних единицах Revit, Angle — в
        радианах API. Ошибки свойств попадают в unavailable, чтобы один логический или не-HVAC
        коннектор не отменял экспорт всей сети.
    """
    result = {'id': connector.Id, 'domain': str(connector.Domain),
              'connector_type': str(connector.ConnectorType)}
    # Логические и не-HVAC коннекторы могут не иметь части свойств; ошибки сохраняем поименно.
    unavailable = {}
    for name in ['IsConnected', 'Origin', 'Direction', 'Shape', 'Flow', 'Angle',
                 'Radius', 'Width', 'Height', 'CoordinateSystem']:
        try:
            value = getattr(connector, name)
            if name == 'Origin':
                value = xyz(value)
            elif name == 'CoordinateSystem':
                value = {'x': xyz(value.BasisX), 'y': xyz(value.BasisY),
                         'z': xyz(value.BasisZ)}
            elif name in ['Direction', 'Shape']:
                value = str(value)
            result[name] = value
        except Exception as error:
            unavailable[name] = str(error)
    result['unavailable'] = unavailable
    result['references'] = sorted([
        connector_reference(ref) for ref in connector.AllRefs],
        key=lambda r: (r['owner_unique_id'], r['connector_id']))
    return result


def connector_reference(reference):
    owner = reference.Owner
    category = owner.Category
    mep_model = getattr(owner, 'MEPModel', None)
    part_type = getattr(mep_model, 'PartType', None)
    return {'owner_unique_id': owner.UniqueId, 'connector_id': reference.Id,
            'owner_category_id': category.Id.GetIdValue() if category is not None else None,
            'owner_part_type': str(part_type) if part_type is not None else None}


def network_snapshot(ns, system):
    """Снимает элементы, типы, параметры, коннекторы и геометрию сети.

    Args:
        ns (dict): Глобальное пространство команды с активным doc.
        system (MechanicalSystem): Экспортируемая система.

    Returns:
        dict: Детерминированно отсортированные элементы, уникальные типы и параметры системы.
        BaseEquipment добавляется, если его нет в DuctNetwork. Длины и Tessellate сохраняются
        во внутренних единицах Revit; типы дедуплицируются по UniqueId.
    """
    doc = ns['doc']
    elements = list(system.DuctNetwork)
    if system.BaseEquipment is not None and all(e.Id != system.BaseEquipment.Id for e in elements):
        elements.append(system.BaseEquipment)
    result, types = [], {}
    for element in sorted(elements, key=lambda e: e.UniqueId):
        item = identity(element)
        item['category_id'] = element.Category.Id.GetIdValue()
        item['parameters'] = parameters(element)
        element_type = doc.GetElement(element.GetTypeId())
        if element_type is not None:
            item['type_unique_id'] = element_type.UniqueId
            if element_type.UniqueId not in types:
                types[element_type.UniqueId] = parameters(element_type)
        manager = getattr(element, 'ConnectorManager', None)
        if manager is None and getattr(element, 'MEPModel', None) is not None:
            manager = element.MEPModel.ConnectorManager
        connectors = list(manager.Connectors) if manager is not None else []
        item['connectors'] = sorted([connector_data(c) for c in connectors],
                                    key=lambda c: c['id'])
        if hasattr(element, 'MEPModel') and element.MEPModel is not None:
            item['part_type'] = str(element.MEPModel.PartType) if hasattr(element.MEPModel, 'PartType') else None
        location = element.Location
        if location is not None and hasattr(location, 'Curve'):
            curve = location.Curve
            item['curve'] = {'length_internal': curve.Length,
                             'tessellation_internal': [xyz(p) for p in curve.Tessellate()]}
            if curve.IsBound:
                item['curve']['endpoints_internal'] = [xyz(curve.GetEndPoint(i)) for i in (0, 1)]
        elif location is not None and hasattr(location, 'Point'):
            item['location_point_internal'] = xyz(location.Point)
        result.append(item)
    return {'elements': result, 'types': types, 'system_parameters': parameters(system),
            'system_type_parameters': parameters(doc.GetElement(system.GetTypeId()))}


def fresh_calculation(ns):
    """Создает новый расчетный объект для одной экспортируемой системы.

    Args:
        ns (dict): Глобальное пространство команды с doc, uidoc и view.

    Returns:
        AerodynamicsCalculation: Новый объект, также сохраненный в ns['calculation']. Новые
        RevitIO и CalculationInputPreparer исключают перенос кэшей между системами.
    """
    from calculation import AerodynamicsCalculation
    ns['calculation'] = AerodynamicsCalculation(ns['doc'], ns['uidoc'], ns['view'])
    return ns['calculation']


class PlainOutput(object):
    """Минимальная замена окна pyRevit для машиночитаемого снимка.
    """
    def linkify(self, element_id):
        """Возвращает числовой Id вместо интерактивной ссылки на элемент.

        Args:
            element_id (ElementId): Идентификатор элемента Revit.

        Returns:
            str: Decimal Id; в JSON-снимке не требуется разметка ссылок pyRevit.
        """
        return str(element_id.GetIdValue())


def section_snapshot(doc, section, index):
    return {'index': index, 'number': section.Number, 'flow_internal': section.Flow,
            'element_unique_ids': sorted(doc.GetElement(i).UniqueId for i in section.GetElementIds())}


def section_elements_snapshot(doc, system, path_numbers, categories):
    records = []
    for number in path_numbers:
        section = system.GetSectionByNumber(number)
        elements = sorted((doc.GetElement(i) for i in section.GetElementIds()),
                          key=lambda element: element.UniqueId)
        for element in elements:
            record = {'section_number': number, 'element_unique_id': element.UniqueId,
                      'segment_length_internal': None, 'duct_pressure_drop_internal': None}
            try:
                record['segment_length_internal'] = section.GetSegmentLength(element.Id)
            except Exception:
                record['segment_length_status'] = 'unavailable'
            else:
                record['segment_length_status'] = 'ok'
            if element.InAnyCategory([categories.OST_DuctCurves, categories.OST_FlexDuctCurves]):
                try:
                    record['duct_pressure_drop_internal'] = section.GetPressureDrop(element.Id)
                except Exception:
                    record['duct_pressure_drop_status'] = 'unavailable'
                else:
                    record['duct_pressure_drop_status'] = 'ok'
            else:
                record['duct_pressure_drop_status'] = 'not_applicable'
            records.append(record)
    return records


def calculate_snapshot(ns, system, snapshot):
    """Выполняет расчет внутри открытой группы транзакций и собирает expected.

    Args:
        ns (dict): Глобальное пространство команды с doc и свежим calculation.
        system (MechanicalSystem): Экспортируемая система.

    Returns:
        dict: Плотность в кг/м3, исходный порядок номеров критического пути, секции с
        flow_internal, КМС, точные element_results, отчет и два итога в Па. После run система
        читается повторно, поскольку транзакции метода и коэффициентов обновили секции. Сам метод
        не откатывает изменения — это обязанность export_selected.
    """
    from revit_io import SelectedSystem
    calculation = ns['calculation']
    selected = SelectedSystem(system.Name, system.DuctNetwork, system)
    for element in selected.elements:
        for connector in calculation.io.get_connectors(element):
            if str(connector.Shape) == 'Oval':
                raise ValueError('Oval connectors are not supported')
    doc = ns['doc']

    def capture(stage, current_system, api):
        path_numbers = list(current_system.GetCriticalPathSectionNumbers())
        sections = [section_snapshot(doc, current_system.GetSectionByIndex(index), index)
                    for index in api.get_section_indexes(current_system)]
        section_numbers = set(section['number'] for section in sections)
        for number in path_numbers:
            if number not in section_numbers:
                sections.append(section_snapshot(doc, current_system.GetSectionByNumber(number), None))
                section_numbers.add(number)
        data = {'critical_path_section_numbers': path_numbers, 'sections': sections}
        if stage == 'before_coefficients':
            data['network'] = network_snapshot(ns, current_system)
        else:
            data['section_elements'] = section_elements_snapshot(doc, current_system, path_numbers,
                                                                 api.categories)
        snapshot[stage] = data

    result = calculation.run(selected, PlainOutput(), snapshot_mode=True, snapshot_capture=capture)
    system = ns['doc'].GetElement(system.Id)
    coefficients = []
    for element_id, value in result.coefficients.items():
        item = identity(ns['doc'].GetElement(element_id))
        item['coefficient'] = value
        coefficients.append(item)
    sections = []
    for index in result.api.section_indexes:
        section = system.GetSectionByIndex(index)
        sections.append(section_snapshot(doc, section, index))
    return {'density_kg_m3': result.density_kg_m3,
            'critical_path_section_numbers': list(system.GetCriticalPathSectionNumbers()),
            'sections': sections,
            'coefficients': sorted(coefficients, key=lambda c: c['unique_id']),
            'element_results': result.snapshot_records,
            'report': result.display_data,
            'total_pa': result.total_pa,
            'total_with_reserve_pa': result.total_with_reserve_pa}


def export_selected(ns, script_path):
    """Экспортирует выбранные системы в отдельный каталог локальных JSON-эталонов.

    Args:
        ns (dict): Глобальное пространство script.py с doc, uidoc, forms и script.
        script_path (str): Путь к script.py для фиксации исходников и Git-ревизии.

    Returns:
        None. До изменения модели сохраняются input и плотность во внутренних единицах. Затем
        TransactionGroup охватывает расчет, output_network читается до RollBack, а файл системы
        записывается после отката. Ошибка одной системы откатывает ее незавершенную группу,
        попадает в manifest.json и не мешает обработать остальные системы.

        Необязательный export-request.json ограничивает пакет положительным max_systems и
        удаляется после чтения. Итоговый manifest содержит статус каждой системы и путь к файлу
        либо трассировку ошибки.
    """
    from Autodesk.Revit.DB import TransactionGroup, BuiltInCategory
    from Autodesk.Revit.DB.Mechanical import DuctSettings
    doc, uidoc = ns['doc'], ns['uidoc']
    ids = list(uidoc.Selection.GetElementIds())
    systems = [doc.GetElement(i) for i in ids]
    if doc.IsFamilyDocument or not systems or any(
            s.Category is None or not s.Category.IsId(BuiltInCategory.OST_DuctSystem) for s in systems):
        ns['forms'].alert(u'Для экспорта выделите только системы воздуховодов.')
        return
    metadata = code_metadata(script_path)
    # Одноразовое ограничение размера пакета для пробного запуска.
    request_path = os.path.join(os.environ['LOCALAPPDATA'], 'HVACExtension',
                                'AerodynamicsSnapshots', 'export-request.json')
    if os.path.isfile(request_path):
        with io.open(request_path, 'r', encoding='utf-8') as stream:
            request = json.load(stream)
        limit = request.get('max_systems')
        if not isinstance(limit, int) or isinstance(limit, bool) or limit < 1:
            raise ValueError('max_systems must be a positive integer')
        systems = sorted(systems, key=lambda s: s.UniqueId)[:limit]
        os.remove(request_path)
    import System
    folder = os.path.join(os.environ['LOCALAPPDATA'], 'HVACExtension', 'AerodynamicsSnapshots',
                          datetime.datetime.now().strftime('%Y%m%d-%H%M%S') + '-' + str(System.Guid.NewGuid())[:8])
    os.makedirs(folder)
    manifest = {'schema_version': 2, 'code': metadata,
                'created_utc': datetime.datetime.utcnow().isoformat() + 'Z',
                'model': {'title': doc.Title, 'project_unique_id': doc.ProjectInformation.UniqueId},
                'revit_version': doc.Application.VersionNumber,
                'revit_build': doc.Application.VersionBuild,
                'units': {'parameters': 'Revit internal units', 'connector_geometry': 'Revit internal units'},
                'systems': []}
    output = ns['script'].get_output()
    manifest['status'] = 'running'
    write_json(os.path.join(folder, 'manifest.json'), manifest)
    for index, system in enumerate(sorted(systems, key=lambda s: s.UniqueId)):
        status = identity(system)
        status['name'] = system.Name
        status['status'] = 'running'
        manifest['systems'].append(status)
        group = TransactionGroup(doc, u'BIM: Снимок аэродинамики (откат)')
        try:
            fresh_calculation(ns)
            snapshot = {'schema_version': 2, 'system': dict(status), 'system_type': str(system.SystemType)}
            status['stage'] = 'input'
            write_json(os.path.join(folder, 'manifest.json'), manifest)
            snapshot['input'] = network_snapshot(ns, system)
            settings = DuctSettings.GetDuctSettings(doc)
            snapshot['input']['air_density_internal'] = settings.AirDensity
            status['stage'] = 'calculation'
            write_json(os.path.join(folder, 'manifest.json'), manifest)
            # Input снимается до Start; все записи расчета входят только в эту группу.
            group.Start()
            snapshot['expected'] = calculate_snapshot(ns, system, snapshot)
            # Output читается до отката: после RollBack записанных параметров уже не будет.
            snapshot['output_network'] = network_snapshot(ns, doc.GetElement(system.Id))
            status['stage'] = 'rollback'
            write_json(os.path.join(folder, 'manifest.json'), manifest)
            # Откат убирает изменения проекта, но собранные expected и output_network сохраняются.
            group.RollBack()
            filename = str(status['element_id']) + '.json'
            write_json(os.path.join(folder, filename), snapshot)
            status.update({'status': 'ok', 'file': filename})
        except Exception:
            if group.HasStarted() and not group.HasEnded():
                # При ошибке незавершенная группа тоже откатывается, чтобы не оставить часть записей.
                group.RollBack()
            status.update({'status': 'failed', 'error': traceback.format_exc()})
        finally:
            group.Dispose()
        write_json(os.path.join(folder, 'manifest.json'), manifest)
        print(u'{}/{}: {} — {}'.format(index + 1, len(systems), status['name'], status['status']))
    successful = sum(s['status'] == 'ok' for s in manifest['systems'])
    manifest['status'] = 'completed' if successful == len(systems) else 'completed_with_errors'
    write_json(os.path.join(folder, 'manifest.json'), manifest)
    output.print_md(u'**JSON: сохранено {} из {} систем.**'.format(successful, len(systems)))
    print(folder)
