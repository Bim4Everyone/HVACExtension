# -*- coding: utf-8 -*-
"""Локальные эталоны аэродинамики. Совместимо с IronPython 2.7 / Revit 2022."""
import copy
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
    # allow_nan=False: поврежденные числовые результаты не становятся эталоном.
    text = json.dumps(data, ensure_ascii=False, sort_keys=True, indent=2,
                      allow_nan=False)
    with io.open(path, 'w', encoding='utf-8') as stream:
        stream.write(text if isinstance(text, type(u'')) else text.decode('utf-8'))


def code_metadata(script_path):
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
    return {'unique_id': element.UniqueId, 'element_id': element.Id.GetIdValue()}


def parameters(element):
    """Исходные значения в единицах Revit; не зависят от форматирования проекта."""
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
    return [point.X, point.Y, point.Z]


def connector_data(connector):
    result = {'id': connector.Id, 'domain': str(connector.Domain),
              'connector_type': str(connector.ConnectorType)}
    # Некоторые свойства недоступны для логических и не-HVAC коннекторов.
    unavailable = {}
    for name in ['Origin', 'Direction', 'Shape', 'Flow', 'Angle',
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
        {'owner_unique_id': ref.Owner.UniqueId, 'connector_id': ref.Id}
        for ref in connector.AllRefs], key=lambda r: (r['owner_unique_id'], r['connector_id']))
    return result


def network_snapshot(ns, system):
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
            item['curve'] = {'length_internal': location.Curve.Length,
                             'tessellation_internal': [xyz(p) for p in location.Curve.Tessellate()]}
        result.append(item)
    return {'elements': result, 'types': types, 'system_parameters': parameters(system),
            'system_type_parameters': parameters(doc.GetElement(system.GetTypeId()))}


def fresh_calculators(ns):
    for key, cls in [('calc_lib', ns['CalculatorClassLib'].AerodinamicCoefficientCalculator),
                     ('cross_tee_calculator', ns['CrossTeeCalculator'].CrossTeeCoefficientCalculator),
                     ('transition_elbow_calculator', ns['TransitionElbowCalculator'].TransitionElbowCoefficientCalculator)]:
        instance = cls(ns['doc'], ns['uidoc'], ns['view'])
        # Старые калькуляторы содержат изменяемые коллекции в атрибутах классов.
        # Локальные копии исключают перенос состояния между системами.
        for base in reversed(cls.__mro__):
            for name, value in vars(base).items():
                if isinstance(value, (dict, list, set)):
                    setattr(instance, name, type(value)())
        ns[key] = instance
    ns['editor_report'] = ns['EditorReport']()
    ns['passed_elements'] = []
    ns['fitting_and_terminal_coefficient_cash'] = {}
    ns['_snapshot_records'] = []


class PlainOutput(object):
    def linkify(self, element_id):
        return str(element_id.GetIdValue())


def calculate_snapshot(ns, system):
    from Autodesk.Revit.DB import UnitUtils, UnitTypeId
    selected = ns['SelectedSystem'](system.Name, system.DuctNetwork, system)
    # Проверка поддерживаемых форм выполняется до изменения модели.
    for element in selected.elements:
        for connector in ns['calc_lib'].get_connectors(element):
            if str(connector.Shape) == 'Oval':
                raise ValueError('Oval connectors are not supported')
    ns['setup_params']()
    if ns['get_loss_methods']() is None:
        raise ValueError('Specified coefficient calculation server not found')
    ns['process_method_setup'](selected)
    system = ns['doc'].GetElement(system.Id)
    settings = ns['DuctSettings'].GetDuctSettings(ns['doc'])
    density = UnitUtils.ConvertFromInternalUnits(settings.AirDensity, UnitTypeId.KilogramsPerCubicMeter)
    raw = ns['form_raw_data_list'](system, density, PlainOutput())
    report = ns['prepare_data_to_demonstration'](copy.deepcopy(raw))
    coefficients = []
    for element_id, value in ns['fitting_and_terminal_coefficient_cash'].items():
        item = identity(ns['doc'].GetElement(element_id))
        item['coefficient'] = value
        coefficients.append(item)
    sections = []
    for index in ns['calc_lib'].section_indexes:
        section = system.GetSectionByIndex(index)
        sections.append({'index': index, 'number': section.Number, 'flow_internal': section.Flow,
                         'element_unique_ids': sorted(ns['doc'].GetElement(i).UniqueId for i in section.GetElementIds())})
    return {'density_kg_m3': density,
            'critical_path_section_numbers': list(system.GetCriticalPathSectionNumbers()),
            'sections': sections,
            'coefficients': sorted(coefficients, key=lambda c: c['unique_id']),
            'element_results': ns['_snapshot_records'], 'report': report,
            'total_pa': float(report[-2][8]), 'total_with_reserve_pa': float(report[-1][8])}


def export_selected(ns, script_path):
    from Autodesk.Revit.DB import TransactionGroup, BuiltInCategory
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
    manifest = {'schema_version': 1, 'code': metadata,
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
            fresh_calculators(ns)
            snapshot = {'schema_version': 1, 'system': dict(status), 'system_type': str(system.SystemType)}
            status['stage'] = 'input'
            write_json(os.path.join(folder, 'manifest.json'), manifest)
            snapshot['input'] = network_snapshot(ns, system)
            settings = ns['DuctSettings'].GetDuctSettings(doc)
            snapshot['input']['air_density_internal'] = settings.AirDensity
            status['stage'] = 'calculation'
            write_json(os.path.join(folder, 'manifest.json'), manifest)
            group.Start()
            snapshot['expected'] = calculate_snapshot(ns, system)
            # Снимок записанных параметров также является частью результата команды.
            snapshot['output_network'] = network_snapshot(ns, doc.GetElement(system.Id))
            status['stage'] = 'rollback'
            write_json(os.path.join(folder, 'manifest.json'), manifest)
            group.RollBack()
            filename = str(status['element_id']) + '.json'
            write_json(os.path.join(folder, filename), snapshot)
            status.update({'status': 'ok', 'file': filename})
        except Exception:
            if group.HasStarted() and not group.HasEnded():
                group.RollBack()
            status.update({'status': 'failed', 'error': traceback.format_exc()})
        finally:
            group.Dispose()
        write_json(os.path.join(folder, 'manifest.json'), manifest)
        print(u'{}/{}: {} — {}'.format(index + 1, len(systems), status['name'], status['status']))
    ns.pop('_snapshot_records', None)
    successful = sum(s['status'] == 'ok' for s in manifest['systems'])
    manifest['status'] = 'completed' if successful == len(systems) else 'completed_with_errors'
    write_json(os.path.join(folder, 'manifest.json'), manifest)
    output.print_md(u'**JSON: сохранено {} из {} систем.**'.format(successful, len(systems)))
    print(folder)
