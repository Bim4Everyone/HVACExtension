#! /usr/bin/env python
# -*- coding: utf-8 -*-
"""Точка входа команды аэродинамического расчета в pyRevit.

Обычный запуск обрабатывает одну выделенную систему и показывает отчет. Множественный
выбор, запуск с Shift либо файл запроса экспорта переключают команду на сохранение
локальных JSON-снимков. Весь расчет выполняется в контексте активного документа Revit.
"""

import os

__persistentengine__ = True

import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
clr.AddReference('dosymep.Revit.dll')
clr.AddReference('dosymep.Bim4Everyone.dll')
import dosymep
clr.ImportExtensions(dosymep.Revit)
clr.ImportExtensions(dosymep.Bim4Everyone)

from pyrevit import EXEC_PARAMS, forms, script
from dosymep_libs.bim4everyone import *

from calculation import AerodynamicsCalculation
import report


doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument
view = doc.ActiveView


@notification()
@log_plugin(EXEC_PARAMS.command_name)
def script_execute(plugin_logger):
    """Выполняет экспорт снимков либо расчет одной выбранной системы.

    Args:
        plugin_logger: Логгер команды, переданный декоратором log_plugin. В теле функции
            не используется, но аргумент необходим для сигнатуры обертки Bim4Everyone.

    Returns:
        None. Результатом обычной ветки является отчет в окне pyRevit, а экспортной —
        JSON-файлы. Исключения экспорта выводятся с трассировкой, чтобы команда завершила
        обработку без перехода к обычному расчету той же системы.
    """
    # Файл запроса — отдельный сигнал экспорта: он действует даже при выборе одной системы.
    snapshot_request = os.path.join(os.environ['LOCALAPPDATA'], 'HVACExtension',
                                    'AerodynamicsSnapshots', 'export-request.json')
    # Экспортная ветка завершается возвратом, чтобы один запуск не изменял модель дважды.
    if (uidoc.Selection.GetElementIds().Count > 1 or globals().get('__shiftclick__', False)
            or os.path.isfile(snapshot_request)):
        import SystemSnapshot
        try:
            SystemSnapshot.export_selected(globals(), __file__)
        except Exception:
            import traceback
            print(traceback.format_exc())
        return
    if doc.IsFamilyDocument:
        forms.alert('Надстройка не предназначена для работы с семействами', 'Ошибка', exitscript=True)
    # Calculation инкапсулирует транзакции и повторное чтение системы после записи параметров.
    calculation = AerodynamicsCalculation(doc, uidoc, view)
    selected_system = calculation.io.get_system_elements()
    # Интерактивный отчет использует числовые Id и не создает HTML-ссылки pyRevit.
    result = calculation.run(selected_system, None, trace=True)
    from revit_navigation import RevitElementNavigator
    navigation = RevitElementNavigator(uidoc)
    session = {'window': None, 'navigation': navigation}
    globals()['_report_session'] = session

    def release_report(session=session):
        if globals().get('_report_session') is session:
            globals()['_report_session'] = None

    session['window'] = report.show_network_report(
        result, navigation=navigation, on_close=release_report)


script_execute()
