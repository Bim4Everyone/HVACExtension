# -*- coding: utf-8 -*-
import importlib.util
from pathlib import Path
import sys
import types
import unittest
from unittest import mock


ROOT = Path(__file__).resolve().parents[1]


def load_navigation_module():
    class ElementId(object):
        def __init__(self, value):
            self.Value = value

    class ExternalEventRequest(object):
        Accepted = object()
        Pending = object()
        Denied = object()
        TimedOut = object()

    class ExternalEvent(object):
        created = []

        def __init__(self, handler):
            self.handler = handler
            self.raise_count = 0
            self.disposed = False
            self.request_result = ExternalEventRequest.Accepted

        @classmethod
        def Create(cls, handler):
            event = cls(handler)
            cls.created.append(event)
            return event

        def Raise(self):
            self.raise_count += 1
            return self.request_result

        def Dispose(self):
            self.disposed = True

        def Fire(self, app):
            self.handler.Execute(app)

    class List(object):
        @classmethod
        def __class_getitem__(cls, item_type):
            return cls

        def __init__(self):
            self.items = []

        def Add(self, item):
            self.items.append(item)

    db = types.ModuleType('Autodesk.Revit.DB')
    db.ElementId = ElementId
    ui = types.ModuleType('Autodesk.Revit.UI')
    ui.ExternalEvent = ExternalEvent
    ui.ExternalEventRequest = ExternalEventRequest
    ui.IExternalEventHandler = object
    generic = types.ModuleType('System.Collections.Generic')
    generic.List = List
    modules = {
        'Autodesk': types.ModuleType('Autodesk'),
        'Autodesk.Revit': types.ModuleType('Autodesk.Revit'),
        'Autodesk.Revit.DB': db,
        'Autodesk.Revit.UI': ui,
        'System': types.ModuleType('System'),
        'System.Collections': types.ModuleType('System.Collections'),
        'System.Collections.Generic': generic
    }
    spec = importlib.util.spec_from_file_location(
        'revit_navigation_test_subject', ROOT / 'lib' / 'revit_navigation.py')
    module = importlib.util.module_from_spec(spec)
    with mock.patch.dict(sys.modules, modules):
        spec.loader.exec_module(module)
    return module


class FakeSelection(object):
    def __init__(self):
        self.element_ids = None

    def SetElementIds(self, value):
        self.element_ids = list(value.items)


class FakeDocument(object):
    def __init__(self, elements=None):
        self.IsValidObject = True
        self.elements = elements or {}
        self.requested_ids = []

    def Equals(self, other):
        return other is self

    def GetElement(self, element_id):
        self.requested_ids.append(element_id)
        return self.elements.get(element_id)


class FakeUIDocument(object):
    def __init__(self, document):
        self.Document = document
        self.Selection = FakeSelection()
        self.shown_ids = []
        self.show_error = None

    def ShowElements(self, element_id):
        if self.show_error is not None:
            raise self.show_error
        self.shown_ids.append(element_id)


class FakeEventHook(object):
    def __init__(self):
        self.handlers = []

    def __iadd__(self, handler):
        self.handlers.append(handler)
        return self

    def __isub__(self, handler):
        self.handlers.remove(handler)
        return self

    def fire(self, sender=None):
        for handler in list(self.handlers):
            handler(sender, None)


class FakeWindow(object):
    def __init__(self):
        self.Closed = FakeEventHook()


class RevitNavigationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.navigation_module = load_navigation_module()

    def setUp(self):
        self.element_id = self.navigation_module.ElementId(101)
        self.element = object()
        self.document = FakeDocument({self.element_id: self.element})
        self.uidoc = FakeUIDocument(self.document)
        self.app = types.SimpleNamespace(ActiveUIDocument=self.uidoc)
        self.navigator = self.navigation_module.RevitElementNavigator(self.uidoc)
        self.event = self.navigation_module.ExternalEvent.created[-1]

    def test_clicks_coalesce_and_execute_latest_native_element_id(self):
        later_id = self.navigation_module.ElementId(102)
        self.document.elements[later_id] = object()
        self.assertTrue(self.navigator.request(self.element_id))
        self.assertTrue(self.navigator.request(later_id))
        self.assertEqual(self.event.raise_count, 1)
        self.assertEqual(self.uidoc.shown_ids, [])

        self.event.Fire(self.app)

        self.assertEqual(self.document.requested_ids, [later_id])
        self.assertEqual(self.uidoc.shown_ids, [later_id])
        self.assertEqual(self.uidoc.Selection.element_ids, [later_id])
        self.assertIs(self.navigator._handler._pending_element_id, None)

    def test_invalid_context_missing_elements_and_api_errors_are_silent(self):
        other_document = FakeDocument({self.element_id: self.element})
        self.app.ActiveUIDocument = FakeUIDocument(other_document)
        self.navigator.request(self.element_id)
        self.event.Fire(self.app)
        self.assertEqual(self.document.requested_ids, [])
        self.assertEqual(self.app.ActiveUIDocument.shown_ids, [])

        self.app.ActiveUIDocument = self.uidoc
        self.document.elements = {}
        self.navigator.request(self.element_id)
        self.event.Fire(self.app)
        self.assertEqual(self.uidoc.shown_ids, [])

        self.document.elements = {self.element_id: self.element}
        self.document.IsValidObject = False
        self.navigator.request(self.element_id)
        self.event.Fire(self.app)
        self.assertEqual(self.uidoc.shown_ids, [])

        self.document.IsValidObject = True
        self.uidoc.show_error = RuntimeError('Revit context is unavailable')
        self.navigator.request(self.element_id)
        self.event.Fire(self.app)
        self.assertIsNone(self.uidoc.Selection.element_ids)

        self.app.ActiveUIDocument = None
        self.navigator.request(self.element_id)
        self.event.Fire(self.app)

    def test_raise_results_release_slot_only_for_denied_or_timed_out(self):
        request_results = self.navigation_module.ExternalEventRequest
        cases = [(request_results.Accepted, True),
                 (request_results.Pending, True),
                 (request_results.Denied, False),
                 (request_results.TimedOut, False)]
        for request_result, stays_queued in cases:
            with self.subTest(request_result=request_result):
                navigator = self.navigation_module.RevitElementNavigator(self.uidoc)
                event = self.navigation_module.ExternalEvent.created[-1]
                event.request_result = request_result

                self.assertEqual(navigator.request(self.element_id), stays_queued)
                handler = navigator._handler
                self.assertEqual(handler._raise_pending, stays_queued)
                self.assertIs(handler._pending_element_id,
                              self.element_id if stays_queued else None)
                if not stays_queued:
                    event.request_result = request_results.Accepted
                    self.assertTrue(navigator.request(self.element_id))
                    self.assertEqual(event.raise_count, 2)
                navigator.close()

    def test_closing_detaches_window_disposes_event_and_clears_pending_id(self):
        window = FakeWindow()
        released = []
        self.navigator.attach(window, on_close=lambda: released.append(True))
        self.navigator.request(self.element_id)

        window.Closed.fire()
        window.Closed.fire()

        self.assertTrue(self.event.disposed)
        self.assertEqual(window.Closed.handlers, [])
        self.assertEqual(released, [True])
        self.assertFalse(self.navigator.request(self.element_id))
        self.event.Fire(self.app)
        self.assertEqual(self.uidoc.shown_ids, [])
        self.assertIsNone(self.navigator._window)
        self.assertIsNone(self.navigator._handler)


if __name__ == '__main__':
    unittest.main()
