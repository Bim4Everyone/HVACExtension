# -*- coding: utf-8 -*-
"""Навигация Revit из немодального отчета через ExternalEvent."""
import threading

from Autodesk.Revit.DB import ElementId
from Autodesk.Revit.UI import ExternalEvent, ExternalEventRequest, IExternalEventHandler
from System.Collections.Generic import List


class ShowElementHandler(IExternalEventHandler):
    """Выполняет один последний запрос на показ элемента в контексте Revit."""

    def __init__(self, uidoc):
        self._document = uidoc.Document
        self._external_event = None
        self._pending_element_id = None
        self._raise_pending = False
        self._closed = False
        self._lock = threading.Lock()

    def GetName(self):
        return 'AerodynamicsReport.ShowElement'

    def request(self, element_id):
        """Ставит только ElementId в однослотовую очередь без обращения к Revit API."""
        with self._lock:
            if self._closed:
                return False
            self._pending_element_id = element_id
            if self._raise_pending:
                return True
            self._raise_pending = True
            external_event = self._external_event
        try:
            request_result = external_event.Raise()
            if request_result not in (ExternalEventRequest.Accepted,
                                      ExternalEventRequest.Pending):
                with self._lock:
                    self._pending_element_id = None
                    self._raise_pending = False
                return False
            return True
        except Exception:
            with self._lock:
                self._pending_element_id = None
                self._raise_pending = False
            return False

    def Execute(self, app):
        with self._lock:
            if self._closed:
                return
            element_id = self._pending_element_id
            self._pending_element_id = None
            self._raise_pending = False
            document = self._document
        if element_id is None or document is None:
            return
        try:
            active_uidoc = app.ActiveUIDocument
            if active_uidoc is None:
                return
            active_document = active_uidoc.Document
            if (active_document is None or not active_document.IsValidObject
                    or not document.IsValidObject
                    or not active_document.Equals(document)):
                return
            if active_document.GetElement(element_id) is None:
                return
            active_uidoc.ShowElements(element_id)
            selection = List[ElementId]()
            selection.Add(element_id)
            active_uidoc.Selection.SetElementIds(selection)
        except Exception:
            return

    def close(self):
        with self._lock:
            self._closed = True
            self._pending_element_id = None
            self._raise_pending = False
            self._external_event = None
            self._document = None


class RevitElementNavigator(object):
    """Владеет ExternalEvent и освобождает его вместе с окном отчета."""

    def __init__(self, uidoc):
        self._handler = ShowElementHandler(uidoc)
        self._external_event = ExternalEvent.Create(self._handler)
        self._handler._external_event = self._external_event
        self._window = None
        self._on_close = None
        self._closed = False

    def request(self, element_id):
        if self._closed or self._handler is None:
            return False
        return self._handler.request(element_id)

    def attach(self, window, on_close=None):
        self._window = window
        self._on_close = on_close
        window.Closed += self._window_closed

    def _window_closed(self, sender, args):
        self.close()

    def close(self):
        if self._closed:
            return
        self._closed = True
        window = self._window
        on_close = self._on_close
        handler = self._handler
        external_event = self._external_event
        self._window = None
        self._on_close = None
        self._handler = None
        self._external_event = None
        if window is not None:
            window.Closed -= self._window_closed
        if handler is not None:
            handler.close()
        if external_event is not None:
            try:
                external_event.Dispose()
            except Exception:
                pass
        if on_close is not None:
            on_close()
