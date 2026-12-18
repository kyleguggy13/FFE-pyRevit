# -*- coding: utf-8 -*-
"""Refresh selected electrical detail items without rearranging the drawing.

Revit 2025/2026: read 64-bit model IDs and validate both ends of note links.
Use one subtransaction per pair so an unavailable element cannot block others.
"""

__title__ = "Elec Equip Sync"
__version__ = "Version = v0.2"
__doc__ = """Refresh selected detail items from their associated electrical equipment.

Select detail items and run Sync, or pick them when prompted.
SLD Browser symbols refresh their instance labels. Select either member of
a switchboard to update the pair. Drafting-only symbols are skipped.
For an older, unlinked item whose note has moved, select just that item
and its text note together once to establish the link.

12.17.2026 - v0.1 BETA
Author: Joshua Zolla/Kyle Guggenheim"""

import traceback

import clr
clr.AddReference("RevitAPI")
clr.AddReference("RevitAPIUI")

from System import Int64
from Autodesk.Revit.DB import (
    BuiltInCategory, ElementId, ElementTypeGroup, FamilyInstance,
    FilteredElementCollector, StorageType, SubTransaction, TextNote, TextNoteType,
    Transaction, XYZ,
)
from Autodesk.Revit.Exceptions import OperationCanceledException, RegenerationFailedException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from pyrevit import forms
from ffe_sld import GetMarker, IndexView, SyncPlacement

from ffe_electrical_equipment import (
    Edit, GetDefaultType, GetLabel, GetLink, LinkNote, MODEL_ID, SetDetailIds,
)


def IsInstance(element, category):
    """Reject types, links, model equipment picks and unrelated detail objects."""
    return (isinstance(element, FamilyInstance) and element.Category is not None
            and element.Category.Id.Value == int(category))


class DetailFilter(ISelectionFilter):
    """Pick whole detail instances only."""

    def AllowElement(self, element):
        return IsInstance(element, BuiltInCategory.OST_DetailComponents)

    def AllowReference(self, reference, position):
        return False


def GetSelection(uidoc):
    """Allow one explicitly selected note to pair with one older symbol."""
    ids = list(uidoc.Selection.GetElementIds())
    if not ids:
        references = uidoc.Selection.PickObjects(
            ObjectType.Element, DetailFilter(), "Select electrical detail items to sync")
        ids = [reference.ElementId for reference in references]
    selected = [uidoc.Document.GetElement(key) for key in ids]
    items = [e for e in selected if IsInstance(e, BuiltInCategory.OST_DetailComponents)]
    notes = [e for e in selected if isinstance(e, TextNote)]
    explicit = notes[0] if len(selected) == 2 and len(items) == len(notes) == 1 else None
    return items, explicit


def GetModelEquipment(doc, item, link):
    """Honor the model ID parameter. Use the stored reference if the field is absent."""
    fields = item.GetParameters(MODEL_ID)
    if not fields and link:
        modelId = link[1]
    elif len(fields) != 1 or not fields[0].HasValue:
        raise ValueError(u"Missing or ambiguous {}".format(MODEL_ID))
    else:
        field = fields[0]
        if field.StorageType == StorageType.ElementId:
            modelId = field.AsElementId()
        elif field.StorageType == StorageType.Integer:
            modelId = ElementId(Int64(field.AsInteger()))
        elif field.StorageType == StorageType.String:
            text = (field.AsString() or u"").strip()
            if not text.isdigit():
                raise ValueError(u"Invalid {}".format(MODEL_ID))
            modelId = ElementId(Int64.Parse(text))
        else:
            raise ValueError(u"Unsupported storage for {}".format(MODEL_ID))
    equipment = doc.GetElement(modelId)
    if not IsInstance(equipment, BuiltInCategory.OST_ElectricalEquipment):
        raise ValueError(u"Electrical equipment {} was not found".format(modelId.Value))
    return equipment


def GetLegacyNote(doc, item, explicit, notesByView):
    """Accept an explicit pair or the unique original grid offset, never the nearest note."""
    if explicit is not None:
        if explicit.OwnerViewId != item.OwnerViewId or GetLink(explicit):
            raise ValueError("Selected note belongs to another view or pair")
        return explicit

    view = doc.GetElement(item.OwnerViewId)
    key = view.Id.Value
    if key not in notesByView:
        notesByView[key] = []
        for note in FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(TextNote):
            if not GetLink(note):
                box = note.get_BoundingBox(view)
                if box:
                    notesByView[key].append((note, box.Min.X, (box.Min.Y + box.Max.Y) / 2.0))

    box = item.get_BoundingBox(view)
    x = box.Max.X + view.Scale / 96.0
    y = (box.Min.Y + box.Max.Y) / 2.0
    matches = [note for note, left, center in notesByView[key]
               if abs(left - x) < 1e-5 and abs(center - y) < 1e-5]
    if len(matches) != 1 or GetLink(matches[0]):
        raise ValueError("Select just this detail and its text note together to link them")
    return matches[0]


def SyncItem(doc, item, explicit, notesByView, warnings):
    """Refresh one validated pair in place and restore a deleted linked note."""
    link = GetLink(item)
    equipment = GetModelEquipment(doc, item, link)
    label = GetLabel(equipment, warnings)
    if not link:
        note = GetLegacyNote(doc, item, explicit, notesByView)
    else:
        note = doc.GetElement(link[0])
        if note is not None:
            reverse = GetLink(note)
            if (not isinstance(note, TextNote) or note.OwnerViewId != item.OwnerViewId
                    or not reverse or reverse[0] != item.Id):
                raise ValueError("Text note link belongs to another item or view")

    if note is None:
        view = doc.GetElement(item.OwnerViewId)
        box = item.get_BoundingBox(view)
        point = XYZ(box.Max.X + view.Scale / 96.0, box.Max.Y, 0.0)
        typeId = GetDefaultType(doc, ElementTypeGroup.TextNoteType, TextNoteType)
        note = TextNote.Create(doc, view.Id, point, label, typeId)
    elif note.Text.rstrip(u"\r\n") != label:
        note.Text = label
    if not link or link[0] != note.Id or link[1] != equipment.Id:
        LinkNote(item, note, equipment.Id.Value)
    SetDetailIds(item, equipment.Id.Value, warnings)


def SyncEquipment(doc, items, explicit, warnings):
    """Commit successful pairs as a single undoable edit."""
    synced = 0
    notesByView = {}
    byView, completed = {}, set()
    with Edit(Transaction(doc, "Sync electrical equipment")):
        for item in items:
            try:
                marker = GetMarker(item)
                if marker and marker.Kind == "Drafting":
                    continue
                if marker:
                    viewKey = item.OwnerViewId.Value
                    key = (viewKey, marker.Placement)
                    if key in completed:
                        synced += 1
                        continue
                    if viewKey not in byView:
                        byView[viewKey] = IndexView(doc, item.OwnerViewId)[0]
                    members = byView[viewKey][marker.Placement]
                with Edit(SubTransaction(doc)):
                    if marker:
                        SyncPlacement(doc, members, warnings)
                    else:
                        SyncItem(doc, item, explicit, notesByView, warnings)
                if marker:
                    completed.add(key)
                synced += 1
            except (OperationCanceledException, RegenerationFailedException):
                raise
            except Exception as error:
                warnings.append(u"Skipped detail {} - {}".format(item.Id.Value, error))
    return synced


def RunCommand():
    """Read selection before starting a transaction and report individual failures."""
    uidoc = __revit__.ActiveUIDocument
    if uidoc is None or uidoc.Document.IsFamilyDocument:
        forms.alert("Open a Revit project before running Elec Equip Sync.")
        return
    doc = uidoc.Document
    if doc.IsReadOnly or doc.IsModifiable:
        forms.alert("Open an editable project and finish any active edit before syncing.")
        return
    items, explicit = GetSelection(uidoc)
    if not items:
        forms.alert("Select electrical detail items to sync.")
        return
    warnings = []
    synced = SyncEquipment(doc, items, explicit, warnings)
    print(u"Synced {} detail items. Skipped {}.".format(synced, len(items) - synced))
    for warning in warnings:
        print(warning)


if __name__ == "__main__":
    try:
        RunCommand()
    except OperationCanceledException:
        pass
    except Exception as error:
        print(traceback.format_exc())
        forms.alert(u"Elec Equip Sync could not finish.\n\n{}".format(error))
