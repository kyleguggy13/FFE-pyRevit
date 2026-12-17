# -*- coding: utf-8 -*-
"""Exercise electrical equipment placement with pyrevit run and a sample RVT.

Key behaviors: validate IDs, geometry, reruns and rollback without saving.
Revit 2025/2026: run with the matching Snowdon electrical sample.
Design: add temporary instance parameters only in the background test model.
"""
import os
import sys
import tempfile
import traceback

from pyrevit import HOST_APP, DB

root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
extension = os.path.join(root, "FFE-pyRevit.extension")
split = os.path.join(extension, "FFE-pyRevit.tab", "BetaTools.panel",
                     "ElectricalSingleLines.splitpushbutton")
bundle = os.path.join(split, "ElectricalSingleLines.pushbutton")


def BindTestIds(doc, api):
    """Give sample detail items the two text fields used by the command."""
    app = doc.Application
    original = app.SharedParametersFilename
    handle, path = tempfile.mkstemp(suffix=".txt")
    os.close(handle)
    try:
        app.SharedParametersFilename = path
        group = app.OpenSharedParameterFile().Groups.Create("Test IDs")
        categories = app.Create.NewCategorySet()
        categories.Insert(doc.Settings.Categories.get_Item(DB.BuiltInCategory.OST_DetailComponents))
        with api["Edit"](DB.Transaction(doc, "Bind test IDs")):
            for name in ("ElementId", "ElementId_Associated Model Element"):
                options = DB.ExternalDefinitionCreationOptions(name, DB.SpecTypeId.String.Text)
                definition = group.Definitions.Create(options)
                assert doc.ParameterBindings.Insert(definition, app.Create.NewInstanceBinding(categories))
    finally:
        app.SharedParametersFilename = original
        os.remove(path)


def CheckGeometry(doc, view, labels):
    """Check view ownership, both ID values, note contents and separation."""
    def Elements(cls):
        return list(DB.FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(cls))

    symbols = Elements(DB.FamilyInstance)
    notes = Elements(DB.TextNote)
    assert not Elements(DB.CurveElement), "Unexpected lines"
    assert sorted(n.Text.strip() for n in notes) == sorted(labels.values())
    modelIds = []
    for item in symbols:
        assert item.LookupParameter("ElementId").AsString() == str(item.Id.Value)
        modelIds.append(item.LookupParameter("ElementId_Associated Model Element").AsString())
    assert sorted(modelIds) == sorted(str(key) for key in labels)
    boxes = []
    for element in symbols + notes:
        box = element.get_BoundingBox(view)
        for other in boxes:
            assert (other.Max.X <= box.Min.X or other.Min.X >= box.Max.X
                    or other.Max.Y <= box.Min.Y or other.Min.Y >= box.Max.Y), "Overlap"
        boxes.append(box)


def CheckSync(doc, view, labels):
    """Check moved, legacy, deleted and unselected notes in a real drafting view."""
    api = {"__name__": "smoke", "__file__": os.path.join(split, "ElecEquipSync.pushbutton", "script.py")}
    execfile(api["__file__"], api)
    from ffe_electrical_equipment import GetLink, GetLinkSchema
    items = list(DB.FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(DB.FamilyInstance))
    moved, legacy, deleted, untouched, invalid = items[:5]
    notes = [doc.GetElement(GetLink(item)[0]) for item in items[:5]]
    expected = [labels[GetLink(item)[1].Value] for item in items[:5]]
    with api["Edit"](DB.Transaction(doc, "Simulate manual drafting")):
        notes[0].Text = "stale"
        notes[3].Text = "manual"
        notes[4].Text = "invalid"
        DB.ElementTransformUtils.MoveElement(doc, notes[0].Id, DB.XYZ(10, 10, 0))
        moved.LookupParameter("ElementId").Set("123")
        legacy.DeleteEntity(GetLinkSchema())
        notes[1].DeleteEntity(GetLinkSchema())
        doc.Delete(notes[2].Id)
        invalid.LookupParameter("ElementId_Associated Model Element").Set("broken")
    point = notes[0].Coord
    origin = moved.Location.Point
    warnings = []
    count = api["SyncEquipment"](doc, [invalid, moved, legacy, deleted], None, warnings)
    print("Synced: {}, warnings: {}".format(count, warnings))
    assert count == 3 and len(warnings) == 1
    assert moved.LookupParameter("ElementId").AsString() == str(moved.Id.Value)
    assert notes[0].Coord.IsAlmostEqualTo(point) and origin.IsAlmostEqualTo(moved.Location.Point)
    assert GetLink(moved)[0] == notes[0].Id and GetLink(legacy)[0] == notes[1].Id
    assert notes[3].Text.strip() == "manual" and notes[4].Text.strip() == "invalid"
    for i, item in enumerate((moved, legacy, deleted)):
        note = doc.GetElement(GetLink(item)[0])
        assert note.Text.strip() == expected[i] and GetLink(note)[0] == item.Id
    assert api["SyncEquipment"](doc, [moved, legacy, deleted], None, warnings) == 3
    assert len(warnings) == 1
    assert DB.FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(DB.TextNote).GetElementCount() == len(items)


def CheckDrawing(doc):
    """Validate all equipment and distinct output on rerun."""
    sys.path.insert(0, os.path.join(bundle, "lib"))
    sys.path.insert(0, os.path.join(extension, "lib"))
    api = {"__name__": "smoke", "__file__": os.path.join(bundle, "script.py")}
    execfile(api["__file__"], api)
    BindTestIds(doc, api)
    details = api["GetDetailTypes"](doc)
    assert details, "No point-based detail families in the sample"
    warnings = []
    equipment = api["GetEquipment"](doc)
    expected = (DB.FilteredElementCollector(doc).OfCategory(DB.BuiltInCategory.OST_ElectricalEquipment)
                .WhereElementIsNotElementType())
    assert len(equipment) == expected.GetElementCount() > 1
    order = sorted(equipment)
    labels = {key: api["GetLabel"](item, warnings) for key, item in equipment.items()}
    choices = sorted(details)
    symbols = {key: details[choices[i % min(len(choices), 2)]] for i, key in enumerate(order)}
    print("Equipment: {}, detail choices: {}".format(len(order), choices[:2]))
    views = []
    for run in range(2):
        view, included = api["GenerateSingleLine"](doc, order, symbols, labels, warnings)
        print("View: {}, placed: {}, warnings: {}".format(view.Name, len(included), warnings))
        assert view.Scale == 12 and included == order
        assert view.Name not in views
        views.append(view.Name)
        CheckGeometry(doc, view, labels)
    CheckSync(doc, view, labels)

    def FailLayout(*args):
        raise ValueError("Simulated layout failure")

    api["BuildEquipmentGrid"] = FailLayout
    try:
        api["GenerateSingleLine"](doc, order, symbols, labels, warnings)
        raise AssertionError("Expected layout failure")
    except ValueError as error:
        assert str(error) == "Simulated layout failure"
    assert not doc.IsModifiable
    assert all(v.Name in views for v in DB.FilteredElementCollector(doc).OfClass(DB.ViewDrafting)
               if v.Name.startswith("Electrical Single-Line - Equipment"))

    # Exercise the actual WPF controls without showing a modal window.
    counts = api["Counter"](api["GetTypeKey"](item.Symbol) for item in equipment.values())
    saved = {key: choices[0] for key in counts}
    missing = sorted(counts)[0]
    del saved[missing]
    dialog = api["MappingDialog"](counts, details, saved, 0)
    assert not dialog.generateButton.IsEnabled
    dialog._pickers[missing].SelectedIndex = 0
    assert dialog.generateButton.IsEnabled
    dialog._Generate(None, None)
    assert all(dialog.Result[key] == choices[0] for key in counts)


if __name__ == "__main__":
    try:
        document = HOST_APP.app.OpenDocumentFile(__models__[0])
        try:
            CheckDrawing(document)
        finally:
            document.Close(False)
        print("PASS - electrical one-line smoke test")
    except Exception:
        print(traceback.format_exc())
        raise
