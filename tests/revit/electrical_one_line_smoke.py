# -*- coding: utf-8 -*-
"""Exercise native single-line creation with pyrevit run and a sample RVT.

Key behaviors: find a connected source, place loaded detail items twice and
check generated elements. Close the background document without saving.
Revit 2025/2026: run via pyrevit run with the matching Snowdon electrical sample.
Design: bypass interactive prompts and never change per-user mappings.
"""
import os
import sys
import traceback

from pyrevit import HOST_APP, DB

root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
bundle = os.path.join(root, "FFE-pyRevit.extension", "FFE-pyRevit.tab",
                      "BetaTools.panel", "ElectricalOneLines.pushbutton")


def CheckGeometry(doc, view, labels):
    """Check measured symbol anchors, line direction and label separation after commit."""
    def Elements(cls):
        return list(DB.FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(cls))

    symbols = Elements(DB.FamilyInstance)
    notes = Elements(DB.TextNote)
    assert sorted(n.Text.strip() for n in notes) == sorted(labels.values())
    boxes = []
    for element in symbols + notes:
        box = element.get_BoundingBox(view)
        for other in boxes:
            assert (other.Max.X <= box.Min.X or other.Min.X >= box.Max.X
                    or other.Max.Y <= box.Min.Y or other.Min.Y >= box.Max.Y), "Overlap"
        boxes.append(box)
    anchors = []
    for line in Elements(DB.CurveElement):
        a, b = [line.GeometryCurve.GetEndPoint(i) for i in (0, 1)]
        assert abs(a.X-b.X) < 1e-6 or abs(a.Y-b.Y) < 1e-6
        anchors.extend([a, b])
    for box in boxes[:len(symbols)]:
        assert any(abs(p.X - (box.Min.X+box.Max.X)/2) < 1e-6 and
                   min(abs(p.Y-box.Min.Y), abs(p.Y-box.Max.Y)) < 1e-6
                   for p in anchors), "Feeder misses symbol"


def CheckDrawing(doc):
    """Validate actual view ownership, counts and distinct output on rerun."""
    sys.path.insert(0, os.path.join(bundle, "lib"))
    api = {"__name__": "smoke", "__file__": os.path.join(bundle, "script.py")}
    execfile(api["__file__"], api)
    details = api["GetDetailTypes"](doc)
    assert details, "No point-based detail families in the sample"
    print("Detail types: {}".format(len(details)))
    sources = {}
    for circuit in DB.FilteredElementCollector(doc).OfClass(api["ElectricalSystem"]):
        if circuit.SystemType != api["ElectricalSystemType"].PowerCircuit:
            continue
        panel = circuit.BaseEquipment
        if api["IsEquipment"](panel):
            count = sum(api["IsEquipment"](e) for e in circuit.Elements)
            sources[panel] = sources.get(panel, 0) + count
    assert sources and max(sources.values()) > 0, "No connected electrical equipment"
    source = max(sources, key=sources.get)
    warnings = []
    equipment, order, children = api["GetEquipmentTree"](doc, source, warnings)
    labels = {key: api["GetLabel"](item, warnings)[1] for key, item in equipment.items()}
    print("Source label: {!r}".format(labels[order[0]]))
    choices = sorted(details)
    symbols = {key: details[choices[i % min(len(choices), 2)]] for i, key in enumerate(order)}
    print("Equipment: {}, detail choices: {}".format(len(order), choices[:2]))
    views = []
    for run in range(2):
        view, included, segments = api["GenerateSingleLine"](
            doc, "Test source", order, children, symbols, labels, warnings)
        print("View: {}, placed: {}, segments: {}, warnings: {}".format(
            view.Name, len(included), segments, warnings))
        assert view.Scale == 12 and included == order and len(included) > 1
        assert segments >= len(order) - 1
        assert view.Name not in views
        views.append(view.Name)
        for cls, count in [(DB.FamilyInstance, len(included)), (DB.TextNote, len(included)),
                           (DB.CurveElement, segments)]:
            actual = DB.FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(cls)
            assert actual.GetElementCount() == count, "Unexpected {} count".format(cls)
        CheckGeometry(doc, view, labels)

    # A failure in the final transaction must undo even the new drafting view.
    def FailRouting(*args):
        raise ValueError("Simulated feeder failure")

    api["CreateFeederLines"] = FailRouting
    try:
        api["GenerateSingleLine"](doc, "Rollback", order, children, symbols, labels, warnings)
        raise AssertionError("Expected routing failure")
    except ValueError as error:
        assert str(error) == "Simulated feeder failure"
    assert not doc.IsModifiable
    assert not any(v.Name == "Electrical One-Line - Rollback"
                   for v in DB.FilteredElementCollector(doc).OfClass(DB.ViewDrafting))

    # Exercise the actual WPF controls without showing a modal window.
    counts = api["Counter"](api["GetTypeKey"](item.Symbol) for item in equipment.values())
    saved = {key: choices[0] for key in counts}
    missing = sorted(counts)[0]
    del saved[missing]
    dialog = api["MappingDialog"]("Test", counts, details, saved, 0)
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
