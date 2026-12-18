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

from pyrevit import HOST_APP, DB, UI

root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
extension = os.path.join(root, "FFE-pyRevit.extension")
split = os.path.join(extension, "FFE-pyRevit.tab", "MEPTools.panel",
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
            for name in ("ElementId", "ElementId_Associated Model Element", "PANEL_NAME", "VOLTAGE",
                         "WIRE_TYPE", "TRIP_RATING", "BREAKER", "KAIC", "KISC", "SWB_NAME", "AMP_RATING"):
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


def CheckBrowser(doc, api, equipment, symbols):
    """Use renamed sample families as stand-ins. Never save these changes."""
    from System.Windows import Rect, RoutedEventArgs, Size
    from System.Windows.Controls import Button, Image, TextBlock, VirtualizingPanel, ScrollUnit
    from System.Windows.Media import VisualTreeHelper
    import ffe_sld as sld
    from ffe_sld_rules import PANEL, BOARD, INFO, GetStatus
    voltages = {sld.GetSystemVoltage(system, DB.Element.Name.GetValue(system))
                for system in DB.FilteredElementCollector(doc).OfClass(sld.DistributionSysType)}
    assert "208/120V" in voltages and "480/277V" in voltages, voltages
    browser = {"__name__": "smoke", "__file__": os.path.join(split, "SLDBrowser.pushbutton", "script.py")}
    execfile(browser["__file__"], browser)
    sync = {"__name__": "smoke", "__file__": os.path.join(split, "ElecEquipSync.pushbutton", "script.py")}
    execfile(sync["__file__"], sync)

    models = {}
    for item in equipment.values():
        field = item.get_Parameter(DB.BuiltInParameter.RBS_ELEC_PANEL_NAME)
        if field and field.AsString():
            models.setdefault(item.Symbol.Family.Name, item)
    panel, board = list(models.values())[:2]
    types = {}
    for symbol in symbols.values():
        types.setdefault(symbol.Family.Name, symbol)
    # Snowdon has only two point-based detail families. Reuse them in stages.
    first, second = list(types.values())[:2]
    with api["Edit"](DB.Transaction(doc, "Prepare SLD test content")):
        panel.Symbol.Family.Name = "FFE_Panelboard_Universal"
        board.Symbol.Family.Name = "FFE_Distribution SB_Universal"
        first.Family.Name = PANEL
        second.Family.Name = "FFE_SLD_TEST"
        for variant in ("DEMO", "EM", "EXIST", "NORM"):
            first.Duplicate(variant)
        viewType = api["GetDefaultType"](doc, DB.ElementTypeGroup.ViewTypeDrafting, DB.ViewFamilyType)
        view = api["CreateDraftingView"](doc, "SLD test", viewType)
    assert panel.Id.Value in sld.GetEquipment(doc)
    assert PANEL in sld.GetSymbols(doc)
    warnings = []
    item = sld.Place(doc, view, panel, [first], DB.XYZ.Zero, warnings)[0]
    free = sld.Place(doc, view, None, [second], DB.XYZ(100, 0, 0), warnings)[0]
    print("Panel label warnings: {}".format(warnings))
    assert item.LookupParameter("PANEL_NAME").AsString() == api["GetLabel"](panel, []).split("\r")[0]
    assert sld.GetMarker(free).Kind == "Drafting"
    assert sync["SyncEquipment"](doc, [item, free], None, []) == 1
    print("PASS - browser panel and drafting placements")

    class Pick(object):
        """Supply a fixed insertion point without requiring interactive clicks."""
        def PickPoint(self, prompt):
            return DB.XYZ(200, 0, 0)

    class Snapshot(object):
        Document = doc
        ActiveView = view
        Selection = Pick()

    window = browser["Browser"]()
    app = HOST_APP.uiapp or UI.UIApplication(doc.Application)
    window.Attach(app)

    def Controls(node, kind):
        """Check rendered template bindings even in an offscreen Revit session."""
        if isinstance(node, kind):
            yield node
        for index in range(VisualTreeHelper.GetChildrenCount(node)):
            for value in Controls(VisualTreeHelper.GetChild(node, index), kind):
                yield value

    def Render(height=320):
        window.rows.Measure(Size(380, height))
        window.rows.Arrange(Rect(0, 0, 380, height))
        window.rows.UpdateLayout()

    def Click(kind, name=None):
        Render()
        button = next(b for b in Controls(window.rows, Button)
                      if isinstance(b.DataContext, browser[kind])
                      and (not name or b.DataContext.Name == name))
        button.RaiseEvent(RoutedEventArgs(Button.ClickEvent, button))
        Render()

    try:
        window._Reload(Snapshot())
        assert window.rows.Items.Count >= 2
        assert VirtualizingPanel.GetScrollUnit(window.rows) == ScrollUnit.Pixel
        Render(90)
        viewer = window._Scroller()
        assert viewer.ScrollableHeight > 40
        window._target = 40.0
        window._ScrollStep(None, None)
        window.rows.UpdateLayout()
        assert 0 < viewer.VerticalOffset < 40, viewer.VerticalOffset
        for step in range(12):
            window._ScrollStep(None, None)
            window.rows.UpdateLayout()
        assert abs(viewer.VerticalOffset - 40) < 1
        window.search.Text = "FFE_Panelboard_Universal"
        total = window.rows.Items.Count
        assert window.rows.Items[0].IsHeading and total >= 2
        Click("Heading")
        assert window.rows.Items.Count == 1 and not window.placeButton.IsEnabled
        window._Reload(Snapshot())
        assert window.rows.Items.Count == 1
        Click("Heading")
        assert window.rows.Items.Count == total
        window.rows.SelectedIndex = 1
        assert window.placeButton.IsEnabled
        Render()
        labels = [block.Text for block in Controls(window.rows, TextBlock)]
        assert window.rows.SelectedItem.Title in labels, labels
        assert window.rows.SelectedItem.State in labels, labels
        assert window.choices.Children.Count == 2
        window.unplaced.IsChecked = True
        window._Filter()
        assert all(row.IsHeading or not row.Placements for row in window.rows.Items)
        window.tabs.SelectedIndex = 1
        assert window.rows.Items.Count == len(sld.GetSymbols(doc))
        assert all(not row.State and "linked" not in row.Tip.lower() for row in window.rows.Items)
        window.search.Text = "FFE_SLD_TEST"
        assert window.rows.Items.Count == 1
        window.search.Text = "DEMO"
        assert window.rows.Items.Count == 1
        family = window.rows.Items[0]
        assert family.Title == PANEL and family.DraftType == "NORM"
        assert [o.Name for o in family.Options[:4]] == ["NORM", "EXIST", "EM", "DEMO"]
        Click("TypeOption", "DEMO")
        assert window.rows.SelectedItem == family and family.DraftType == "DEMO"
        assert [o.Name for o in family.Options if o.Chosen] == ["DEMO"]
        selected = [b.DataContext.Name for b in Controls(window.rows, Button)
                    if isinstance(b.DataContext, browser["TypeOption"])
                    and str(b.Background) == "#FF105777"]
        assert selected == ["DEMO"], selected
        assert window.placeButton.IsEnabled and not window.findButton.IsEnabled
        action = window._Action("place", window.rows.SelectedItem)
        browser["Drop"](window, action).Execute(Snapshot(), "FFE SLD")
        assert "Placed 1" in window.feedback.Text, window.feedback.Text
        assert len(list(sld.ViewDetails(doc, view.Id))) == 3
        assert window.rows.Items.Count == 1 and window.rows.SelectedItem.DraftType == "DEMO"
        assert any(d.Symbol.Id == sld.GetSymbols(doc)[PANEL]["DEMO"].Id
                   for d in sld.ViewDetails(doc, view.Id))
        assert len(sld.IndexView(doc, view.Id, True)[1][panel.Id.Value]) == 1
        assert sum(sld.GetMarker(d).Kind == "Drafting" for d in sld.ViewDetails(doc, view.Id)) == 2
        print("PASS - browser WPF and filtering")

        # Reuse the four sample variants with the supplied ATS artwork on both tabs.
        with api["Edit"](DB.Transaction(doc, "Test ATS previews")):
            for detail in list(sld.ViewDetails(doc, view.Id)):
                doc.Delete(detail.Id)
            panel.Symbol.Family.Name = "FFE_ATS_Universal"
            first.Family.Name = "FFE_SLD_ATS"
        window._Reload(Snapshot())
        window.search.Text = "FFE_SLD_ATS"
        previews = {}
        for name in ("NORM", "EXIST", "EM", "DEMO"):
            Click("TypeOption", name)
            path = browser["GetPreviewFiles"]()["ffe_sld_ats__{}.png".format(name.lower())]
            image = window.rows.SelectedItem.Preview
            assert image and image.IsFrozen and image == window._images[path]
            assert any(control.Source == image for control in Controls(window.rows, Image))
            previews[name] = image
        assert len(set(previews.values())) == 4
        window.unplaced.IsChecked = False
        window.tabs.SelectedIndex = 0
        window.search.Text = "FFE_ATS_Universal"
        window.rows.SelectedIndex = 1
        for name, image in previews.items():
            window.choices.Children[1].SelectedItem = name
            assert window.rows.SelectedItem.Preview == image
        print("PASS - four ATS previews on drafting and equipment tabs")

        # Three instances of the same model type must select different detail types.
        phases = {phase.Name.lower(): phase.Id for phase in doc.Phases}
        existing = phases["existing"]
        new = phases.get("new") or phases["new construction"]
        samples = {}
        with api["Edit"](DB.Transaction(doc, "Test equipment phases")):
            for i, name in enumerate(("NORM", "EXIST", "DEMO")):
                ids = DB.ElementTransformUtils.CopyElement(doc, panel.Id, DB.XYZ(30 + 5 * i, 0, 0))
                sample = next(doc.GetElement(key) for key in ids
                              if sld.IsEquipment(doc.GetElement(key)))
                sample.DemolishedPhaseId = DB.ElementId.InvalidElementId
                sample.CreatedPhaseId = new if name == "NORM" else existing
                if name == "DEMO":
                    sample.DemolishedPhaseId = new
                samples[name] = sample
        window._Reload(Snapshot())
        for name in ("NORM", "EXIST", "DEMO"):
            sample = samples[name]
            row = next(r for r in window._equipment if r.Identity == sample.UniqueId)
            window.rows.SelectedItem = row
            assert window.choices.Children[1].SelectedItem == name
            assert row.Preview == previews[name]
            action = window._Action("place", row)
            assert action[-1][0][1] == name
            if name == "NORM":
                window.choices.Children[1].SelectedItem = "EM"
                assert row.Preview == previews["EM"]
            if name == "DEMO":
                browser["Drop"](window, action).Execute(Snapshot(), "FFE SLD")
                placed = list(sld.ViewDetails(doc, view.Id))
                assert len(placed) == 1 and sld.GetTypeKey(placed[0].Symbol)[1] == name, window.feedback.Text
        row = next(r for r in window._equipment if r.Identity == samples["NORM"].UniqueId)
        assert row.Preview == previews["EM"]
        stale = window._Action("place", row)
        with api["Edit"](DB.Transaction(doc, "Change phase before placement")):
            samples["NORM"].CreatedPhaseId = existing
        browser["Drop"](window, stale).Execute(Snapshot(), "FFE SLD")
        assert "phase changed" in window.feedback.Text, window.feedback.Text
        assert len(list(sld.ViewDetails(doc, view.Id))) == 1
        row = next(r for r in window._equipment if r.Identity == samples["NORM"].UniqueId)
        assert row.Preview == previews["EXIST"]
        print("PASS - instance-specific NORM, EXIST and DEMO selection and placement")
    finally:
        window.Detach(app)

    with api["Edit"](DB.Transaction(doc, "Prepare switchboard symbols")):
        for detail in list(sld.ViewDetails(doc, view.Id)):
            doc.Delete(detail.Id)
        first.Family.Name = BOARD
        second.Family.Name = INFO
    pair = sld.Place(doc, view, board, [first, second], DB.XYZ(50, 0, 0), warnings)
    point = DB.XYZ(150, 0, 0)
    standalone = sld.Place(doc, view, None, [second], point, warnings)
    assert len(standalone) == 1 and standalone[0].Location.Point.IsAlmostEqualTo(point)
    assert sync["SyncEquipment"](doc, standalone, None, []) == 0
    assert pair[1].LookupParameter("SWB_NAME").AsString()
    assert pair[0].get_BoundingBox(view).Max.X < pair[1].get_BoundingBox(view).Min.X
    placements = sld.IndexView(doc, view.Id, True)[1]
    assert len(placements) == 1 and GetStatus(placements[board.Id.Value]) == "Placed"
    with api["Edit"](DB.Transaction(doc, "Edit browser label")):
        pair[1].LookupParameter("SWB_NAME").Set("stale")
    assert sync["SyncEquipment"](doc, [pair[0]], None, []) == 1
    assert pair[1].LookupParameter("SWB_NAME").AsString() != "stale"
    assert not list(DB.FilteredElementCollector(doc).OwnedByView(view.Id).OfClass(DB.TextNote))
    with api["Edit"](DB.Transaction(doc, "Delete info")):
        doc.Delete(pair[1].Id)
    assert GetStatus(sld.IndexView(doc, view.Id, True)[1][board.Id.Value]) == "Incomplete"
    assert sync["SyncEquipment"](doc, [pair[0]], None, []) == 0
    print("PASS - browser placement, pairing and Sync")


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
    CheckBrowser(doc, api, equipment, details)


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
