"""Test the Electrical Single Lines command outside Revit.

Key behaviors: model-wide collection, measured layout, IDs and rollback.
Revit 2025/2026: substitute only the native API boundaries, using long IDs.
Design: run production functions with small deterministic equipment sets.
"""
import ast
from contextlib import contextmanager, redirect_stdout
from io import StringIO
from pathlib import Path
import runpy
from types import SimpleNamespace as NS
import unittest
from unittest.mock import Mock


EXTENSION = Path(__file__).resolve().parents[1] / "FFE-pyRevit.extension"
SPLIT = EXTENSION / "FFE-pyRevit.tab/BetaTools.panel/ElectricalSingleLines.splitpushbutton"
BUNDLE = SPLIT / "ElectricalSingleLines.pushbutton"
SYNC = SPLIT / "ElecEquipSync.pushbutton"
CORE = runpy.run_path(str(BUNDLE / "lib/electrical_single_line.py"))


def Command(bundle=BUNDLE, **overrides):
    """Load the production functions while omitting WPF and Revit imports."""
    api = dict(CORE, contextmanager=contextmanager, OperationCanceledException=KeyboardInterrupt,
               RegenerationFailedException=RuntimeError)
    for source in (EXTENSION / "lib/ffe_electrical_equipment.py", bundle / "script.py"):
        tree = ast.parse(source.read_text(encoding="utf-8"))
        tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)
                     or (isinstance(node, ast.Assign) and node.targets[0].id == "MODEL_ID")]
        exec(compile(tree, str(source), "exec"), api)
    api.update(overrides)
    return NS(**api)


class LayoutTests(unittest.TestCase):
    def test_single_pair_with_paper_gap(self):
        for scale in (12, 48):
            symbols, notes = CORE["BuildEquipmentGrid"]([1], {1: (2, 3, 5, 1)}, scale)
            self.assertEqual(symbols[1], (1, 0))
            self.assertEqual(notes[1], (4.5 + 0.125 * scale / 12, 0))

    def test_mixed_sizes_and_incomplete_row(self):
        sizes = {1: (2, 1, 2, 3), 2: (1, 4, 12, 2), 3: (2, 1, 1, 8),
                 4: (1, 2, 1, 1), 5: (4, 5, 7, 1), 6: (1, 1, 1, 1), 7: (1, 1, 2, 1)}
        symbols, notes = CORE["BuildEquipmentGrid"](list(sizes), sizes, 12)
        self.assertEqual(symbols[1][1], symbols[3][1])
        self.assertGreater(symbols[3][1], symbols[4][1])
        self.assertGreater(symbols[6][1], symbols[7][1])
        boxes = []
        for key, (w, h, tw, th) in sizes.items():
            x, y = symbols[key]
            self.assertEqual(notes[key][1], y)
            self.assertGreater(notes[key][0] - tw / 2, x + w / 2)
            for (cx, cy), width, height in [(symbols[key], w, h), (notes[key], tw, th)]:
                for bx, by, bw, bh in boxes:
                    self.assertTrue(abs(cx-bx) >= (width+bw)/2 or abs(cy-by) >= (height+bh)/2)
                boxes.append((cx, cy, width, height))


class CommandTests(unittest.TestCase):
    def test_all_host_instances_without_selection_or_circuits(self):
        collector = Mock()
        instances = [NS(Id=NS(Value=key)) for key in (2**34, 1, 30)]
        byClass = collector.OfCategory.return_value.OfClass.return_value
        byClass.WhereElementIsNotElementType.return_value = instances
        api = Command(FilteredElementCollector=Mock(return_value=collector), FamilyInstance=object,
                      BuiltInCategory=NS(OST_ElectricalEquipment=7))
        doc = object()
        self.assertEqual(api.GetEquipment(doc), {item.Id.Value: item for item in instances})
        api.FilteredElementCollector.assert_called_once_with(doc)
        collector.OfCategory.assert_called_once_with(7)
        collector.OfCategory.return_value.OfClass.assert_called_once_with(object)

    def test_mapping_and_view_names(self):
        rows = [["Panel", "A", "Detail", "1"], ["Panel", "B", "Detail", "2"], None, ["bad"]]
        self.assertEqual(CORE["ReadMappings"](rows), {("Panel", "A"): ("Detail", "1"),
                                                    ("Panel", "B"): ("Detail", "2")})
        self.assertFalse(CORE["ReadMappings"]("corrupt"))
        base = "Electrical Single-Line - Equipment"
        self.assertEqual(CORE["GetViewName"]([base.lower(), base + " (2)"]), base + " (3)")

    def test_parameter_display_and_fallbacks(self):
        ids = NS(RBS_ELEC_PANEL_NAME=1, ALL_MODEL_MARK=2, ALL_MODEL_TYPE_MARK=5,
                 RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM=3, RBS_ELEC_MAINS=4)
        api = Command(StorageType=NS(String=1, ElementId=2), BuiltInParameter=ids,
                      Element=NS(Name=NS(GetValue=lambda obj: obj.Name)))
        values = {1: NS(HasValue=True, StorageType=1, AsString=lambda: "DP-1"),
                  2: NS(HasValue=True, StorageType=1, AsString=lambda: "M1"),
                  3: NS(HasValue=True, StorageType=2, AsElementId=lambda: 111)}
        defaults = {4: NS(HasValue=True, StorageType=3, AsValueString=lambda: "800 A"),
                    5: NS(HasValue=True, StorageType=1, AsString=lambda: "TM-1")}
        item = NS(Symbol=NS(Name="Panel type", Family=NS(Name="Panel"), get_Parameter=defaults.get),
                  get_Parameter=values.get, Document=NS(GetElement=lambda key: NS(Name="480Y/277V")))
        self.assertEqual(api.GetLabel(item, []), "DP-1\r480Y/277V\r800 A")
        del values[1]
        self.assertEqual(api.GetLabel(item, []), "M1\r480Y/277V\r800 A")
        values.pop(3)
        defaults.pop(4)
        self.assertEqual(api.GetLabel(item, []), "M1")
        values[2].AsString = lambda: "  "
        self.assertEqual(api.GetLabel(item, []), "TM-1")
        values.clear()
        self.assertEqual(api.GetLabel(item, []), "TM-1")
        defaults[5].AsString = lambda: " "
        self.assertEqual(api.GetLabel(item, []), "Panel type")

    def test_distinct_detail_and_model_ids_preserve_64_bits(self):
        fields = {name: Mock(StorageType=1, IsReadOnly=False)
                  for name in ("ElementId", "ElementId_Associated Model Element")}
        item = NS(Id=NS(Value=2**40), GetParameters=lambda name: [fields[name]])
        warnings = []
        Command(StorageType=NS(String=1)).SetDetailIds(item, 2**35, warnings)
        fields["ElementId"].Set.assert_called_once_with(str(2**40))
        fields["ElementId_Associated Model Element"].Set.assert_called_once_with(str(2**35))
        self.assertFalse(warnings)

    def test_missing_or_read_only_id_does_not_prevent_other_write(self):
        api = Command(StorageType=NS(String=1, Integer=2, ElementId=3))
        for matches in ([], [Mock(IsReadOnly=True)], [Mock(), Mock()]):
            model = Mock(StorageType=2, IsReadOnly=False)
            item = NS(Id=NS(Value=77), GetParameters=lambda key: matches if key == "ElementId" else [model])
            warnings = []
            api.SetDetailIds(item, 81, warnings)
            model.Set.assert_called_once_with(81)
            self.assertEqual(len(warnings), 1)
            self.assertIn("ElementId", warnings[0])

    def test_empty_project_does_not_prompt_for_mapping(self):
        doc = NS(IsReadOnly=False, IsModifiable=False, IsFamilyDocument=False)
        api = Command(__revit__=NS(ActiveUIDocument=NS(Document=doc)), forms=Mock(),
                      GetEquipment=lambda doc: {}, GetDetailFamilyMappings=Mock())
        api.RunCommand()
        api.forms.alert.assert_called_once()
        api.GetDetailFamilyMappings.assert_not_called()

    def test_command_orders_pairs_by_type_label_then_instance(self):
        doc = NS(IsReadOnly=False, IsModifiable=False, IsFamilyDocument=False)
        uidoc = NS(Document=doc, RequestViewChange=Mock())
        panel, switch = ("Panel", "A"), ("Switch", "B")
        equipment = {4: NS(Symbol=switch, label="A"), 3: NS(Symbol=panel, label="B"),
                     2: NS(Symbol=panel, label="A"), 1: NS(Symbol=panel, label="A")}
        mapping = {panel: ("Detail", "P"), switch: ("Detail", "S")}
        details = {mapping[panel]: 100, mapping[switch]: 200}
        view = NS(Name="Test")
        generate = Mock(return_value=(view, [1, 2, 3, 4]))
        api = Command(__revit__=NS(ActiveUIDocument=uidoc), script=Mock(),
                      GetEquipment=lambda doc: equipment, GetDetailTypes=lambda doc: details,
                      GetLabel=lambda item, warnings: item.label, GetTypeKey=lambda key: key,
                      GetDetailFamilyMappings=lambda *args: mapping, GenerateSingleLine=generate)
        with redirect_stdout(StringIO()):
            api.RunCommand()
        generate.assert_called_once_with(doc, [1, 2, 3, 4], {1: 100, 2: 100, 3: 100, 4: 200},
                                         {1: "A", 2: "A", 3: "B", 4: "A"}, [])
        uidoc.RequestViewChange.assert_called_once_with(view)
        api.script.save_config.assert_called_once()

    def test_integer_overflow_and_failed_write_are_reported(self):
        api = Command(StorageType=NS(String=1, Integer=2, ElementId=3))
        detail = Mock(StorageType=2, IsReadOnly=False)
        model = Mock(StorageType=1, IsReadOnly=False)
        model.Set.return_value = False
        fields = {"ElementId": [detail], "ElementId_Associated Model Element": [model]}
        item = NS(Id=NS(Value=2**35), GetParameters=fields.get)
        warnings = []
        api.SetDetailIds(item, 10, warnings)
        detail.Set.assert_not_called()
        self.assertEqual(len(warnings), 2)
        self.assertIn("Text parameter", warnings[0])
        self.assertIn("Revit rejected", warnings[1])

    def test_cancel_mapping_never_starts_transaction(self):
        doc = NS(IsReadOnly=False, IsModifiable=False, IsFamilyDocument=False)
        generate, script = Mock(), Mock()
        api = Command(__revit__=NS(ActiveUIDocument=NS(Document=doc)), script=script,
                      GetEquipment=lambda doc: {1: NS(Symbol=1)}, GetDetailTypes=lambda doc: {1: 1},
                      GetLabel=lambda *args: "MSB", GetTypeKey=lambda key: key,
                      GetDetailFamilyMappings=lambda *args: None, GenerateSingleLine=generate)
        api.RunCommand()
        generate.assert_not_called()
        script.save_config.assert_not_called()

    def test_failed_first_symbol_does_not_skip_other_instances(self):
        statuses = NS(Started=1, Committed=2)
        scopes = []

        def Begin(doc):
            scope = Mock()
            scope.Start.return_value = 1
            scope.Commit.return_value = 2
            scope.GetStatus.side_effect = lambda: 2 if scope.Commit.called else 1
            scopes.append(scope)
            return scope

        def Place(doc, view, symbol, point):
            if symbol == 1:
                raise ValueError("Unavailable")
            return symbol

        api = Command(TransactionStatus=statuses, SubTransaction=Begin,
                      SetDetailIds=Mock(), LinkNote=Mock(),
                      XYZ=lambda *args: args, CreateEquipmentSymbol=Place, MoveToCenter=Mock(),
                      CreateEquipmentAnnotation=lambda *args: 1, Measure=lambda *args: ((0, 0), (1, 1)))
        order = [1, 2, 3, 4]
        warnings = []
        included = api.PlaceEquipment(Mock(), NS(Scale=12), order,
                                      {k: k for k in order}, {k: str(k) for k in order},
                                      1, warnings)
        self.assertEqual(included, [2, 3, 4])
        self.assertEqual(api.SetDetailIds.call_count, 3)
        self.assertEqual(api.LinkNote.call_count, 3)
        self.assertEqual(len(warnings), 1)
        scopes[0].RollBack.assert_called_once()
        for scope in scopes:
            scope.Dispose.assert_called_once()


class SyncTests(unittest.TestCase):
    def test_empty_selection_prompts_for_detail_items(self):
        detail = NS(Category=NS(Id=NS(Value=7)))
        selection = Mock()
        selection.GetElementIds.return_value = []
        selection.PickObjects.return_value = [NS(ElementId=14)]
        doc = NS(GetElement={14: detail}.get)
        api = Command(SYNC, BuiltInCategory=NS(OST_DetailComponents=7), FamilyInstance=NS,
                      TextNote=Mock, ObjectType=NS(Element=1), DetailFilter=Mock())
        self.assertEqual(api.GetSelection(NS(Document=doc, Selection=selection)), ([detail], None))
        selection.PickObjects.assert_called_once()

    def test_preselection_filters_unrelated_elements_and_keeps_explicit_pair(self):
        class Note:
            pass

        detail, unrelated, note = NS(Category=NS(Id=NS(Value=7))), NS(Category=None), Note()
        doc = NS(GetElement=[detail, unrelated, note].__getitem__)
        selection = Mock()
        selection.GetElementIds.return_value = [0, 1, 2]
        uidoc = NS(Document=doc, Selection=selection)
        api = Command(SYNC, BuiltInCategory=NS(OST_DetailComponents=7), FamilyInstance=NS, TextNote=Note)
        self.assertEqual(api.GetSelection(uidoc), ([detail], None))
        selection.GetElementIds.return_value = [2, 0]
        self.assertEqual(api.GetSelection(uidoc), ([detail], note))
        selection.PickObjects.assert_not_called()

    def test_model_lookup_accepts_long_ids_and_rejects_wrong_category(self):
        model = NS(Category=NS(Id=NS(Value=7)))
        doc = NS(GetElement=Mock(return_value=model))
        field = NS(HasValue=True, StorageType=1, AsString=lambda: "  {} ".format(2**40))
        item = NS(GetParameters=lambda name: [field])
        api = Command(SYNC, BuiltInCategory=NS(OST_ElectricalEquipment=7), FamilyInstance=NS,
                      Int64=NS(Parse=int), ElementId=lambda value: NS(Value=value),
                      StorageType=NS(String=1, ElementId=2, Integer=3))
        self.assertIs(api.GetModelEquipment(doc, item, None), model)
        doc.GetElement.assert_called_once_with(NS(Value=2**40))
        model.Category.Id.Value = 8
        with self.assertRaises(ValueError):
            api.GetModelEquipment(doc, item, None)
        field.AsString = lambda: "not an ID"
        with self.assertRaises(ValueError):
            api.GetModelEquipment(doc, item, (1, 2))

    def test_missing_parameter_can_use_stored_equipment_reference(self):
        model = NS(Category=NS(Id=NS(Value=7)))
        doc = NS(GetElement=Mock(return_value=model))
        item = NS(GetParameters=lambda name: [])
        api = Command(SYNC, BuiltInCategory=NS(OST_ElectricalEquipment=7), FamilyInstance=NS)
        with self.assertRaises(ValueError):
            api.GetModelEquipment(doc, item, None)
        self.assertIs(api.GetModelEquipment(doc, item, (11, 30)), model)
        doc.GetElement.assert_called_once_with(30)

    def test_sync_uses_stored_partner_even_after_moving_and_rejects_copy(self):
        item = NS(Id=10, OwnerViewId=20)
        note = NS(Id=11, OwnerViewId=20, Text="old", Coord=(200, 50))
        model = NS(Id=NS(Value=30))
        doc = NS(GetElement=lambda key: note)
        links = {10: (11, model.Id), 11: (10, model.Id), 12: (11, model.Id)}
        api = Command(SYNC, TextNote=NS, GetLink=lambda e: links[e.Id],
                      GetModelEquipment=lambda *args: model, GetLabel=lambda *args: "new",
                      LinkNote=Mock(), SetDetailIds=Mock())
        api.SyncItem(doc, item, None, {}, [])
        self.assertEqual((note.Text, note.Coord), ("new", (200, 50)))
        api.SetDetailIds.assert_called_once_with(item, 30, [])
        api.LinkNote.assert_not_called()
        note.Text = "unchanged"
        with self.assertRaises(ValueError):
            api.SyncItem(doc, NS(Id=12, OwnerViewId=20), None, {}, [])
        self.assertEqual(note.Text, "unchanged")

    def test_legacy_pairing_rejects_ambiguous_and_already_linked_notes(self):
        view = NS(Id=NS(Value=20), Scale=12)
        doc = NS(GetElement=lambda key: view)
        box = NS(Min=NS(Y=0), Max=NS(Y=2, X=3))
        item = NS(OwnerViewId=view.Id, get_BoundingBox=lambda view: box)
        note = NS(OwnerViewId=view.Id)
        api = Command(SYNC, GetLink=Mock(return_value=None))
        candidates = {20: [(note, 3.125, 1), (object(), 3.125, 1)]}
        with self.assertRaises(ValueError):
            api.GetLegacyNote(doc, item, None, candidates)
        self.assertIs(api.GetLegacyNote(doc, item, note, candidates), note)
        api.GetLink.return_value = (1, 2)
        with self.assertRaises(ValueError):
            api.GetLegacyNote(doc, item, note, candidates)


if __name__ == "__main__":
    unittest.main()
