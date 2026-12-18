"""Exercise SLD rules, parameter transfer and rollback outside Revit.

Revit 2025/2026: stub only API objects, using 64-bit IDs and native storage
categories. The separate Revit smoke test covers storage and WPF controls.
"""
import ast
from collections import namedtuple
from contextlib import contextmanager, nullcontext
import os
from pathlib import Path
import runpy
from types import SimpleNamespace as NS
import unittest
from unittest.mock import Mock


LIB = Path(__file__).resolve().parents[1] / "FFE-pyRevit.extension/lib"
RULES = runpy.run_path(str(LIB / "ffe_sld_rules.py"))
PANEL, BOARD, INFO = (RULES[key] for key in ("PANEL", "BOARD", "INFO"))
STORAGE = NS(String=1, Integer=2, Double=3, ElementId=4)


def Command(**overrides):
    """Load the functions without the Revit imports and built-in constants."""
    api = dict(RULES, StorageType=STORAGE, _SOURCES={}, DistributionSysType=NS,
               ElectricalPhase=NS(ThreePhase=3, SinglePhase=1),
               OperationCanceledException=KeyboardInterrupt, RegenerationFailedException=RuntimeError,
               MODEL_ID="ElementId_Associated Model Element")
    tree = ast.parse((LIB / "ffe_sld.py").read_text(encoding="utf-8"))
    tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)]
    exec(compile(tree, "ffe_sld.py", "exec"), api)
    api.update(overrides)
    return NS(**api)


def Text(value):
    """Simulate a text parameter whose current value can be inspected."""
    return NS(StorageType=STORAGE.String, IsReadOnly=False, HasValue=True,
              AsString=lambda: value, Set=Mock(return_value=True))


class PreviewTests(unittest.TestCase):
    def setUp(self):
        """Use the real asset lookup and substitute bitmap decoding outside WPF."""
        bundle = (LIB.parent / "FFE-pyRevit.tab/MEPTools.panel/ElectricalSingleLines.splitpushbutton"
                  / "SLDBrowser.pushbutton")
        tree = ast.parse((bundle / "script.py").read_text(encoding="utf-8"))
        tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)
                     and node.name in ("GetPreviewFiles", "GetPreview")]
        self.read = Mock(side_effect=lambda path: path)
        api = dict(os=os, _PREVIEW_DIR=str(bundle / "support/previews"), _ReadPreview=self.read,
                   Size=lambda w, h: (w, h))
        exec(compile(tree, "script.py", "exec"), api)
        self.preview = api["GetPreview"]
        self.files = api["GetPreviewFiles"]()
        self.symbol = Mock()
        self.symbol.GetPreviewImage.return_value = None

    def test_custom_type_wins_and_keeps_original_filename(self):
        self.files["ffe_sld_ats.png"] = "generic"
        for name in ("NORM", "EXIST", "EM", "DEMO"):
            image = self.preview(self.symbol, "FFE_SLD_ATS", name.lower(), self.files, {})
            self.assertEqual(Path(image).name, "FFE_SLD_ATS__" + name + ".png")
        self.symbol.GetPreviewImage.assert_not_called()

    def test_bad_type_falls_back_to_cached_family_then_revit(self):
        files = {"family__a.png": "broken", "family.png": "shared"}
        cache = {}
        self.read.side_effect = [ValueError("invalid PNG"), "decoded"]
        for name in ("A", "B", "A"):
            self.assertEqual(self.preview(self.symbol, "Family", name, files, cache), "decoded")
        self.assertEqual(self.read.call_count, 2)
        self.symbol.GetPreviewImage.assert_not_called()
        self.assertIsNone(self.preview(self.symbol, "Family", "B", {}, {}))
        self.symbol.GetPreviewImage.assert_called_once()


class RulesTests(unittest.TestCase):
    def test_phase_rules_use_creation_and_demolition(self):
        phase = RULES["PhaseType"]
        self.assertEqual(phase("New", None), "NORM")
        self.assertEqual(phase("New Construction", "New Construction"), "NORM")
        self.assertEqual(phase("Existing", None), "EXIST")
        self.assertEqual(phase("Existing", "Future"), "EXIST")
        self.assertEqual(phase("Existing", "New"), "DEMO")
        self.assertEqual(phase(" EXISTING ", " new construction "), "DEMO")
        self.assertIsNone(phase("New Wing", "New"))
        self.assertIsNone(phase(None, None))

    def test_phase_choice_requires_a_match_or_a_generic_type(self):
        choose = RULES["EquipmentType"]
        options = ["demo", "EM", "EXIST", "NORM"]
        self.assertEqual(choose(options, "DEMO"), "demo")
        self.assertEqual(choose(options, "EXIST"), "EXIST")
        self.assertEqual(choose(options, "NORM"), "NORM")
        self.assertEqual(choose(options, None), "NORM")
        self.assertEqual(choose(["Information"], "EXIST"), "Information")
        self.assertIsNone(choose(["NORM", "EM"], "DEMO"))
        self.assertIsNone(choose(["EXIST"], "NORM"))
        self.assertIsNone(choose([], "EXIST"))

    def test_drafting_type_order_uses_only_loaded_names(self):
        order = RULES["DraftTypes"]
        self.assertEqual(order(["EM", "demo", "Bypass", "EXIST", "NORM", "ATS"]),
                         ["NORM", "EXIST", "EM", "demo", "ATS", "Bypass"])
        self.assertEqual(order(["Existing only"]), ["Existing only"])
        self.assertEqual(order(["B", "A"]), ["A", "B"])

    def test_seven_exact_matches_eight_mapped_symbols(self):
        rules = RULES["FAMILIES"]
        self.assertEqual(len(rules), 7)
        self.assertEqual(len(RULES["MAPPED"]), 8)
        self.assertEqual(rules["FFE_Transformer_Universal"][1], ("FFE_SLD_TRANSFORMER_3P",))
        self.assertEqual(rules["FFE_Transformer_Universal Single Phase"][1], ("FFE_SLD_TRANSFORMER_1P",))
        self.assertEqual(rules["FFE_Distribution SB_Universal"][1], (BOARD, INFO))
        self.assertNotIn("FFE_Transformer_Universal copy", rules)
        self.assertNotIn("FFE_SLD_TEST", RULES["MAPPED"])

    def test_distribution_labels(self):
        api = Command()
        for value, expected in (("480Y/277V, 3PH, 4W", "480/277V"),
                                ("208Y/120V", "208/120V"), ("208/120V", "208/120V"),
                                ("480Y/277", "480/277V"),
                                ("system 480 V", "480V"), ("120V 240V", ""), ("3PH", "")):
            self.assertEqual(api.GetVoltage(value), expected)
        self.assertEqual(api.GetWireType("480Y/277V, 3PH, 4W"), "3Φ-4W")
        self.assertEqual(api.GetWireType("3Φ-4W"), "3Φ-4W")
        self.assertEqual(api.GetWireType("3PH"), "")
        self.assertEqual(api.GetWireType("3PH, 4W", 1, 3), "1Φ-3W")

    def test_revit_distribution_properties_without_wire_suffix(self):
        system = NS(ElectricalPhase=3, NumWires=4, VoltageLineToLine=NS(ActualValue=479.99999999999994),
                    VoltageLineToGround=NS(ActualValue=277.0))
        api = Command(DB=NS(Element=NS(Name=NS(GetValue=lambda ref: "480Y/277V"))))
        doc = NS(GetElement=lambda key: system)
        field = NS(StorageType=4, AsElementId=lambda: 22)
        self.assertEqual(api._LabelText(doc, field, "WIRE_TYPE"), "3Φ-4W")
        self.assertEqual(api._LabelText(doc, field, "VOLTAGE"), "480/277V")
        self.assertEqual(api.GetSystemVoltage(system, "Custom service"), "480/277V")
        system.VoltageLineToLine.ActualValue = 208.0
        system.VoltageLineToGround.ActualValue = 119.99999999999999
        self.assertEqual(api.GetSystemVoltage(system, "120/208 Wye"), "208/120V")

    def test_no_arbitrary_pairing(self):
        api = Command()
        api.CheckRoles([BOARD, INFO], [INFO, BOARD])
        for roles in ([BOARD], [BOARD, BOARD], [BOARD, BOARD, INFO]):
            with self.assertRaises(ValueError):
                api.CheckRoles([BOARD, INFO], roles)
        self.assertEqual(api.GetStatus([]), "Unplaced")
        self.assertEqual(api.GetStatus([([1], "")]), "Placed")
        self.assertEqual(api.GetStatus([([1], ""), ([2], "missing")]), "Incomplete")


class TransferTests(unittest.TestCase):
    def setUp(self):
        self.inputs = {"Panel Name": "LP-1", "MCB Rating": "100 A", "Mains Type": "MCB",
                       "Short Circuit Rating Comments": "22", "KISC": "17",
                       "Distribution System": "480Y/277V, 3PH, 4W", "Mains": "600 A",
                       "Primary Voltage": "480 V", "Secondary Distribution System": "208Y/120V",
                       "Transformer KVA": "45 kVA"}
        self.instance = NS(Id=NS(Value=2**34), Document=object(),
                           GetParameters=lambda key: [Text(self.inputs[key])] if key in self.inputs else [],
                           Symbol=NS(GetParameters=lambda key: []))
        self.targets = {name: Text("") for fields in RULES["LABELS"].values() for name, source in fields}
        self.detail = NS(GetParameters=lambda key: [self.targets[key]])

    def test_all_destinations_and_no_writes_to_other_roles(self):
        warnings = []
        for role in RULES["MAPPED"]:
            Command().ApplyLabels(self.instance, self.detail, role, warnings)
        self.assertEqual(warnings, [])
        expected = {"PANEL_NAME": "LP-1", "SWB_NAME": "LP-1", "VOLTAGE": "480/277V",
                    "WIRE_TYPE": "3Φ-4W", "AMP_RATING": "600 A", "TRIP_RATING": "100 A",
                    "BREAKER": "MCB", "KAIC": "22", "KISC": "17", "PRIMARY_VOLTAGE": "480 V",
                    "SECONDARY_VOLTAGE": "208/120V", "KVA": "45 kVA"}
        for key, value in expected.items():
            self.targets[key].Set.assert_called_with(value)
        self.assertEqual(sum(p.Set.call_count for p in self.targets.values()), 17)

    def test_missing_ambiguous_readonly_and_type_fallback(self):
        del self.inputs["KISC"], self.inputs["MCB Rating"]
        self.instance.Symbol.GetParameters = lambda key: [Text("55")] if key == "KISC" else []
        self.inputs["Distribution System"] = "480Y/277V"
        self.targets["KAIC"].IsReadOnly = True
        self.detail.GetParameters = lambda key: [self.targets[key]] * (2 if key == "BREAKER" else 1)
        warnings = []
        Command().ApplyLabels(self.instance, self.detail, PANEL, warnings)
        self.assertEqual(len(warnings), 4)
        for name in ("KAIC", "TRIP_RATING", "WIRE_TYPE", "BREAKER"):
            self.targets[name].Set.assert_not_called()
        self.targets["KISC"].Set.assert_called_once_with("55")

    def test_invalid_ids_and_copies_cannot_redirect_sync(self):
        marker = namedtuple("Marker", "Kind Equipment Role Owner")
        model = NS(Id=NS(Value=2**34), Symbol=NS(Family=NS(Name="FFE_Panelboard_Universal")))
        tag = marker("Equipment", model.Id, PANEL, "original")
        item = NS(Id=NS(Value=100), UniqueId="original", Symbol=NS(Family=NS(Name=PANEL)))
        doc = NS(GetElement=lambda key: model)
        ids = {"ElementId": 100, "ElementId_Associated Model Element": model.Id.Value}
        api = Command(IsEquipment=lambda item: True, _ReadId=lambda item, key: ids[key])
        self.assertIs(api.CheckPlacement(doc, [(item, tag)]), model)
        with self.assertRaises(ValueError):
            api.CheckPlacement(doc, [(item, tag._replace(Owner="copied"))])
        ids["ElementId_Associated Model Element"] += 1
        with self.assertRaises(ValueError):
            api.CheckPlacement(doc, [(item, tag)])

    def test_every_mapped_symbol_can_be_placed_independently(self):
        doc, view, point = Mock(), NS(IsTemplate=False), object()
        db = NS(ViewDrafting=NS, Transaction=Mock(), FamilyPlacementType=NS(ViewBased=1),
                BuiltInCategory=NS(OST_DetailComponents=3))
        api = Command(DB=db, Guid=Mock(), Edit=Mock(return_value=nullcontext()),
                      _Stamp=Mock(), SetDetailIds=Mock(), ApplyLabels=Mock())
        for role in RULES["MAPPED"]:
            symbol = NS(Family=NS(Name=role, FamilyPlacementType=1), IsActive=True,
                        Category=NS(Id=NS(Value=3)))
            placed = api.Place(doc, view, None, [symbol], point, [])
            self.assertEqual(len(placed), 1)
            doc.Create.NewFamilyInstance.assert_called_with(point, symbol, view)
            self.assertEqual(api._Stamp.call_args.args[:3], (placed[0], None, role))
        api.SetDetailIds.assert_not_called()
        api.ApplyLabels.assert_not_called()
        doc.Regenerate.assert_not_called()

    def test_second_failed_id_write_rolls_back_pair(self):
        @contextmanager
        def Edit(scope):
            try:
                yield
            except ValueError:
                scope.RollBack()
                raise

        scope, doc = Mock(), Mock()
        db = NS(ViewDrafting=NS, Transaction=lambda *args: scope, FamilyPlacementType=NS(ViewBased=1),
                BuiltInCategory=NS(OST_DetailComponents=3))
        api = Command(DB=db, Guid=Mock(), Edit=Edit, IsEquipment=lambda item: True,
                      SetDetailIds=lambda item, key, errors: errors.append("missing") if item == 2 else None,
                      _Stamp=Mock(), ApplyLabels=Mock())
        doc.Create.NewFamilyInstance.side_effect = [1, 2]
        equipment = NS(Id=NS(Value=5), Symbol=NS(Family=NS(Name="FFE_Distribution SB_Universal")))
        symbols = [NS(Family=NS(Name=name, FamilyPlacementType=1), IsActive=True,
                      Category=NS(Id=NS(Value=3))) for name in (BOARD, INFO)]
        with self.assertRaisesRegex(ValueError, "missing"):
            api.Place(doc, NS(IsTemplate=False), equipment, symbols, object(), [])
        scope.RollBack.assert_called_once()
        self.assertEqual(api._Stamp.call_count, 1)
