"""Test the Electrical One Lines command outside Revit.

Key behaviors: directed traversal, non-overlapping layout, mapping and rollback.
Revit 2025/2026: substitute only the native API boundaries, using long IDs.
Design: run production functions with small deterministic equipment graphs.
"""
import ast
from collections import defaultdict
from contextlib import contextmanager
from pathlib import Path
import runpy
from types import SimpleNamespace as NS
import unittest
from unittest.mock import Mock


BUNDLE = (Path(__file__).resolve().parents[1] / "FFE-pyRevit.extension"
          / "FFE-pyRevit.tab/BetaTools.panel/ElectricalOneLines.pushbutton")
CORE = runpy.run_path(str(BUNDLE / "lib/electrical_one_line.py"))


def Command(**overrides):
    """Load the production functions while omitting WPF and Revit imports."""
    tree = ast.parse((BUNDLE / "script.py").read_text(encoding="utf-8"))
    tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)]
    api = dict(CORE, defaultdict=defaultdict, contextmanager=contextmanager)
    exec(compile(tree, "script.py", "exec"), api)
    api.update(overrides)
    return NS(**api)


class HierarchyTests(unittest.TestCase):
    def test_cycle_duplicate_and_shared_equipment(self):
        graph = {1: [3, 2, 2], 2: [4], 3: [4], 4: [1], 5: []}
        order, children, skipped = CORE["BuildElectricalHierarchy"](1, graph.get)
        self.assertEqual(order, [1, 2, 3, 4])
        self.assertEqual(children, {1: [2, 3], 2: [4], 3: [], 4: []})
        self.assertEqual(skipped, [(1, 2, "duplicate connection"),
                                   (3, 4, "additional upstream connection"), (4, 1, "cycle")])

    def test_power_circuits_only_and_no_terminal_loads(self):
        class Instance:
            def __init__(self, key, category=7):
                self.Id = NS(Value=key)
                self.Category = NS(Id=NS(Value=category))

        def circuit(base, terminals, system="power"):
            return NS(BaseEquipment=base, Elements=terminals, SystemType=system)

        a, b, c = Instance(2**34), Instance(2), Instance(3)
        circuits = [circuit(a, [b, Instance(4, 8)]), circuit(b, [c]), circuit(None, [a]),
                    circuit(c, [Instance(5)], "data"), circuit(Instance(6), [a])]
        api = Command(FamilyInstance=Instance, BuiltInCategory=NS(OST_ElectricalEquipment=7),
                      ElectricalSystem=object, ElectricalSystemType=NS(PowerCircuit="power"),
                      FilteredElementCollector=lambda doc: NS(OfClass=lambda cls: circuits))
        warnings = []
        equipment, order, children = api.GetEquipmentTree(None, a, warnings)
        self.assertEqual(order, [2**34, 2, 3])
        self.assertEqual(set(equipment), set(order))
        self.assertEqual(children[2], [3])
        self.assertFalse(warnings)


class LayoutTests(unittest.TestCase):
    def test_source_only(self):
        symbols, notes, lines = CORE["BuildDiagramLayout"]([1], {1: []}, {1: (2, 3, 5, 1)}, 12)
        self.assertEqual(symbols[1], (0, 0))
        self.assertEqual(notes[1], (3.625, 0))
        self.assertEqual(lines, [])

    def test_asymmetric_branches_and_long_notes(self):
        graph = {1: [2, 3, 4], 2: [5], 3: [], 4: [6, 7], 5: [], 6: [], 7: []}
        sizes = {1: (2, 1, 2, 3), 2: (1, 4, 12, 2), 3: (2, 1, 1, 8),
                 4: (1, 2, 1, 1), 5: (4, 5, 7, 1), 6: (1, 1, 1, 1), 7: (1, 1, 2, 1)}
        symbols, notes, lines = CORE["BuildDiagramLayout"](list(graph), graph, sizes, 12)
        self.assertEqual(len(lines), 10)
        self.assertEqual(len(set(lines)), len(lines))
        boxes = []
        for key, branch in graph.items():
            x, y = symbols[key]
            w, h, tw, th = sizes[key]
            if branch:
                self.assertAlmostEqual(x, (symbols[branch[0]][0] + symbols[branch[-1]][0]) / 2)
                self.assertIn((x, y - h / 2), [a for a, b in lines])
            if key != 1:
                self.assertIn((x, y + h / 2), [b for a, b in lines])
            self.assertGreater(notes[key][0] - tw / 2, x + w / 2)
            for (cx, cy), width, height in [(symbols[key], w, h), (notes[key], tw, th)]:
                for bx, by, bw, bh in boxes:
                    self.assertTrue(abs(cx-bx) >= (width+bw)/2 or abs(cy-by) >= (height+bh)/2)
                boxes.append((cx, cy, width, height))
        for (x1, y1), (x2, y2) in lines:
            self.assertTrue((x1 == x2) != (y1 == y2))
            for x, y, w, h in boxes:
                self.assertFalse(max(x1, x2) > x-w/2 and min(x1, x2) < x+w/2
                                 and max(y1, y2) > y-h/2 and min(y1, y2) < y+h/2)

    def test_deep_chain(self):
        graph = {i: [i+1] if i < 1200 else [] for i in range(1201)}
        order, children, skipped = CORE["BuildElectricalHierarchy"](0, graph.get)
        sizes = {key: (1, 1, 1, 1) for key in order}
        symbols, _, lines = CORE["BuildDiagramLayout"](order, children, sizes, 12)
        self.assertEqual(len(lines), 1200)
        self.assertEqual(symbols[1200], (0, -2100))


class CommandTests(unittest.TestCase):
    def test_mapping_and_view_names(self):
        rows = [["Panel", "A", "Detail", "1"], ["Panel", "B", "Detail", "2"], None, ["bad"]]
        self.assertEqual(CORE["ReadMappings"](rows), {("Panel", "A"): ("Detail", "1"),
                                                    ("Panel", "B"): ("Detail", "2")})
        self.assertFalse(CORE["ReadMappings"]("corrupt"))
        self.assertEqual(CORE["GetViewName"]("MSB:1", ["electrical one-line - msb-1",
                                                       "Electrical One-Line - MSB-1 (2)"]),
                         "Electrical One-Line - MSB-1 (3)")

    def test_parameter_display_and_fallbacks(self):
        ids = NS(RBS_ELEC_PANEL_NAME=1, ALL_MODEL_MARK=2,
                 RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM=3, RBS_ELEC_MAINS=4)
        api = Command(StorageType=NS(String=1, ElementId=2), BuiltInParameter=ids,
                      Element=NS(Name=NS(GetValue=lambda obj: obj.Name)))
        values = {1: NS(HasValue=True, StorageType=1, AsString=lambda: "DP-1"),
                  2: NS(HasValue=True, StorageType=1, AsString=lambda: "M1"),
                  3: NS(HasValue=True, StorageType=2, AsElementId=lambda: 111)}
        defaults = {4: NS(HasValue=True, StorageType=3, AsValueString=lambda: "800 A")}
        item = NS(Symbol=NS(Name="Panel type", Family=NS(Name="Panel"), get_Parameter=defaults.get),
                  get_Parameter=values.get, Document=NS(GetElement=lambda key: NS(Name="480Y/277V")))
        self.assertEqual(api.GetLabel(item, []), ("DP-1", "DP-1\r480Y/277V\r800 A"))
        del values[1]
        values.pop(3)
        defaults.clear()
        self.assertEqual(api.GetLabel(item, []), ("M1", "M1"))
        values.clear()
        self.assertEqual(api.GetLabel(item, []), ("Panel type", "Panel type"))

    def test_cancel_mapping_never_starts_transaction(self):
        doc = NS(IsReadOnly=False, IsModifiable=False, IsFamilyDocument=False)
        generate, script = Mock(), Mock()
        api = Command(__revit__=NS(ActiveUIDocument=NS(Document=doc)), script=script,
                      GetSourceEquipment=lambda uidoc: 1, GetDetailTypes=lambda doc: {1: 1},
                      GetEquipmentTree=lambda *args: ({1: NS(Symbol=1)}, [1], {1: []}),
                      GetLabel=lambda *args: ("MSB", "MSB"), GetTypeKey=lambda key: key,
                      GetDetailFamilyMappings=lambda *args: None, GenerateSingleLine=generate)
        api.RunCommand()
        generate.assert_not_called()
        script.save_config.assert_not_called()

    def test_failed_symbol_prunes_branch_without_reconnecting_children(self):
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
            if symbol == 2:
                raise ValueError("Unavailable")
            return symbol

        api = Command(TransactionStatus=statuses, SubTransaction=Begin,
                      OperationCanceledException=KeyboardInterrupt, RegenerationFailedException=RuntimeError,
                      XYZ=lambda *args: args, CreateEquipmentSymbol=Place, MoveToCenter=Mock(),
                      CreateEquipmentAnnotation=lambda *args: 1, Measure=lambda *args: ((0, 0), (1, 1)))
        graph = {1: [2, 3], 2: [4], 3: [], 4: []}
        warnings = []
        included, lines = api.PlaceEquipment(Mock(), NS(Scale=12), list(graph), graph,
                                              {k: k for k in graph}, {k: str(k) for k in graph},
                                              1, warnings)
        self.assertEqual(included, [1, 3])
        self.assertEqual(len(lines), 1)
        self.assertEqual(len(warnings), 2)
        scopes[1].RollBack.assert_called_once()
        for scope in scopes:
            scope.Dispose.assert_called_once()


if __name__ == "__main__":
    unittest.main()
