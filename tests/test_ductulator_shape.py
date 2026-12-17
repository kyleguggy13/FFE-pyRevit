"""Verify Ductulator's Revit-side behavior without loading Revit.

Key behaviors: change type and size in one transaction, verify the result,
roll back on any failure, report connections that came apart, and suggest
the VA duct service from what a duct's system feeds.
Revit API notes: mock DuctType, ChangeTypeId, and transaction boundaries.
Design decisions: execute the real functions; substitute only the host API.
"""
import ast
import json
from pathlib import Path
from types import SimpleNamespace as NS
import unittest
from unittest.mock import Mock


SCRIPT = (Path(__file__).resolve().parents[1] / "FFE-pyRevit.extension"
          / "FFE-pyRevit.tab/MEPTools.panel/Ductulator.pushbutton/script.py")
DIAMETER, WIDTH, HEIGHT = "diameter", "width", "height"


class Param:
    def __init__(self, value, read_only=False):
        self.value, self.IsReadOnly, self.HasValue = value, read_only, True

    def AsDouble(self):
        return self.value

    def AsString(self):
        return self.value

    def Set(self, value):
        self.value = value


class FakeType:
    def __init__(self, type_id, shape, name):
        self.Id, self.Shape, self.name = NS(Value=type_id), shape, name
        self.FamilyName = {"Round": "Round Duct", "Rect": "Rectangular Duct", "Oval": "Oval Duct"}[shape]

    def get_Parameter(self, _):
        return Param(self.name)


class FakeDuct:
    def __init__(self, model, params, connected=(True, True)):
        self.model, self.Id, self.params = model, NS(Value=101), params
        self.ConnectorManager = NS(Connectors=[NS(IsConnected=value) for value in connected])

    def get_Parameter(self, key):
        return self.params.get(key)

    def LookupParameter(self, _):
        return None

    def ChangeTypeId(self, type_id):
        shape = next(t.Shape for t in self.model.types if t.Id is type_id)
        self.model.log.append("type")
        if not self.model.ignores_type:
            self.pending = ({DIAMETER: Param(1.0)} if shape == "Round"
                            else {WIDTH: Param(1.0), HEIGHT: Param(1.0)})
        for connector in self.ConnectorManager.Connectors[:self.model.breaks]:
            connector.IsConnected = False
        return NS(Value=-1)


class Model:
    """Stand in for the document, collector, and transaction."""

    def __init__(self, commit="Committed", breaks=0, ignores_type=False):
        self.types = [FakeType(22, "Round", "Tees"), FakeType(21, "Round", "Taps"),
                      FakeType(11, "Rect", "Taps"), FakeType(31, "Oval", "Taps")]
        self.log, self.commit = [], commit
        self.breaks, self.ignores_type = breaks, ignores_type
        self.duct = None

    def Regenerate(self):
        # New size parameters appear only here, as they do in Revit.
        if getattr(self.duct, "pending", None):
            self.duct.params, self.duct.pending = self.duct.pending, None

    def load(self):
        model = self

        class Transaction:
            def __init__(self, _doc, _name):
                pass

            def Start(self):
                model.log.append("start")

            def Commit(self):
                model.log.append("commit")
                return model.commit

            def RollBack(self):
                model.log.append("rollback")

        parameters = NS(RBS_CURVE_DIAMETER_PARAM=DIAMETER, RBS_CURVE_WIDTH_PARAM=WIDTH,
                        RBS_CURVE_HEIGHT_PARAM=HEIGHT, RBS_DUCT_FLOW_PARAM="flow",
                        RBS_VELOCITY="velocity", RBS_FRICTION="friction",
                        SYMBOL_NAME_PARAM="name", ALL_MODEL_MARK="mark")
        namespace = {
            "EPSILON": 1e-9, "doc": self, "BuiltInParameter": parameters,
            "ConnectorProfileType": NS(Round="Round", Rectangular="Rect"),
            "DuctType": object, "Transaction": Transaction,
            "TransactionStatus": NS(Committed="Committed"),
            "FilteredElementCollector": lambda _doc: NS(OfClass=lambda _type: self.types),
            "UnitUtils": None,
            "BuiltInCategory": NS(OST_DuctTerminal=-1, OST_MechanicalEquipment=-2),
            "ElementId": lambda value: NS(Value=value),
            "DuctSystemType": NS(SupplyAir="supply", ReturnAir="return", ExhaustAir="exhaust"),
            "FlowDirectionType": NS(Out="out"),
            "UnitTypeId": NS(CubicFeetPerMinute=0, FeetPerMinute=0,
                             InchesOfWater60DegreesFahrenheitPer100Feet=0),
        }
        tree = ast.parse(SCRIPT.read_text(encoding="utf-8"))
        tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)
                     and node.name != "log_action"]
        exec(compile(tree, str(SCRIPT), "exec"), namespace)
        namespace["is_duct_curve_element"] = lambda _element: True
        return namespace


def rectangular(model, **kwargs):
    model.duct = FakeDuct(model, {WIDTH: Param(2.0), HEIGHT: Param(1.0)}, **kwargs)
    return model.duct


def terminal(category, direction="in", system_id=7):
    """A diffuser (-1) or equipment (-2), with a piping connector that raises."""
    class PipeConnector:
        @property
        def MEPSystem(self):
            raise ValueError("not supported")

    air = NS(MEPSystem=NS(Id=NS(Value=system_id)), Direction=direction)
    return NS(Category=NS(Id=NS(Value=category)),
              MEPModel=NS(ConnectorManager=NS(Connectors=[PipeConnector(), air])))


def system(system_type, *terminals):
    return NS(MEPSystem=NS(Id=NS(Value=7), SystemType=system_type, Elements=terminals))


def ironpython_dumps(value, ensure_ascii=True):
    """Reproduce IronPython 2.7, which cannot escape non-ASCII text itself."""
    text = json.dumps(value, ensure_ascii=False)
    if ensure_ascii and not text.isascii():
        raise UnicodeError("Unable to translate bytes")
    return text


def load_handler(namespace):
    tree = ast.parse(SCRIPT.read_text(encoding="utf-8"))
    tree.body = [node for node in tree.body
                 if isinstance(node, ast.ClassDef) and node.name == "DuctResizeHandler"]
    namespace.update(IExternalEventHandler=object, OperationCanceledException=KeyError,
                     LOGGER=Mock(), traceback=Mock())
    exec(compile(tree, str(SCRIPT), "exec"), namespace)
    return namespace["DuctResizeHandler"]


TO_ROUND = {"elementId": 101, "shape": "round", "diameterIn": 18, "ductTypeId": 21}


class DuctulatorShapeTests(unittest.TestCase):
    def test_lists_only_round_and_rectangular_types(self):
        model = Model()
        types = model.load()["read_duct_data"](rectangular(model))["ductTypes"]
        self.assertEqual([(t["id"], t["shape"], t["name"]) for t in types], [
            (11, "rectangular", "Rectangular Duct: Taps"),
            (21, "round", "Round Duct: Taps"),
            (22, "round", "Round Duct: Tees"),
        ])

    def test_resize_keeps_the_type(self):
        model = Model()
        duct, status, message = model.load()["apply_duct_size"](
            rectangular(model), {"elementId": 101, "shape": "rectangular", "widthIn": 18, "heightIn": 15})
        self.assertEqual((duct.params[WIDTH].value, duct.params[HEIGHT].value), (1.5, 1.25))
        self.assertEqual((status, message), ("ready", "Updated duct 101 to 18 x 15 in."))
        self.assertEqual(model.log, ["start", "commit"])

    def test_shape_change_sets_type_and_size_together(self):
        model = Model()
        duct, status, message = model.load()["apply_duct_size"](rectangular(model), TO_ROUND)
        self.assertEqual(duct.params[DIAMETER].value, 1.5)
        self.assertEqual((status, message), ("ready", "Updated duct 101 to 18 in round."))
        self.assertEqual(model.log, ["start", "type", "commit"])

    def test_round_changes_to_rectangular(self):
        model = Model()
        model.duct = FakeDuct(model, {DIAMETER: Param(1.0)})
        duct, _, _ = model.load()["apply_duct_size"](model.duct, {
            "elementId": 101, "shape": "rectangular", "widthIn": 24, "heightIn": 12, "ductTypeId": 11})
        self.assertEqual((duct.params[WIDTH].value, duct.params[HEIGHT].value), (2.0, 1.0))

    def test_reports_connections_that_came_apart(self):
        for breaks, text in ((1, "1 connection came apart"), (2, "2 connections came apart")):
            model = Model(breaks=breaks)
            _, status, message = model.load()["apply_duct_size"](rectangular(model), TO_ROUND)
            self.assertEqual(status, "warning")
            self.assertIn(text, message)

    def test_missing_or_wrong_shape_type_never_starts_a_transaction(self):
        for type_id in (None, 11, 999):
            model = Model()
            with self.assertRaisesRegex(Exception, "Choose a round duct type"):
                model.load()["apply_duct_size"](rectangular(model), dict(TO_ROUND, ductTypeId=type_id))
            self.assertEqual(model.log, [])

    def test_rejected_commit_and_unchanged_shape_roll_back(self):
        for options, text in (({"commit": "RolledBack"}, "did not accept"),
                              ({"ignores_type": True}, "diameter")):
            model = Model(**options)
            with self.assertRaisesRegex(Exception, text):
                model.load()["apply_duct_size"](rectangular(model), TO_ROUND)
            self.assertEqual(model.log[-1], "rollback")

    def test_suggests_service_from_what_the_system_feeds(self):
        suggest = Model().load()["suggest_duct_service"]
        diffuser, vav, ahu = terminal(-1), terminal(-2), terminal(-2, "out")
        cases = [
            (system("return", diffuser), "low", "return air"),
            (system("exhaust", diffuser), "low", "exhaust air"),
            (system("supply", vav, vav), "medium", "only equipment"),
            (system("supply", diffuser), "low", "only diffusers"),
            (system("supply", vav, diffuser), "low", "both equipment and diffusers. Confirm"),
            # An AHU that is not the system's base equipment is its source, not a load.
            (system("supply", ahu, diffuser), "low", "only diffusers"),
            (system("supply", ahu, vav), "medium", "only equipment"),
            (system("supply", ahu), None, "Not detected"),
            # A VAV's own discharge counts as a source only in the system it feeds.
            (system("supply", terminal(-2, "out", system_id=8)), "medium", "only equipment"),
            (system("supply"), None, "Not detected"),
            (system("other", diffuser), None, "Not detected"),
            (NS(MEPSystem=None), None, "Not detected"),
            (NS(), None, "Not detected"),
        ]
        for duct, service, reason in cases:
            with self.subTest(service=service, reason=reason):
                actual = suggest(duct)
                self.assertEqual(actual[0], service)
                self.assertIn(reason, actual[1])

    def test_unreadable_system_does_not_stop_a_duct_loading(self):
        model = Model()
        data = model.load()["read_duct_data"](rectangular(model))
        self.assertIsNone(data["service"])
        self.assertIn("Not detected", data["serviceReason"])

    def test_json_escapes_revit_diameter_symbol(self):
        namespace = Model().load()
        namespace["json"] = NS(dumps=ironpython_dumps)
        data = {"sizeText": '18"\u00f8', "name": "\u00d8 Tap \\ \u2028", "flowCfm": None}
        text = namespace["json_dumps"](data)
        self.assertTrue(text.isascii())
        self.assertEqual(json.loads(text), data)

    def test_page_gets_a_reply_even_if_the_result_cannot_be_sent(self):
        model = Model()
        handler = load_handler(model.load())(rectangular(model))
        handler.window = Mock()
        handler.window.send_resize_result.side_effect = [UnicodeError("bad text"), None]
        handler.queue_resize(TO_ROUND)
        handler.Execute(None)
        first, last = [call.args[0] for call in handler.window.send_resize_result.call_args_list]
        self.assertEqual((first["status"], first["duct"]["shape"]), ("ready", "round"))
        self.assertEqual(last["status"], "warning")
        self.assertNotIn("duct", last)


if __name__ == "__main__":
    unittest.main()
