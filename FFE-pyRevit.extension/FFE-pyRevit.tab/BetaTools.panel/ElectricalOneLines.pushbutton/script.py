# -*- coding: utf-8 -*-
"""Generate an editable electrical single-line from a selected power source.

Key behaviors: trace downstream equipment, review family/type mappings,
then create a new drafting view with detail items, notes and feeders.
Revit 2025/2026: IronPython 2.7, ElementId.Value, view-based families only.
Design: measure native instances before routing. Preserve existing drawings
and never connect past equipment that failed to place.
"""

__title__ = "Electrical Single Lines"
__version__ = "Version = v0.1"
__doc__ = """Generate an electrical single-line diagram in a new drafting view.

Select one source electrical equipment instance, or pick it when prompted.
Map each model type to a loaded point-based Detail Item, then click Generate.
Review any omitted connections in the report. Run again to create a new view.

12.16.2026 - v0.1 BETA
Author: Joshua Zolla/Kyle Guggenheim"""

import os
import traceback
from collections import Counter, defaultdict
from contextlib import contextmanager

import clr
clr.AddReference("RevitAPI")
clr.AddReference("RevitAPIUI")
clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")
clr.AddReference("WindowsBase")

from System.Windows import GridLength, Thickness, VerticalAlignment, Visibility, TextWrapping
from System.Windows.Controls import ComboBox, Grid, RowDefinition, TextBlock
from Autodesk.Revit.DB import (
    BuiltInCategory, BuiltInParameter, Element, ElementId, ElementTransformUtils,
    ElementTypeGroup, FamilyInstance, FamilyPlacementType, FamilySymbol,
    FilteredElementCollector, Line, StorageType, SubTransaction, TextNote,
    TextNoteType, Transaction, TransactionGroup, TransactionStatus, View,
    ViewDrafting, ViewFamily, ViewFamilyType, XYZ,
)
from Autodesk.Revit.DB.Electrical import ElectricalSystem, ElectricalSystemType
from Autodesk.Revit.Exceptions import OperationCanceledException, RegenerationFailedException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from pyrevit import forms, script

from electrical_single_line import (
    BuildDiagramLayout, BuildElectricalHierarchy, GetViewName, ReadMappings,
)


# ____________________________________________________________________ EQUIPMENT
def IsEquipment(element):
    """Restrict both selection and downstream traversal to model equipment."""
    return (isinstance(element, FamilyInstance) and element.Category is not None
            and element.Category.Id.Value == int(BuiltInCategory.OST_ElectricalEquipment))


class EquipmentFilter(ISelectionFilter):
    """Allow picking one host-model electrical equipment instance."""

    def AllowElement(self, element):
        """Reject tags, links and terminal loads."""
        return IsEquipment(element)

    def AllowReference(self, reference, position):
        """Only whole elements are eligible."""
        return False


def GetSourceEquipment(uidoc):
    """Use a single valid preselection or prompt for a source."""
    ids = list(uidoc.Selection.GetElementIds())
    if len(ids) == 1:
        selected = uidoc.Document.GetElement(ids[0])
        if IsEquipment(selected):
            return selected
    reference = uidoc.Selection.PickObject(
        ObjectType.Element, EquipmentFilter(), "Pick the source electrical equipment")
    return uidoc.Document.GetElement(reference.ElementId)


def GetEquipmentTree(doc, source, warnings):
    """Index power circuits once, reading terminals only for reachable panels."""
    circuits = defaultdict(list)
    for circuit in FilteredElementCollector(doc).OfClass(ElectricalSystem):
        try:
            if circuit.SystemType != ElectricalSystemType.PowerCircuit:
                continue
            panel = circuit.BaseEquipment
            if panel is not None:
                circuits[panel.Id.Value].append(circuit)
        except Exception as error:
            warnings.append(u"Could not index circuit {} - {}".format(circuit.Id.Value, error))

    equipment = {source.Id.Value: source}

    def GetChildren(key):
        """Follow the directed base equipment to terminal equipment relation."""
        downstream = []
        for circuit in circuits.get(key, ()):
            try:
                for item in circuit.Elements:
                    if IsEquipment(item):
                        equipment[item.Id.Value] = item
                        downstream.append(item.Id.Value)
            except Exception as error:
                warnings.append(u"Could not read circuit {} from {} - {}".format(
                    circuit.Id.Value, key, error))
        return downstream

    order, children, skipped = BuildElectricalHierarchy(source.Id.Value, GetChildren)
    for parent, child, reason in skipped:
        warnings.append(u"Skipped {} -> {} ({})".format(parent, child, reason))
    return equipment, order, children


def GetTypeKey(symbol):
    """Use exact family/type names so mappings survive changes in ElementId."""
    return (symbol.Family.Name, Element.Name.GetValue(symbol))


def GetParameterText(item, parameterId):
    """Prefer instance values, then type values, in project display units."""
    for owner in (item, item.Symbol):
        parameter = owner.get_Parameter(parameterId)
        if not parameter or not parameter.HasValue:
            continue
        if parameter.StorageType == StorageType.String:
            value = parameter.AsString()
        elif parameter.StorageType == StorageType.ElementId:
            target = item.Document.GetElement(parameter.AsElementId())
            value = Element.Name.GetValue(target) if target else parameter.AsValueString()
        else:
            value = parameter.AsValueString()
        if value and value.strip():
            return value.strip()
    return u""


def GetLabel(item, warnings):
    """Return the identifier and editable note content without inferred ratings."""
    def Read(parameterId):
        """A failed optional field must not remove equipment from the drawing."""
        try:
            return GetParameterText(item, parameterId)
        except Exception as error:
            warnings.append(u"Equipment {} omitted {} - {}".format(
                item.Id.Value, parameterId, error))
            return u""

    name = (Read(BuiltInParameter.RBS_ELEC_PANEL_NAME)
            or Read(BuiltInParameter.ALL_MODEL_MARK) or GetTypeKey(item.Symbol)[1])
    system = Read(BuiltInParameter.RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM)
    mains = Read(BuiltInParameter.RBS_ELEC_MAINS)
    return name, u"\r".join(value for value in (name, system, mains) if value)


# ____________________________________________________________________ MAPPINGS
def GetDetailTypes(doc):
    """Exclude line-based families that need two points for placement."""
    symbols = (FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_DetailComponents)
               .OfClass(FamilySymbol))
    return {GetTypeKey(symbol): symbol for symbol in symbols
            if symbol.Family.FamilyPlacementType == FamilyPlacementType.ViewBased}


class MappingDialog(forms.WPFWindow):
    """Display a row per unique equipment type with a searchable detail picker."""

    def __init__(self, sourceName, counts, detailTypes, saved, warningCount):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "Mappings.xaml"))
        self.Result = None
        self._choices = sorted(detailTypes)
        self._pickers = {}
        self.summaryText.Text = u"Source  {}     |     {} equipment instances     |     {} model types".format(
            sourceName, sum(counts.values()), len(counts))
        if warningCount:
            self.warningText.Text = (
                u"{} warnings. The drawing will show one upstream "
                u"path per item. Review the report after generation.".format(warningCount))
            self.warningText.Visibility = Visibility.Visible
        labels = [u"{} : {}".format(*key) for key in self._choices]
        for key in sorted(counts):
            row = self.mappingGrid.RowDefinitions.Count
            self.mappingGrid.RowDefinitions.Add(RowDefinition(Height=GridLength.Auto))
            for column, value in enumerate((key[0], key[1], str(counts[key]))):
                cell = TextBlock(Text=value, TextWrapping=TextWrapping.Wrap)
                self._AddCell(cell, row, column)
            picker = ComboBox(IsTextSearchEnabled=True, MaxDropDownHeight=320)
            picker.ItemsSource = labels
            if saved.get(key) in detailTypes:
                picker.SelectedIndex = self._choices.index(saved[key])
            self._pickers[key] = picker
            self._AddCell(picker, row, 3)
            picker.SelectionChanged += self._UpdateStatus
        self.generateButton.Click += self._Generate
        self._UpdateStatus(None, None)

    def _AddCell(self, cell, row, column):
        """Keep dynamic cells aligned with the XAML header."""
        Grid.SetRow(cell, row)
        Grid.SetColumn(cell, column)
        cell.Margin = Thickness(8, 6, 8, 6)
        cell.VerticalAlignment = VerticalAlignment.Center
        self.mappingGrid.Children.Add(cell)

    def _UpdateStatus(self, sender, args):
        """Require an available detail type in every row."""
        missing = sum(picker.SelectedIndex < 0 for picker in self._pickers.values())
        self.generateButton.IsEnabled = missing == 0
        self.statusText.Text = (u"{} unmapped".format(missing) if missing else u"All types mapped")

    def _Generate(self, sender, args):
        """Return validated name pairs only on explicit generation."""
        self.Result = {key: self._choices[picker.SelectedIndex]
                       for key, picker in self._pickers.items()}
        self.Close()


def GetDetailFamilyMappings(sourceName, modelTypes, detailTypes, saved, warnings):
    """Review remembered choices before starting any document transactions."""
    dialog = MappingDialog(sourceName, Counter(modelTypes.values()), detailTypes,
                           saved, len(warnings))
    dialog.ShowDialog()
    return dialog.Result


# ____________________________________________________________________ REVIT OUTPUT
@contextmanager
def Edit(scope, group=False):
    """Close each native transaction explicitly and assimilate the group for one Undo."""
    try:
        if scope.Start() != TransactionStatus.Started:
            raise RuntimeError("Revit could not start the drawing transaction.")
        yield
        result = scope.Assimilate() if group else scope.Commit()
        if result != TransactionStatus.Committed:
            raise RuntimeError("Revit could not commit the drawing transaction.")
    finally:
        if scope.GetStatus() == TransactionStatus.Started:
            scope.RollBack()
        scope.Dispose()


def GetDefaultType(doc, group, typeClass):
    """Resolve the default or an available drafting/text type once per run."""
    typeId = doc.GetDefaultElementTypeId(group)
    if typeId != ElementId.InvalidElementId:
        return typeId
    for candidate in FilteredElementCollector(doc).OfClass(typeClass):
        if typeClass == TextNoteType or candidate.ViewFamily == ViewFamily.Drafting:
            return candidate.Id
    raise ValueError(u"No available {} in this project.".format(group))


def CreateDraftingView(doc, viewName, viewTypeId):
    """Always make a fresh, independent view and leave prior drawings untouched."""
    view = ViewDrafting.Create(doc, viewTypeId)
    view.Name = viewName
    view.Scale = 12
    return view


def CreateEquipmentSymbol(doc, view, symbol, point):
    """Place an activated point-based detail type in the drafting view."""
    if not symbol.IsActive:
        symbol.Activate()
    return doc.Create.NewFamilyInstance(point, symbol, view)


def CreateEquipmentAnnotation(doc, view, text, textTypeId, point):
    """Create an unwrapped multiline note with the project's text type."""
    return TextNote.Create(doc, view.Id, point, text, textTypeId)


def Measure(element, view):
    """Return actual view center and size, accounting for off-center family origins."""
    box = element.get_BoundingBox(view)
    if box is None or box.Max.X <= box.Min.X or box.Max.Y <= box.Min.Y:
        raise ValueError(u"Cannot measure element {} in the drafting view.".format(
            element.Id.Value))
    center = ((box.Min.X + box.Max.X) / 2.0, (box.Min.Y + box.Max.Y) / 2.0)
    return center, (box.Max.X - box.Min.X, box.Max.Y - box.Min.Y)


def MoveToCenter(doc, element, center, target):
    """Move in the view plane without changing the instance's elevation."""
    delta = XYZ(target[0] - center[0], target[1] - center[1], 0.0)
    if not delta.IsZeroLength():
        ElementTransformUtils.MoveElement(doc, element.Id, delta)


def CreateFeederLines(doc, view, lines):
    """Create one native detail curve per trunk, horizontal bus or drop."""
    for start, end in lines:
        a = XYZ(start[0], start[1], 0.0)
        b = XYZ(end[0], end[1], 0.0)
        doc.Create.NewDetailCurve(view, Line.CreateBound(a, b))


def PlaceEquipment(doc, view, order, children, symbols, labels, textTypeId, warnings):
    """Keep each item and note together. Never bypass a missing upstream symbol."""
    placed, branches = {}, {}
    eligible = set([order[0]])
    for index, key in enumerate(order):
        if key not in eligible:
            warnings.append(u"Skipped {} - upstream equipment was not placed.".format(key))
            continue
        # Stage at separate locations until Revit has calculated all extents.
        point = XYZ(index * 2.0, 0.0, 0.0)
        try:
            with Edit(SubTransaction(doc)):
                item = CreateEquipmentSymbol(doc, view, symbols[key], point)
                note = CreateEquipmentAnnotation(doc, view, labels[key], textTypeId, point)
                if item is None or note is None:
                    raise ValueError("Revit did not create the symbol and note.")
        except (RegenerationFailedException, OperationCanceledException):
            raise
        except Exception as error:
            if key == order[0]:
                raise
            warnings.append(u"Skipped {} ({}) - {}".format(key, labels[key].split(u"\r")[0], error))
            continue
        placed[key] = (item, note)
        eligible.update(children[key])

    doc.Regenerate()
    sizes, centers = {}, {}
    included = [key for key in order if key in placed]
    for key in included:
        item, note = placed[key]
        itemCenter, itemSize = Measure(item, view)
        noteCenter, noteSize = Measure(note, view)
        centers[key] = itemCenter, noteCenter
        sizes[key] = itemSize + noteSize
        branches[key] = [child for child in children[key] if child in placed]

    locations, noteLocations, lines = BuildDiagramLayout(included, branches, sizes, view.Scale)
    for key in included:
        item, note = placed[key]
        MoveToCenter(doc, item, centers[key][0], locations[key])
        MoveToCenter(doc, note, centers[key][1], noteLocations[key])
    return included, lines


def GenerateSingleLine(doc, sourceName, order, children, symbols, labels, warnings):
    """Build one undoable drawing, rolling it back on a fatal placement or routing error."""
    viewName = GetViewName(sourceName, (v.Name for v in FilteredElementCollector(doc).OfClass(View)))
    viewTypeId = GetDefaultType(doc, ElementTypeGroup.ViewTypeDrafting, ViewFamilyType)
    textTypeId = GetDefaultType(doc, ElementTypeGroup.TextNoteType, TextNoteType)
    with Edit(TransactionGroup(doc, "Generate Electrical Single-Line"), group=True):
        with Edit(Transaction(doc, "Create electrical drafting view")):
            view = CreateDraftingView(doc, viewName, viewTypeId)
        with Edit(Transaction(doc, "Place electrical symbols and annotations")):
            included, lines = PlaceEquipment(
                doc, view, order, children, symbols, labels, textTypeId, warnings)
        if lines:
            with Edit(Transaction(doc, "Draw electrical feeders")):
                CreateFeederLines(doc, view, lines)
    return view, included, len(lines)


# ____________________________________________________________________ COMMAND
def RunCommand():
    """Complete all prompts before editing and persist choices only after success."""
    uidoc = __revit__.ActiveUIDocument
    if uidoc is None or uidoc.Document.IsFamilyDocument:
        forms.alert("Open a Revit project before running Electrical Single Lines.")
        return
    doc = uidoc.Document
    if doc.IsReadOnly or doc.IsModifiable:
        forms.alert("Open an editable project and finish any active edit before generating.")
        return

    source = GetSourceEquipment(uidoc)
    detailTypes = GetDetailTypes(doc)
    if not detailTypes:
        forms.alert("Load at least one point-based Detail Item family into the project first.")
        return
    warnings = []
    equipment, order, children = GetEquipmentTree(doc, source, warnings)
    modelTypes = {key: GetTypeKey(equipment[key].Symbol) for key in order}
    labelData = {key: GetLabel(equipment[key], warnings) for key in order}
    sourceName = labelData[order[0]][0]
    labels = {key: labelData[key][1] for key in order}
    try:
        saved = ReadMappings(script.get_config().get_option("detail_mappings", []))
    except Exception as error:
        saved = {}
        warnings.append(u"Could not read saved mappings - {}".format(error))
    mapping = GetDetailFamilyMappings(sourceName, modelTypes, detailTypes, saved, warnings)
    if mapping is None:
        return
    symbols = {key: detailTypes[mapping[modelTypes[key]]] for key in order}
    view, included, lineCount = GenerateSingleLine(
        doc, sourceName, order, children, symbols, labels, warnings)

    # Settings and navigation are deliberately outside the transaction group.
    try:
        for key in included:
            saved[modelTypes[key]] = mapping[modelTypes[key]]
        config = script.get_config()
        config.detail_mappings = [list(key + saved[key]) for key in sorted(saved)]
        script.save_config()
    except Exception as error:
        warnings.append(u"Could not save mappings - {}".format(error))
    try:
        uidoc.RequestViewChange(view)
    except Exception as error:
        warnings.append(u"Open the new drafting view manually - {}".format(error))

    print(u"Created {}".format(view.Name))
    print(u"{} detail items, {} text notes, {} feeder segments, {} skipped equipment.".format(
        len(included), len(included), lineCount, len(order) - len(included)))
    if warnings:
        print(u"Warnings ({})".format(len(warnings)))
        for warning in warnings:
            print(warning)


if __name__ == "__main__":
    try:
        RunCommand()
    except OperationCanceledException:
        pass
    except Exception as error:
        print(traceback.format_exc())
        forms.alert(u"Electrical Single Lines could not finish.\n\n{}".format(error))
