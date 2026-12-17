# -*- coding: utf-8 -*-
"""Prepare electrical equipment symbols for manual single-line drafting.

Key behaviors: map all host equipment types to detail items, record the
instance IDs and place each symbol beside its editable note in a new view.
Revit 2025/2026: IronPython 2.7, ElementId.Value, view-based families only.
Design: measure native instances for spacing and preserve existing drawings.
"""

__title__ = "ESL"
__version__ = "Version = v0.2"
__doc__ = """Place all project electrical equipment in a new drafting view.

Map each model type to a loaded point-based Detail Item, then click Generate.
Arrange the symbols and notes manually. No connections are drawn.
Use writable instance parameters ElementId and ElementId_Associated Model Element
on the detail items to record the detail and equipment IDs.

12.17.2026 - v0.2 BETA
Author: Joshua Zolla/Kyle Guggenheim"""

import os
import traceback
from collections import Counter

import clr
clr.AddReference("RevitAPI")
clr.AddReference("RevitAPIUI")
clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")
clr.AddReference("WindowsBase")

from System.Windows import GridLength, Thickness, VerticalAlignment, Visibility, TextWrapping
from System.Windows.Controls import ComboBox, Grid, RowDefinition, TextBlock
from Autodesk.Revit.DB import (
    BuiltInCategory, ElementTransformUtils,
    ElementTypeGroup, FamilyInstance, FamilyPlacementType, FamilySymbol,
    FilteredElementCollector, SubTransaction, TextNote,
    TextNoteType, Transaction, TransactionGroup, View,
    ViewDrafting, ViewFamilyType, XYZ,
)
from Autodesk.Revit.Exceptions import OperationCanceledException, RegenerationFailedException
from pyrevit import forms, script

from electrical_single_line import BuildEquipmentGrid, GetViewName, ReadMappings
from ffe_electrical_equipment import Edit, GetDefaultType, GetLabel, GetTypeKey, LinkNote, SetDetailIds


# ____________________________________________________________________ EQUIPMENT
def GetEquipment(doc):
    """Include every electrical equipment instance, regardless of circuit or view."""
    instances = (FilteredElementCollector(doc)
                 .OfCategory(BuiltInCategory.OST_ElectricalEquipment)
                 .OfClass(FamilyInstance).WhereElementIsNotElementType())
    return {item.Id.Value: item for item in instances}


# ____________________________________________________________________ MAPPINGS
def GetDetailTypes(doc):
    """Exclude line-based families that need two points for placement."""
    symbols = (FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_DetailComponents)
               .OfClass(FamilySymbol))
    return {GetTypeKey(symbol): symbol for symbol in symbols
            if symbol.Family.FamilyPlacementType == FamilyPlacementType.ViewBased}


class MappingDialog(forms.WPFWindow):
    """Display a row per unique equipment type with a searchable detail picker."""

    def __init__(self, counts, detailTypes, saved, warningCount):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "Mappings.xaml"))
        self.Result = None
        self._choices = sorted(detailTypes)
        self._pickers = {}
        self.summaryText.Text = u"{} equipment instances in this project     |     {} model types".format(
            sum(counts.values()), len(counts))
        if warningCount:
            self.warningText.Text = (
                u"{} warnings. Review the report after generation.".format(warningCount))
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


def GetDetailFamilyMappings(modelTypes, detailTypes, saved, warnings):
    """Review remembered choices before starting any document transactions."""
    dialog = MappingDialog(Counter(modelTypes.values()), detailTypes, saved, len(warnings))
    dialog.ShowDialog()
    return dialog.Result


# ____________________________________________________________________ REVIT OUTPUT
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


def PlaceEquipment(doc, view, order, symbols, labels, textTypeId, warnings):
    """Place independent pairs, then space them using their regenerated extents."""
    placed = {}
    for index, key in enumerate(order):
        point = XYZ(index * 2.0, 0.0, 0.0)
        try:
            with Edit(SubTransaction(doc)):
                item = CreateEquipmentSymbol(doc, view, symbols[key], point)
                note = CreateEquipmentAnnotation(doc, view, labels[key], textTypeId, point)
                if item is None or note is None:
                    raise ValueError("Revit did not create the symbol and note.")
                SetDetailIds(item, key, warnings)
                LinkNote(item, note, key)
        except (RegenerationFailedException, OperationCanceledException):
            raise
        except Exception as error:
            warnings.append(u"Skipped {} ({}) - {}".format(key, labels[key].split(u"\r")[0], error))
            continue
        placed[key] = (item, note)

    if not placed:
        raise ValueError(u"No equipment could be placed.\n{}".format(warnings[-1]))

    doc.Regenerate()
    sizes, centers = {}, {}
    included = [key for key in order if key in placed]
    for key in included:
        item, note = placed[key]
        itemCenter, itemSize = Measure(item, view)
        noteCenter, noteSize = Measure(note, view)
        centers[key] = itemCenter, noteCenter
        sizes[key] = itemSize + noteSize

    locations, noteLocations = BuildEquipmentGrid(included, sizes, view.Scale)
    for key in included:
        item, note = placed[key]
        MoveToCenter(doc, item, centers[key][0], locations[key])
        MoveToCenter(doc, note, centers[key][1], noteLocations[key])
    return included


def GenerateSingleLine(doc, order, symbols, labels, warnings):
    """Create the drafting view and its contents as one undoable operation."""
    viewName = GetViewName(v.Name for v in FilteredElementCollector(doc).OfClass(View))
    viewTypeId = GetDefaultType(doc, ElementTypeGroup.ViewTypeDrafting, ViewFamilyType)
    textTypeId = GetDefaultType(doc, ElementTypeGroup.TextNoteType, TextNoteType)
    with Edit(TransactionGroup(doc, "Prepare Electrical Single-Line"), group=True):
        with Edit(Transaction(doc, "Create electrical drafting view")):
            view = CreateDraftingView(doc, viewName, viewTypeId)
        with Edit(Transaction(doc, "Place electrical symbols and annotations")):
            included = PlaceEquipment(doc, view, order, symbols, labels, textTypeId, warnings)
    return view, included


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

    equipment = GetEquipment(doc)
    if not equipment:
        forms.alert("No electrical equipment instances were found in this project.")
        return
    detailTypes = GetDetailTypes(doc)
    if not detailTypes:
        forms.alert("Load at least one point-based Detail Item family into the project first.")
        return
    warnings = []
    modelTypes = {key: GetTypeKey(item.Symbol) for key, item in equipment.items()}
    labels = {key: GetLabel(item, warnings) for key, item in equipment.items()}
    order = sorted(equipment, key=lambda key: (modelTypes[key], labels[key].lower(), key))
    try:
        saved = ReadMappings(script.get_config().get_option("detail_mappings", []))
    except Exception as error:
        saved = {}
        warnings.append(u"Could not read saved mappings - {}".format(error))
    mapping = GetDetailFamilyMappings(modelTypes, detailTypes, saved, warnings)
    if mapping is None:
        return
    symbols = {key: detailTypes[mapping[modelTypes[key]]] for key in order}
    view, included = GenerateSingleLine(doc, order, symbols, labels, warnings)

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
    print(u"{} detail items, {} text notes, {} skipped equipment.".format(
        len(included), len(included), len(order) - len(included)))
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
