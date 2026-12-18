# -*- coding: utf-8 -*-
"""Browse project equipment and drag FFE single-line details into a drafting view.

Revit 2025/2026: persistent IronPython 2.7 WPF window. Modeless handlers
only touch snapshots and queue requests. Revalidate IDs, type names and view
inside Revit before asking for a point. Each placement is one undoable edit.
"""
__title__ = "SLD Browser"
__persistentengine__ = True
__doc__ = """Drag equipment or any FFE_SLD_ symbol into a drafting view.
Click to place, or press Esc to cancel. Use Elec Equip Sync to refresh labels."""

import os
from itertools import groupby
import clr

for assembly in ("RevitAPI", "RevitAPIUI", "PresentationCore", "PresentationFramework",
                 "WindowsBase", "System.Drawing"):
    clr.AddReference(assembly)

from System import TimeSpan
from System.Collections.Generic import List
from System.Drawing import Size
from System.Drawing.Imaging import ImageFormat
from System.IO import File, MemoryStream
from System.Windows import Application, RoutedEventHandler, SystemParameters, Visibility, Thickness
from System.Windows.Controls import Button, ComboBox, ItemsControl, ScrollViewer, TextBlock
from System.Windows.Input import MouseButtonState
from System.Windows.Media import Brushes, VisualTreeHelper
from System.Windows.Media.Imaging import BitmapCacheOption, BitmapImage
from System.Windows.Threading import DispatcherTimer

from Autodesk.Revit import DB, UI
from Autodesk.Revit.Exceptions import OperationCanceledException
from pyrevit import forms

from ffe_electrical_equipment import GetLabel, GetTypeKey
from ffe_sld import GetEquipment, GetSymbols, IndexView, Place
from ffe_sld_rules import DraftTypes, EquipmentType, FAMILIES, GetStatus, PhaseType

_HINT = u"Drag or double-click a row, then click the insertion point in the drawing."
_WINDOWS = []
_PREVIEW_DIR = os.path.join(os.path.dirname(__file__), "support", "previews")


def GetEquipmentPhase(item, phases):
    """Use the model's creation and demolition phases, including unset phase IDs."""
    return PhaseType(phases.get(item.CreatedPhaseId.Value), phases.get(item.DemolishedPhaseId.Value))


def GetPreviewFiles():
    """Match actual files only, without interpreting project type names as paths."""
    try:
        return {name.lower(): os.path.join(_PREVIEW_DIR, name)
                for name in os.listdir(_PREVIEW_DIR) if name.lower().endswith(".png")}
    except OSError:
        return {}


def _DecodePreview(stream):
    """Load the pixels immediately so a designer can replace the PNG while browsing."""
    image = BitmapImage()
    image.BeginInit()
    image.CacheOption = BitmapCacheOption.OnLoad
    image.StreamSource = stream
    image.EndInit()
    image.Freeze()
    return image


def _ReadPreview(path):
    """Dispose the file handle even when the PNG is incomplete or invalid."""
    stream = File.OpenRead(path)
    try:
        return _DecodePreview(stream)
    finally:
        stream.Dispose()


def GetPreview(symbol, family, name, files, cache):
    """Prefer a type PNG, then a shared family PNG, then the Revit preview."""
    for filename in (u"{}__{}.png".format(family, name), u"{}.png".format(family)):
        path = files.get(filename.lower())
        if not path:
            continue
        if path not in cache:
            try:
                cache[path] = _ReadPreview(path)
            except Exception:
                # A bad type image must not suppress a usable family image.
                cache[path] = None
        if cache[path] is not None:
            return cache[path]

    bitmap = symbol.GetPreviewImage(Size(112, 112))
    if bitmap is None:
        return None
    stream = MemoryStream()
    try:
        bitmap.Save(stream, ImageFormat.Png)
        stream.Position = 0
        return _DecodePreview(stream)
    finally:
        stream.Dispose()
        bitmap.Dispose()


class Heading(object):
    """A group control with no placement action."""
    IsHeading = True

    def __init__(self, group, count, collapsed):
        self.Group, self.Count = group, count
        self.Chevron = "M0,0 L4,4 L0,8" if collapsed else "M0,0 L4,4 L8,0"


class TypeOption(forms.Reactive):
    """Keep the selected button bound to the family, even in recycled rows."""

    def __init__(self, name, chosen):
        self.Name, self.Chosen = name, chosen


class Row(forms.Reactive):
    """One selectable equipment instance or drafting family."""
    IsHeading = False

    def __init__(self, group, title, subtitle, description, roles, modelKey, identity,
                 placements, choices, names=(), saved=None, phaseType=None):
        self.Group, self.Title, self.Subtitle = group, title, subtitle
        self.Description, self.Roles = description, roles
        self.ModelKey, self.Identity = modelKey, identity
        self.PhaseType = phaseType
        self.Placements = placements
        self.EquipmentVisibility = Visibility.Visible if modelKey else Visibility.Collapsed
        self.OptionsVisibility = Visibility.Collapsed if modelKey else Visibility.Visible
        self.DraftType = saved if saved in names else (names[0] if names else None)
        self.Options = [TypeOption(name, name == self.DraftType) for name in names]
        self.Preview = None
        self.Issues = [issue for ids, issue in placements if issue]
        self.Errors = []
        for role in roles:
            if role not in choices:
                self.Errors.append(u"Family not loaded: " + role)
            elif not choices[role]:
                self.Errors.append(u"Requires a point-based Detail Item: " + role)
        self.State = GetStatus(placements) if modelKey else ""
        if self.Errors:
            self.State = "Unavailable"
        self.Color = {"Placed": "#08734E", "Incomplete": "#955200",
                      "Unavailable": "#AC362F"}.get(self.State, "#587085")
        self.Tip = u"\n".join(([title, subtitle, description] + list(roles) if modelKey
                               else [title] + list(names)) + self.Errors + self.Issues)
        self.Search = (self.Tip + u" " + group + u" " + (modelKey[0] if modelKey else u"")).lower()


class Requests(UI.IExternalEventHandler):
    """Own the window until its Revit event subscriptions are released."""

    def __init__(self, window):
        self.Window = window

    def GetName(self):
        return "FFE Single Line Browser"

    def Execute(self, app):
        """Only this external event and the native drop callback run user requests."""
        window = self.Window
        if window.ClosedFlag:
            window.Detach(app)
            self.Window = None
            return
        action = window.Pending
        window.Pending = None
        if action:
            window.Run(app.ActiveUIDocument, action)


class Drop(UI.IDropHandler):
    """Revit calls Execute only on a successful drop over the Revit UI."""

    def __init__(self, window, action):
        self._window, self._action = window, action

    def Execute(self, uidoc, data):
        self._window.Run(uidoc, self._action)


class Browser(forms.WPFWindow):
    """WPF controls bind to plain snapshot rows, never live model parameters."""

    def __init__(self):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "Browser.xaml"),
                                 handle_esc=False)
        self.Pending = None
        self.ClosedFlag = False
        self._busy = False
        self._drag = None
        self._doc = self._view = None
        self._saved, self._types, self._images = {}, {}, {}
        self._previewFiles = None
        self._draftChoices, self._collapsed = {}, set()
        self._scroll = None
        self._wheel = DispatcherTimer()
        self._wheel.Interval = TimeSpan.FromMilliseconds(16)
        self._wheel.Tick += self._ScrollStep
        self._equipment, self._drafting = [], []
        self._event = UI.ExternalEvent.Create(Requests(self))
        self.refreshButton.Click += self._RefreshClick
        self.search.TextChanged += self._Filter
        self.unplaced.Click += self._Filter
        self.tabs.SelectionChanged += self._ChangeTab
        self.rows.SelectionChanged += self._Select
        self.rows.AddHandler(Button.ClickEvent, RoutedEventHandler(self._RowClick))
        self.rows.PreviewMouseWheel += self._Wheel
        self.rows.PreviewMouseLeftButtonDown += self._Press
        self.rows.PreviewMouseMove += self._Drag
        self.rows.PreviewMouseLeftButtonUp += self._Release
        self.findButton.Click += self._Locate
        self.placeButton.Click += self._Place
        self.Closed += self._Close

    def Attach(self, app):
        """Track document and view switches while the window is open."""
        app.ViewActivated += self._ViewChanged
        app.Application.DocumentChanged += self._DocumentChanged
        _WINDOWS.append(self)
        self.Run(app.ActiveUIDocument, ("refresh",))

    def Detach(self, app):
        """Revit requires event unsubscription inside an API callback."""
        app.ViewActivated -= self._ViewChanged
        app.Application.DocumentChanged -= self._DocumentChanged
        self._event.Dispose()
        self._doc = None
        self._images.clear()
        if self in _WINDOWS:
            _WINDOWS.remove(self)

    def _Close(self, sender, args):
        self._wheel.Stop()
        self.ClosedFlag = True
        self._event.Raise()

    def _ViewChanged(self, sender, args):
        if not self.ClosedFlag:
            self._Queue(("refresh",))

    def _DocumentChanged(self, sender, args):
        """Undo/redo also changes placement counts. Normal edits have manual refresh."""
        if not self.ClosedFlag and not self._busy and args.GetDocument() == self._doc:
            if "Undo" in str(args.Operation) or "Redo" in str(args.Operation):
                self._Queue(("refresh",))

    def _RefreshClick(self, sender, args):
        self._images.clear()
        self._previewFiles = None
        self._Queue(("refresh",))

    def _Queue(self, action):
        """Never overwrite an outstanding placement with a later UI action."""
        if self.Pending or self._busy or self.ClosedFlag:
            return
        self.Pending = action
        result = self._event.Raise()
        if result not in (UI.ExternalEventRequest.Accepted, UI.ExternalEventRequest.Pending):
            self.Pending = None
            self._Message("Finish the current Revit command and try again.", True)

    def _Message(self, message, warn=False):
        self.feedback.Text = message
        self.feedback.Foreground = Brushes.Maroon if warn else Brushes.DarkSlateGray

    def _Reload(self, uidoc):
        """Take a fresh snapshot with one view index and one preview per detail type."""
        doc = uidoc.Document if uidoc else None
        oldView = self._view
        if self._doc != doc:
            self._images.clear()
            self._previewFiles = None
            self._saved.clear()
            self._draftChoices.clear()
            self._collapsed.clear()
        self._doc, self._view = doc, None
        self._equipment, self._drafting, self._types = [], [], {}
        self._drag = None
        if doc is None or doc.IsFamilyDocument:
            self.viewName.Text = "Open a Revit project."
            self._Filter()
            return
        view = uidoc.ActiveView
        warnings = []
        if self._previewFiles is None:
            self._previewFiles = GetPreviewFiles()
        symbols = GetSymbols(doc)
        for role in sorted(symbols):
            self._types[role] = {}
            for name, symbol in sorted(symbols[role].items()):
                uid = symbol.UniqueId
                if symbol.Family.FamilyPlacementType == DB.FamilyPlacementType.ViewBased:
                    self._types[role][name] = uid
                # A family/type rename keeps its Revit ID but changes the preview filename.
                key = (uid, role, name)
                if key not in self._images:
                    try:
                        self._images[key] = GetPreview(symbol, role, name, self._previewFiles, self._images)
                    except Exception:
                        self._images[key] = None
            names = DraftTypes(symbols[role])
            row = Row(role, role, "", "", (role,), None, role, [], self._types,
                      names, self._draftChoices.get(role))
            self._SetPreview(row)
            self._drafting.append(row)
        if not isinstance(view, DB.ViewDrafting):
            self.viewName.Text = "Activate a drafting view to place symbols."
            self._Filter()
            return
        self._view = view.UniqueId
        self.viewName.Text = u"{}   /   {}".format(doc.Title, view.Name)
        placements = IndexView(doc, view.Id, True)[1]
        equipment = GetEquipment(doc)
        phases = {phase.Id.Value: phase.Name for phase in doc.Phases}
        for key, item in equipment.items():
            modelKey = GetTypeKey(item.Symbol)
            group, roles = FAMILIES[modelKey[0]]
            lines = GetLabel(item, warnings).split(u"\r")
            subtitle = u"   ·   ".join(lines[1:]) or modelKey[0]
            description = u"{}   ·   ID {}".format(modelKey[1], key)
            self._equipment.append(Row(group, lines[0], subtitle, description, roles, modelKey,
                                       item.UniqueId, placements.get(key, []), self._types,
                                       phaseType=GetEquipmentPhase(item, phases)))
        self._equipment.sort(key=lambda row: (row.Group, row.Title.lower(), row.Description))
        for row in self._equipment:
            self._SetPreview(row)
        self._Filter(keepOffset=oldView == self._view)
        stale = [str(key) for key in placements if key not in equipment]
        if stale:
            warnings.append(u"Missing or unmapped equipment IDs: " + u", ".join(stale))
        return warnings if self.tabs.SelectedIndex == 0 else []

    def _Choice(self, row, role):
        """Keep an explicit override local to one instance, phase and switchboard role."""
        if not row.ModelKey:
            return row.DraftType
        choices = self._types.get(role, {})
        key = (row.Identity, role)
        if key in self._saved:
            phase, name = self._saved[key]
            if phase == row.PhaseType and name in choices:
                return name
            del self._saved[key]
        return EquipmentType(choices, row.PhaseType)

    def _MissingTypes(self, row):
        """Flag phase variants that need a deliberate substitute before placement."""
        return [role for role in row.Roles if self._types.get(role) and self._Choice(row, role) is None]

    def _SetPreview(self, row):
        role = row.Roles[0]
        name = self._Choice(row, role)
        uid = self._types.get(role, {}).get(name)
        row.Preview = self._images.get((uid, role, name))
        row.OnPropertyChanged("Preview")

    def _ChangeTab(self, sender, args):
        """Do not let a search on the equipment tab hide drafting types."""
        if self.search.Text:
            self.search.Clear()
        else:
            self._Filter()

    def _Scroller(self):
        """Find the list's own viewer after WPF has applied its theme template."""
        if self._scroll is None:
            pending = [self.rows]
            while pending:
                node = pending.pop()
                if isinstance(node, ScrollViewer):
                    self._scroll = node
                    break
                pending.extend(VisualTreeHelper.GetChild(node, i)
                               for i in range(VisualTreeHelper.GetChildrenCount(node)))
        return self._scroll

    def _Wheel(self, sender, args):
        """Accumulate wheel deltas in pixels, respecting the Windows scroll setting."""
        viewer = self._Scroller()
        lines = SystemParameters.WheelScrollLines
        if not viewer or lines <= 0 or not SystemParameters.ClientAreaAnimation:
            return
        start = self._target if self._wheel.IsEnabled else viewer.VerticalOffset
        delta = args.Delta * lines * 16.0 / 120.0
        self._target = min(viewer.ScrollableHeight, max(0.0, start - delta))
        args.Handled = True
        self._wheel.Start()

    def _ScrollStep(self, sender, args):
        """Ease to the clamped target and stop ticking when the viewport settles."""
        viewer = self._scroll
        target = min(self._target, viewer.ScrollableHeight)
        remaining = target - viewer.VerticalOffset
        if abs(remaining) <= 1.5:
            self._wheel.Stop()
            viewer.ScrollToVerticalOffset(target)
        else:
            viewer.ScrollToVerticalOffset(viewer.VerticalOffset + remaining * 0.4)

    def _RowClick(self, sender, args):
        """Handle only heading and type buttons, leaving scroll bars and placement alone."""
        button = args.OriginalSource
        if not isinstance(button, Button):
            return
        option = button.DataContext
        if isinstance(option, Heading):
            self._collapsed.symmetric_difference_update([option.Group])
            self._Filter(keepOffset=True)
        elif isinstance(option, TypeOption):
            container = ItemsControl.ContainerFromElement(self.rows, button)
            if not container:
                return
            row = container.Content
            self.rows.SelectedItem = row
            self._draftChoices[row.Group] = row.DraftType = option.Name
            for choice in row.Options:
                choice.Chosen = choice.Name == option.Name
                choice.OnPropertyChanged("Chosen")
            self._SetPreview(row)
        else:
            return
        args.Handled = True

    def _Filter(self, sender=None, args=None, keepOffset=False):
        """Search the snapshot locally and keep the selected identity when possible."""
        self._wheel.Stop()
        old = self.rows.SelectedItem
        viewer = self._Scroller()
        offset = viewer.VerticalOffset if keepOffset and viewer else 0
        drafting = self.tabs.SelectedIndex == 1
        self.unplaced.Visibility = Visibility.Collapsed if drafting else Visibility.Visible
        self.findButton.Visibility = self.unplaced.Visibility
        source = self._drafting if drafting else self._equipment
        terms = self.search.Text.lower().split()
        matches = [row for row in source if (drafting or not self.unplaced.IsChecked or not row.Placements)
                   and all(term in row.Search for term in terms)]
        visible = []
        if drafting:
            visible = matches
        else:
            for group, entries in groupby(matches, lambda entry: entry.Group):
                items = list(entries)
                collapsed = group in self._collapsed
                visible.append(Heading(group, len(items), collapsed))
                if not collapsed:
                    visible.extend(items)
        selected = None
        if isinstance(old, Row):
            selected = next((row for row in visible if isinstance(row, Row)
                             and row.Identity == old.Identity), None)
        self.rows.ItemsSource = visible
        self.rows.SelectedItem = selected
        if viewer:
            viewer.ScrollToVerticalOffset(offset)
        self.emptyText.Text = "" if visible else (
            self.viewName.Text if not self._view and not drafting else
            "No matching results." if source else
            "No FFE_SLD_ families loaded." if drafting else
            "No mapped equipment in this project.")
        if drafting:
            self.summary.Text = u"{} of {} drafting families".format(len(matches), len(source))
        else:
            count = sum(GetStatus(row.Placements) == "Placed" for row in source)
            self.summary.Text = u"{} of {} equipment placed   ·   {} shown".format(
                count, len(source), len(matches))
        self._Select()

    def _Select(self, sender=None, args=None):
        """Equipment choices remain in the footer. Drafting types are inline."""
        row = self.rows.SelectedItem
        if isinstance(row, Heading):
            row = None
        self.choices.Children.Clear()
        self._UpdatePlacement(row)
        self.findButton.IsEnabled = bool(row and row.Placements)
        self.placeButton.Content = "Place another" if row and row.Placements else "Place"
        if not row or not self._view:
            return
        if row.ModelKey:
            for role in row.Roles:
                options = self._types.get(role)
                if options:
                    self.choices.Children.Add(TextBlock(Text=role, FontSize=11,
                                                       Margin=Thickness(0, 3, 0, 2)))
                    picker = ComboBox(ItemsSource=DraftTypes(options), Tag=role,
                                      IsEnabled=len(options) > 1 or self._Choice(row, role) is None)
                    picker.SelectedItem = self._Choice(row, role)
                    picker.SelectionChanged += self._TypeChanged
                    self.choices.Children.Add(picker)

    def _UpdatePlacement(self, row):
        """Update readiness without rebuilding a picker while the user changes it."""
        missing = self._MissingTypes(row) if row else []
        self.placeButton.IsEnabled = bool(self._view and row and not row.Errors and not missing)
        if not row or not self._view:
            self._Message(_HINT if self._view else self.viewName.Text)
            return
        issues = row.Errors + row.Issues
        for role in missing:
            issues.append(u"{} has no {} type. Choose a type to place.".format(role, row.PhaseType))
        self._Message(u"\n".join(issues) if issues else _HINT, bool(issues))

    def _TypeChanged(self, sender, args):
        row = self.rows.SelectedItem
        if isinstance(row, Row) and row.ModelKey and sender.SelectedItem:
            self._saved[row.Identity, sender.Tag] = (row.PhaseType, sender.SelectedItem)
            self._SetPreview(row)
            self._UpdatePlacement(row)

    def _Action(self, verb, row):
        """Capture the document, view and chosen symbol IDs before yielding to Revit."""
        choices = [(role, self._Choice(row, role)) for role in row.Roles]
        types = [(role, name, self._types.get(role, {}).get(name)) for role, name in choices]
        return verb, self._doc, self._view, row, types

    def _Place(self, sender, args):
        row = self.rows.SelectedItem
        if isinstance(row, Row) and self.placeButton.IsEnabled:
            self._Queue(self._Action("place", row))

    def _Locate(self, sender, args):
        row = self.rows.SelectedItem
        if isinstance(row, Row) and row.Placements:
            self._Queue(self._Action("locate", row))

    def _Press(self, sender, args):
        """Ignore scrollbars, blank space and clicks outside data rows."""
        self._wheel.Stop()
        self._drag = None
        if isinstance(getattr(args.OriginalSource, "DataContext", None), (Heading, TypeOption)):
            return
        container = ItemsControl.ContainerFromElement(self.rows, args.OriginalSource)
        if not container:
            return
        row = container.Content
        if not isinstance(row, Row):
            return
        self.rows.SelectedItem = row
        if not self.placeButton.IsEnabled or self.Pending or self._busy:
            return
        if args.ClickCount == 2:
            args.Handled = True
            self._Place(sender, args)
        else:
            self._drag = args.GetPosition(self.rows), row

    def _Release(self, sender, args):
        self._drag = None

    def _Drag(self, sender, args):
        """Wait for the Windows drag threshold before handing the gesture to Revit."""
        if not self._drag or args.LeftButton != MouseButtonState.Pressed:
            return
        start, row = self._drag
        point = args.GetPosition(self.rows)
        if (abs(point.X - start.X) < SystemParameters.MinimumHorizontalDragDistance
                and abs(point.Y - start.Y) < SystemParameters.MinimumVerticalDragDistance):
            return
        self._drag = None
        args.Handled = True
        self.rows.ReleaseMouseCapture()
        try:
            UI.UIApplication.DoDragDrop("FFE SLD", Drop(self, self._Action("place", row)))
        except Exception as error:
            self._Message(u"Drag failed. Try double-clicking. {}".format(error), True)

    def _Execute(self, uidoc, action):
        """Recheck associations and input choices immediately before editing."""
        verb, doc, viewUid, row, choices = action
        if (not uidoc or not doc.IsValidObject or uidoc.Document != doc
                or uidoc.ActiveView.UniqueId != viewUid):
            raise ValueError("Project or view changed. Refresh and try again.")
        view = uidoc.ActiveView
        equipment, placements = None, []
        if row.ModelKey:
            equipment = doc.GetElement(row.Identity)
            if not equipment or GetTypeKey(equipment.Symbol) != row.ModelKey:
                raise ValueError("Equipment changed. Refresh and try again.")
            if verb == "place":
                phases = {phase.Id.Value: phase.Name for phase in doc.Phases}
                if GetEquipmentPhase(equipment, phases) != row.PhaseType:
                    self._Reload(uidoc)
                    raise ValueError("Equipment phase changed. Review the updated type and place again.")
            placements = IndexView(doc, view.Id, True)[1].get(equipment.Id.Value, [])
        if verb == "locate":
            ids = List[DB.ElementId]()
            for group, issue in placements:
                for elementId in group:
                    ids.Add(elementId)
            if not ids.Count:
                raise ValueError("Placement no longer exists. Refresh and try again.")
            uidoc.Selection.SetElementIds(ids)
            uidoc.ShowElements(ids)
            return u"Selected {} linked details.".format(ids.Count), []
        if doc.IsReadOnly or doc.IsModifiable:
            raise ValueError("Finish the active edit or open an editable project.")
        symbols = []
        for role, name, uid in choices:
            symbol = doc.GetElement(uid)
            if not symbol or GetTypeKey(symbol) != (role, name):
                raise ValueError(u"{} changed. Refresh and try again.".format(role))
            symbols.append(symbol)
        if placements:
            answer = UI.TaskDialog.Show("SLD Browser",
                u"{} already has details in this view. Place another set?".format(row.Title),
                UI.TaskDialogCommonButtons.Yes | UI.TaskDialogCommonButtons.No,
                UI.TaskDialogResult.No)
            if answer != UI.TaskDialogResult.Yes:
                return "Placement cancelled.", []
        point = uidoc.Selection.PickPoint(u"Place {}  |  Esc to cancel".format(row.Title))
        warnings = []
        placed = Place(doc, view, equipment, symbols, point, warnings)
        return u"Placed {} detail(s) for {}.".format(len(placed), row.Title), warnings

    def Run(self, uidoc, action):
        """Contain exceptions at the Revit callback boundary and report field omissions."""
        if self._busy or self.ClosedFlag:
            return
        self._busy = True
        try:
            message, warnings = "", []
            if action[0] != "refresh":
                message, warnings = self._Execute(uidoc, action)
            if action[0] != "locate":
                warnings.extend(self._Reload(uidoc) or [])
            if message or warnings:
                self._Message(u"\n".join(([message] if message else []) + warnings), bool(warnings))
        except OperationCanceledException:
            self._Message("Placement cancelled.")
        except Exception as error:
            self._Message(u"{}".format(error), True)
        finally:
            self._busy = False


def RunCommand(app):
    """Reuse an open browser when the ribbon command is invoked again."""
    windows = Application.Current.Windows if Application.Current else _WINDOWS
    for window in windows:
        if window.Tag == "FFE.SLD.Browser" and window.IsVisible:
            window.Activate()
            window.Run(app.ActiveUIDocument, ("refresh",))
            return
    window = Browser()
    window.Tag = "FFE.SLD.Browser"
    window.Attach(app)
    window.Show()


if __name__ == "__main__":
    RunCommand(__revit__)
