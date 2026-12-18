# -*- coding: utf-8 -*-
"""Place and refresh FFE electrical details without editing model equipment.

Revit 2025/2026: native 64-bit IDs, view-based symbols and Extensible Storage.
Keep browser placements separate from the legacy symbol/text-note schema.
Required IDs and switchboard members commit together. Unavailable optional
labels keep their current values and are reported by the caller.
"""
from collections import defaultdict, namedtuple

from System import Guid, String
from System.Collections.Generic import List
from Autodesk.Revit import DB
from Autodesk.Revit.DB import BuiltInParameter as BIP, StorageType
from Autodesk.Revit.DB.Electrical import DistributionSysType, ElectricalPhase
from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Entity, Schema, SchemaBuilder
from Autodesk.Revit.Exceptions import OperationCanceledException, RegenerationFailedException

from ffe_electrical_equipment import Edit, GetLink, GetTypeKey, MODEL_ID, SetDetailIds
from ffe_sld_rules import (
    CheckRoles, FAMILIES, GetVoltage, GetWireType, INFO, LABELS, PREFIX,
)

_SOURCES = {
    "Panel Name": BIP.RBS_ELEC_PANEL_NAME,
    "Distribution System": BIP.RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM,
    "Mains": BIP.RBS_ELEC_MAINS,
    "MCB Rating": BIP.RBS_ELEC_PANEL_MCB_RATING_PARAM,
    "Mains Type": BIP.RBS_ELEC_PANEL_MAINSTYPE_PARAM,
    "Short Circuit Rating Comments": BIP.RBS_ELEC_SHORT_CIRCUIT_RATING,
    "Secondary Distribution System": BIP.RBS_FAMILY_CONTENT_SECONDARY_DISTRIBSYS,
}


def IsEquipment(item):
    """Accept exact host model families, including devices outside Electrical Equipment."""
    return (isinstance(item, DB.FamilyInstance) and item.Category is not None
            and item.Category.CategoryType == DB.CategoryType.Model
            and item.Symbol.Family.Name in FAMILIES)


def GetEquipment(doc):
    """Filter by matching family symbols natively before reading individual instances."""
    filters = List[DB.ElementFilter]()
    for symbol in DB.FilteredElementCollector(doc).OfClass(DB.FamilySymbol):
        if symbol.FamilyName in FAMILIES and symbol.Category is not None:
            if symbol.Category.CategoryType == DB.CategoryType.Model:
                filters.Add(DB.FamilyInstanceFilter(doc, symbol.Id))
    if not filters.Count:
        return {}
    instances = (DB.FilteredElementCollector(doc).OfClass(DB.FamilyInstance)
                 .WherePasses(DB.LogicalOrFilter(filters)))
    return {item.Id.Value: item for item in instances if IsEquipment(item)}


def GetSymbols(doc):
    """List every loaded SLD type, including types that cannot use point placement."""
    result = defaultdict(dict)
    symbols = (DB.FilteredElementCollector(doc).OfCategory(DB.BuiltInCategory.OST_DetailComponents)
               .OfClass(DB.FamilySymbol))
    for symbol in symbols:
        family, name = GetTypeKey(symbol)
        if family.startswith(PREFIX):
            result[family][name] = symbol
    return dict(result)


def _Source(equipment, name):
    """Prefer built-in IDs. Resolve custom parameters on the instance before its type."""
    for owner in (equipment, equipment.Symbol):
        if name in _SOURCES:
            field = owner.get_Parameter(_SOURCES[name])
            if field and field.HasValue:
                return field
        matches = owner.GetParameters(name)
        if len(matches) > 1:
            raise ValueError(u"ambiguous model field {}".format(name))
        if matches and matches[0].HasValue:
            return matches[0]
    raise ValueError(u"missing model value {}".format(name))


def GetSystemVoltage(system, text):
    """Use Revit's volt values when a system is named low/high or has no voltage label."""
    label = GetVoltage(text)
    if not isinstance(system, DistributionSysType):
        return label
    if label and "/" not in label:
        return label
    line, ground = system.VoltageLineToLine, system.VoltageLineToGround
    # ActualValue is in volts. Remove floating point noise from values like 479.99999999999994.
    values = [u"{:.9g}".format(v.ActualValue) for v in (line, ground) if v and v.ActualValue > 0]
    if len(values) == 2 and values[0] != values[1]:
        return u"/".join(values) + u"V"
    return label or (values[0] + u"V" if values else u"")


def _LabelText(doc, field, target):
    """Respect project units and reference names, with special distribution labels."""
    reference = None
    if field.StorageType == StorageType.String:
        value = field.AsString()
    elif field.StorageType == StorageType.ElementId:
        reference = doc.GetElement(field.AsElementId())
        value = DB.Element.Name.GetValue(reference) if reference else field.AsValueString()
    else:
        value = field.AsValueString()
        if not value and field.StorageType == StorageType.Integer:
            value = str(field.AsInteger())
    value = (value or u"").strip()
    if target in ("VOLTAGE", "SECONDARY_VOLTAGE"):
        value = GetSystemVoltage(reference, value)
    elif target == "WIRE_TYPE":
        phases, wires = None, None
        if isinstance(reference, DistributionSysType):
            phases = {ElectricalPhase.ThreePhase: 3, ElectricalPhase.SinglePhase: 1}.get(
                reference.ElectricalPhase)
            wires = reference.NumWires
        value = GetWireType(value, phases, wires)
    if not value:
        raise ValueError("empty or unrecognized model value")
    return value


def _WriteLabel(doc, source, destination, name):
    """Write numeric fields only when the source and destination specs agree."""
    if destination.IsReadOnly:
        raise ValueError("read-only detail parameter")
    storage = destination.StorageType
    if storage == StorageType.String:
        value = _LabelText(doc, source, name)
        if destination.AsString() == value:
            return
    elif (storage in (StorageType.Double, StorageType.Integer)
          and source.StorageType == storage
          and source.Definition.GetDataType() == destination.Definition.GetDataType()
          and name not in ("VOLTAGE", "SECONDARY_VOLTAGE", "WIRE_TYPE")):
        value = source.AsDouble() if storage == StorageType.Double else source.AsInteger()
    else:
        raise ValueError("incompatible parameter types or units")
    if not destination.Set(value):
        raise ValueError("Revit rejected the label")


def ApplyLabels(equipment, detail, role, warnings):
    """Apply only declared instance labels. Missing fields do not erase earlier values."""
    for target, name in LABELS.get(role, ()):
        try:
            fields = detail.GetParameters(target)
            if len(fields) != 1:
                raise ValueError("missing or ambiguous detail parameter")
            _WriteLabel(equipment.Document, _Source(equipment, name), fields[0], target)
        except (OperationCanceledException, RegenerationFailedException):
            raise
        except Exception as error:
            warnings.append(u"Equipment {} / {}.{} from {} - {}".format(
                equipment.Id.Value, role, target, name, error))


# A placement UUID joins switchboard members. Owner identifies copied details
# even if Revit has remapped the element references during copy/paste.
_SCHEMA_ID = Guid("08c79508-3e31-4374-a5ee-6b50f4e7e46b")
Marker = namedtuple("Marker", "Placement Role Kind Owner Equipment")


def _Schema():
    """Create version 1 once, independently of the original note schema."""
    schema = Schema.Lookup(_SCHEMA_ID)
    if schema is None:
        builder = SchemaBuilder(_SCHEMA_ID)
        builder.SetSchemaName("FFESingleLinePlacementV1")
        builder.SetReadAccessLevel(AccessLevel.Public)
        builder.SetWriteAccessLevel(AccessLevel.Public)
        for name in Marker._fields:
            builder.AddSimpleField(name, DB.ElementId if name == "Equipment" else String)
        schema = builder.Finish()
    return schema


def GetMarker(item):
    """Return None only for details outside the browser workflow."""
    schema = Schema.Lookup(_SCHEMA_ID)
    if schema is None:
        return None
    entity = item.GetEntity(schema)
    if not entity.IsValid():
        return None
    return Marker(*(entity.Get[DB.ElementId if name == 'Equipment' else String](schema.GetField(name))
                    for name in Marker._fields))


def _Stamp(item, equipment, role, token):
    """Persist separate markers for drafting-only and model-linked symbols."""
    schema = _Schema()
    marker = Marker(token, role, "Equipment" if equipment else "Drafting", item.UniqueId,
                    equipment.Id if equipment else DB.ElementId.InvalidElementId)
    entity = Entity(schema)
    for name, value in zip(Marker._fields, marker):
        field = schema.GetField(name)
        entity.Set[DB.ElementId if name == 'Equipment' else String](field, value)
    item.SetEntity(entity)


def _ReadId(detail, name):
    """Read the Text, Integer or ElementId representations used by legacy projects."""
    params = detail.GetParameters(name)
    if len(params) != 1 or not params[0].HasValue:
        return None
    field = params[0]
    if field.StorageType == StorageType.ElementId:
        return field.AsElementId().Value
    if field.StorageType == StorageType.Integer:
        return field.AsInteger()
    if field.StorageType == StorageType.String:
        value = (field.AsString() or u"").strip()
        if value.isdigit():
            return int(value)
    return None


def CheckPlacement(doc, members):
    """Validate the whole placement before updating any of its members."""
    marker = members[0][1]
    equipment = doc.GetElement(marker.Equipment)
    if not IsEquipment(equipment):
        raise ValueError("Source equipment missing or no longer mapped")
    expected = FAMILIES[equipment.Symbol.Family.Name][1]
    CheckRoles(expected, [tag.Role for item, tag in members])
    for item, tag in members:
        if (tag.Kind != "Equipment" or tag.Equipment != equipment.Id
                or item.UniqueId != tag.Owner or item.Symbol.Family.Name != tag.Role
                or _ReadId(item, "ElementId") != item.Id.Value
                or _ReadId(item, MODEL_ID) != equipment.Id.Value):
            raise ValueError(u"Copied detail or conflicting IDs on {}".format(item.Id.Value))
    return equipment


def ViewDetails(doc, viewId):
    """Scan one owner view, including hidden details, once per refresh or sync."""
    return (DB.FilteredElementCollector(doc).OwnedByView(viewId)
            .OfCategory(DB.BuiltInCategory.OST_DetailComponents).OfClass(DB.FamilyInstance))


def IndexView(doc, viewId, includeLegacy=False):
    """Group browser symbols by placement and index previous batch-generated symbols."""
    groups, placements = defaultdict(list), defaultdict(list)
    for item in ViewDetails(doc, viewId):
        marker = GetMarker(item)
        if marker:
            if marker.Kind != "Drafting":
                groups[marker.Placement].append((item, marker))
        elif includeLegacy:
            modelId = _ReadId(item, MODEL_ID)
            link = GetLink(item)
            if link or (modelId and modelId > 0):
                problem = ""
                if link:
                    if modelId is not None and modelId != link[1].Value:
                        problem = "Conflicting model IDs"
                    modelId = link[1].Value
                if _ReadId(item, "ElementId") not in (None, item.Id.Value):
                    problem = "Copied detail or conflicting ID"
                placements[modelId].append(([item.Id], problem))
    if includeLegacy:
        for members in groups.values():
            problem = ""
            try:
                CheckPlacement(doc, members)
            except ValueError as error:
                problem = u"{}".format(error)
            key = members[0][1].Equipment.Value
            placements[key].append(([item.Id for item, tag in members], problem))
    return groups, placements


def SyncPlacement(doc, members, warnings):
    """Refresh a browser placement as one unit, retaining both drawing positions."""
    equipment = CheckPlacement(doc, members)
    for item, tag in members:
        ApplyLabels(equipment, item, tag.Role, warnings)


def Place(doc, view, equipment, symbols, point, warnings):
    """Place exactly one equipment set or one drafting symbol as a single undo."""
    roles = tuple(symbol.Family.Name for symbol in symbols)
    if not isinstance(view, DB.ViewDrafting) or view.IsTemplate:
        raise ValueError("Activate a drafting view first.")
    if equipment is not None:
        if not IsEquipment(equipment) or roles != FAMILIES[equipment.Symbol.Family.Name][1]:
            raise ValueError("Equipment mapping changed. Refresh and try again.")
    elif len(roles) != 1 or not roles[0].startswith(PREFIX):
        raise ValueError("Invalid drafting symbol")
    token = Guid.NewGuid().ToString("N")
    placed = []
    with Edit(DB.Transaction(doc, "Place electrical single-line details")):
        for role, symbol in zip(roles, symbols):
            if (symbol.Family.FamilyPlacementType != DB.FamilyPlacementType.ViewBased
                    or symbol.Category.Id.Value != int(DB.BuiltInCategory.OST_DetailComponents)):
                raise ValueError("Only point-based Detail Items are supported")
            if not symbol.IsActive:
                symbol.Activate()
            item = doc.Create.NewFamilyInstance(point, symbol, view)
            if equipment:
                failures = []
                SetDetailIds(item, equipment.Id.Value, failures)
                if failures:
                    raise ValueError(u"\n".join(failures))
                ApplyLabels(equipment, item, role, warnings)
            _Stamp(item, equipment, role, token)
            placed.append(item)
            if equipment is not None and role == INFO:
                # Align bounding boxes even when family origins differ. The gap
                # is 1/8 inch on paper, matching the batch command's spacing.
                doc.Regenerate()
                board = placed[0].get_BoundingBox(view)
                info = item.get_BoundingBox(view)
                if not board or not info:
                    raise ValueError("Unable to measure the switchboard symbols")
                delta = DB.XYZ(board.Max.X + view.Scale / 96.0 - info.Min.X,
                               board.Max.Y - info.Max.Y, 0)
                DB.ElementTransformUtils.MoveElement(doc, item.Id, delta)
    return placed
