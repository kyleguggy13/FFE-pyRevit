# -*- coding: utf-8 -*-
"""Share equipment labels, IDs and note links between placement and sync.

Revit 2025/2026: use 64-bit ElementIds and native Extensible Storage.
Keep reciprocal references so a copied symbol cannot edit the original note.
"""
from contextlib import contextmanager

from System import Guid
from Autodesk.Revit.DB import (
    BuiltInParameter, Element, ElementId, FilteredElementCollector, StorageType,
    TextNoteType, TransactionStatus, ViewFamily,
)
from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Entity, Schema, SchemaBuilder
from Autodesk.Revit.Exceptions import OperationCanceledException, RegenerationFailedException

MODEL_ID = u"ElementId_Associated Model Element"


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
    """Build the editable equipment note from available model values."""
    def Read(parameterId):
        """A failed optional field must not remove equipment from the drawing."""
        try:
            return GetParameterText(item, parameterId)
        except Exception as error:
            warnings.append(u"Equipment {} omitted {} - {}".format(
                item.Id.Value, parameterId, error))
            return u""

    name = (Read(BuiltInParameter.RBS_ELEC_PANEL_NAME)
            or Read(BuiltInParameter.ALL_MODEL_MARK)
            or Read(BuiltInParameter.ALL_MODEL_TYPE_MARK)
            or GetTypeKey(item.Symbol)[1])
    system = Read(BuiltInParameter.RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM)
    mains = Read(BuiltInParameter.RBS_ELEC_MAINS)
    return u"\r".join(value for value in (name, system, mains) if value)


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


def SetDetailIds(item, modelId, warnings):
    """Write the two instance IDs independently, preserving usable symbols on failure."""
    for name, value in ((u"ElementId", item.Id.Value),
                        (MODEL_ID, modelId)):
        try:
            matches = item.GetParameters(name)
            if not matches:
                raise ValueError("missing instance parameter")
            if len(matches) != 1:
                raise ValueError("multiple instance parameters with this name")
            parameter = matches[0]
            if parameter.IsReadOnly:
                raise ValueError("read-only parameter")
            if parameter.StorageType == StorageType.String:
                success = parameter.Set(u"{}".format(value))
            elif parameter.StorageType == StorageType.ElementId:
                success = parameter.Set(ElementId(value))
            elif parameter.StorageType == StorageType.Integer and 0 <= value <= 2147483647:
                success = parameter.Set(int(value))
            else:
                raise ValueError("use a Text parameter to store this ID")
            if not success:
                raise ValueError("Revit rejected the value")
        except (RegenerationFailedException, OperationCanceledException):
            raise
        except Exception as error:
            warnings.append(u"Detail {} (equipment {}) - could not set {} - {}".format(
                item.Id.Value, modelId, name, error))


def GetLinkSchema():
    """Define a private field layout shared by the two buttons."""
    guid = Guid("e66892cc-5af3-49d1-b47d-8adc8f2f29c6")
    schema = Schema.Lookup(guid)
    if schema is None:
        builder = SchemaBuilder(guid)
        builder.SetSchemaName("FFEEquipmentAnnotation")
        builder.SetReadAccessLevel(AccessLevel.Public)
        builder.SetWriteAccessLevel(AccessLevel.Public)
        builder.AddSimpleField("Partner", ElementId)
        builder.AddSimpleField("Equipment", ElementId)
        schema = builder.Finish()
    return schema


def GetLink(element):
    """Return the partner and equipment IDs, or None for pre-sync drawings."""
    schema = GetLinkSchema()
    entity = element.GetEntity(schema)
    if not entity.IsValid():
        return None
    return (entity.Get[ElementId](schema.GetField("Partner")),
            entity.Get[ElementId](schema.GetField("Equipment")))


def LinkNote(item, note, modelId):
    """Record both directions within the transaction that creates the pair."""
    schema = GetLinkSchema()
    for owner, partner in ((item, note), (note, item)):
        entity = Entity(schema)
        entity.Set[ElementId](schema.GetField("Partner"), partner.Id)
        entity.Set[ElementId](schema.GetField("Equipment"), ElementId(modelId))
        owner.SetEntity(entity)
