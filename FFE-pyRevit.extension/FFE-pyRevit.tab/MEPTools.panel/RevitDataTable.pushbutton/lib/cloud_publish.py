# -*- coding: utf-8 -*-
"""Purpose: sync full Revit Space parameter snapshots with Loadwise API v3.
Behaviors: local preview, explicit sync, repeat-safe requests, project binding,
the connected-model check and disconnecting a model from its project.
Revit API: 2025/2026; storage and ReadModelIdentity run only in an ExternalEvent API context.
Design: HTTP accepts plain dictionaries on a worker; preview never writes cloud
or model data. The retired v2 model UUID is never treated as a project UUID.
A Loadwise project takes Spaces from one model at a time, because a complete sync
marks every Space the other model sent as missing. The model ID comes from where the
model lives (cloud GUID, central path or file path), so a copy saved elsewhere is a
different model even though it carries the original's saved project connection.
"""
import hashlib
import ntpath
import uuid

from revit_spaces import ChunkSpaces, SpacesSnapshot, _catalog
from saved_tables import RevitTableStore

CLOUD_PROJECT_SCHEMA_GUID = "711c7777-907c-4c60-9ea7-35e7567465de"
# Fixed namespace: the same model path gives the same model ID on every workstation.
MODEL_PATH_NAMESPACE = uuid.UUID("5f0c2a8e-3b7d-4c41-9a2e-6d1f0b8c7e45")


# region Model identity
def ModelIdFromPath(path):
    """Build a stable name-based UUID from a model path; case and slash style are ignored (Windows paths)."""
    key = u"{0}".format(path).strip().replace(u"/", u"\\").lower()
    digest = hashlib.sha1(MODEL_PATH_NAMESPACE.bytes + key.encode("utf-8")).digest()
    return str(uuid.UUID(bytes=digest[:16], version=5))


def ReadModelIdentity(document, db):
    """Return {modelId, modelName, source} for the open model, or None when it has never been saved.

    Cloud models use the cloud model GUID. Workshared models use the central model path, which
    every user's local copy shares. Other models use their file path. Save As therefore makes a
    new model ID, and moving a file to another folder does too (the user can then replace it).
    """
    title = u"{0}".format(document.Title or u"").strip()
    try:
        inCloud = bool(document.IsModelInCloud)
    except AttributeError:
        inCloud = False
    if inCloud:
        try:
            modelId = str(uuid.UUID(str(document.GetCloudModelPath().GetModelGUID())))
        except Exception:
            raise ValueError("Revit could not read this cloud model's ID. Check the cloud connection, then collect Spaces again.")
        return {"modelId": modelId, "modelName": title[:200], "source": "cloud"}
    path, source = None, "file"
    if document.IsWorkshared:
        central = document.GetWorksharingCentralModelPath()
        if central is not None:
            path = db.ModelPathUtils.ConvertModelPathToUserVisiblePath(central)
            source = "central"
    if not path:
        path, source = document.PathName, "file"
    if not path:
        return None
    # The file name, not Title: a local copy's Title carries the user name, and Title may include ".rvt".
    name = ntpath.splitext(ntpath.basename(path.rstrip(u"\\/")))[0] or title
    return {"modelId": ModelIdFromPath(path), "modelName": name[:200], "source": source}
# endregion


def LoadCatalog(client, linkedProjectId=None, preferredProjectId=None, formaContext=None):
    """List v3 projects without the retired model registry or cursor protocol."""
    if formaContext is not None:
        if not formaContext.get("available"):
            raise ValueError("The Autodesk Forma project could not be read. Reopen HVAC Data before syncing.")
        found = client.find_forma_project({"formaProjectId": formaContext["formaProjectId"]})["project"]
        if found is None:
            raise ValueError("Start this Autodesk Forma project in Loadwise, then reopen HVAC Data.")
        actualId = found["projectId"]
        if preferredProjectId and preferredProjectId != actualId:
            raise ValueError("The Autodesk Forma project connection changed. Reopen HVAC Data.")
        preferredProjectId = actualId
    if linkedProjectId and preferredProjectId and linkedProjectId != preferredProjectId:
        raise ValueError("This model is connected to a different Loadwise project than Autodesk Forma. "
                         "If it was copied from another job, use Disconnect model, then reopen HVAC Data.")
    projects = [{"id": item["projectId"], "name": item["name"]}
                for item in client.list_projects()["items"]]
    projectId = preferredProjectId or linkedProjectId
    if projectId and not any(item["id"] == projectId for item in projects):
        raise ValueError("The connected Loadwise project is unavailable. Check the project in Loadwise.")
    return {"projects": projects, "projectId": projectId}


def SelectSyncRows(snapshot, groupIds=None):
    """Resolve the host-owned scope before extracting every selected Space parameter."""
    rows = snapshot["rows"]
    warnings = list(snapshot["issues"])
    scope = {"allSpaces": groupIds is None, "groups": [], "excludedCount": 0, "unavailableCount": 0}
    if groupIds is not None:
        if not groupIds:
            raise ValueError("Choose at least one Space group to sync.")
        groups = snapshot.get("spaceGroups", [])
        chosen = []
        for groupId in sorted(set(groupIds)):
            matches = [group for group in groups if group["id"] == groupId]
            if len(matches) != 1:
                raise ValueError("A selected Space group is missing or ambiguous. Refresh and select groups again.")
            chosen.append(matches[0])
        members = set(member for group in chosen for member in group["members"])
        available = set(row["uniqueId"] for row in rows)
        scope["groups"] = [{"id": group["id"], "name": group["name"]} for group in chosen]
        scope["unavailableCount"] = len(members - available)
        selectedRows = [row for row in rows if row["uniqueId"] in members]
        scope["excludedCount"] = len(rows) - len(selectedRows)
        rows = selectedRows
        if not rows:
            raise ValueError("The selected Space groups contain no available Spaces. Refresh and edit their membership.")
        if scope["unavailableCount"]:
            warnings.append("{0} group member(s) were not collected; they may have been deleted or unreadable."
                            .format(scope["unavailableCount"]))
    return rows, scope, warnings


def PrepareSync(snapshot, projectId, groupIds=None, parameterData=None, model=None):
    """Freeze a full-parameter preview and deterministic requests for safe retries.

    model is ReadModelIdentity's result; every chunk carries it so Loadwise can refuse another model.
    """
    rows, scope, warnings = SelectSyncRows(snapshot, groupIds)
    data = parameterData or {"spaces": {row["uniqueId"]: row.get("parameters", {}) for row in rows},
                             "catalog": snapshot.get("syncParameterCatalog", []), "issues": [],
                             "skippedCount": 0, "unavailableCount": 0}
    warnings.extend(data["issues"])
    # Outlines ride along when they were read; a Space without one keeps the outline Loadwise already has.
    outlines = data.get("outlines", {})
    enriched = [dict(row, parameters=data["spaces"][row["uniqueId"]],
                     **({"outline": outlines[row["uniqueId"]]} if row["uniqueId"] in outlines else {}))
                for row in rows if row["uniqueId"] in data["spaces"]]
    spaces = SpacesSnapshot(enriched)
    if not spaces:
        raise ValueError("No Spaces with readable parameter collections are available to sync.")
    catalog = _catalog(data["catalog"])
    if len(catalog) > 5000:
        raise ValueError("Loadwise supports at most 5000 parameter definitions per sync.")
    syncId = str(uuid.uuid4())
    projectId = str(uuid.UUID(projectId))
    skipped = snapshot["skippedCount"] + data["skippedCount"]
    # A partial/group scan must never mark other groups or unreadable Spaces missing.
    complete = scope["allSpaces"] and not skipped
    chunks = []
    groups = ChunkSpaces(spaces, 200)
    for index, group in enumerate(groups):
        chunk = {"projectId": projectId, "syncId": syncId, "spaces": group,
                 "final": bool(complete and index == len(groups) - 1)}
        if index == 0:
            chunk["parameters"] = catalog
        if model is not None:
            chunk["modelId"] = model["modelId"]
            chunk["modelName"] = model["modelName"]
        chunks.append(chunk)
    return {"reviewId": str(uuid.uuid4()), "request": {"projectId": projectId, "spaces": spaces},
            "chunks": chunks, "nextChunk": 0, "model": model, "connectedModel": None,
            "modelConflict": False, "unrecordedSpaceCount": 0, "replaceModel": False,
            "totals": {"created": 0, "updated": 0, "unchanged": 0, "newlyMissing": []},
            "parameterCount": sum(len(space["parameters"]) for space in spaces),
            "dimensions": {row["uniqueId"]: {"area": row.get("areaValue"), "ceilingHeight": row.get("heightValue")} for row in enriched},
            "parameterDefinitionCount": len(catalog), "unavailableParameterCount": data["unavailableCount"],
            "skippedCount": skipped, "warnings": warnings, "scope": scope, "complete": bool(complete)}


def PreviewSummary(review):
    """Send the row list without serializing the frozen parameter payload into WebView2."""
    spaces = []
    for space in review["request"]["spaces"]:
        row = {key: space[key] for key in ("uniqueId", "number", "name", "level")}
        row.update(review["dimensions"][space["uniqueId"]])
        row["parameterCount"] = len(space["parameters"])
        spaces.append(row)
    return dict(spaces=spaces, **{key: review.get(key) for key in (
        "reviewId", "scope", "skippedCount", "warnings", "parameterCount", "unavailableParameterCount",
        "model", "connectedModel", "modelConflict", "unrecordedSpaceCount")})


def CheckConnectedModel(client, review):
    """Before anything is sent, compare the project's connected model with this one (off-thread).

    A Loadwise database without the connected-model migration has no get_revit_model RPC
    (PGRST202); the sync then proceeds as before and the server ignores the model fields.
    """
    try:
        result = client.get_revit_model({"projectId": review["request"]["projectId"]})
    except Exception as error:
        if getattr(error, "code", None) == "PGRST202":
            return review
        raise
    connected = result.get("model")
    model = review.get("model")
    review["connectedModel"] = connected
    review["modelConflict"] = bool(connected and model and connected["modelId"] != model["modelId"])
    # Spaces synced before Loadwise recorded models: this model connects without a prompt, so say so.
    review["unrecordedSpaceCount"] = 0 if connected else int((result.get("sync") or {}).get("spaceCount") or 0)
    return review


def SyncReview(client, review):
    """Resume frozen chunks after an uncertain response without changing their sync ID."""
    while review["nextChunk"] < len(review["chunks"]):
        chunk = review["chunks"][review["nextChunk"]]
        if review.get("replaceModel"):
            chunk = dict(chunk, replaceModel=True)
        try:
            result = client.push_revit_spaces(chunk)
        except Exception as error:
            # Loadwise reports these as the bare error code (22023 with the code as the message).
            if str(error) == "MODEL_MISMATCH":
                raise ValueError("Another Revit model was connected to this Loadwise project after you collected Spaces. "
                                 "Collect Spaces again to review the change.")
            if str(error) == "MODEL_ID_REQUIRED":
                raise ValueError("Loadwise needs this model's ID. Save the model, then collect Spaces again.")
            raise
        # Replace once: later chunks come from the model that is now connected.
        review["replaceModel"] = False
        for key in ("created", "updated", "unchanged"):
            review["totals"][key] += result[key]
        review["totals"]["newlyMissing"] = result.get("newlyMissing", [])
        review["nextChunk"] += 1
    return dict(review["totals"], chunks=len(review["chunks"]), parameterCount=review["parameterCount"],
                complete=review["complete"])


def ReleaseModel(client, projectId, model):
    """After the model's own connection is cleared, release the project in Loadwise (off-thread).

    Loadwise releases it only when this model is the connected one, so a copy never releases the original.
    """
    if model is None:
        return {"projectId": projectId, "released": False}
    result = client.disconnect_revit_model({"projectId": projectId, "modelId": model["modelId"]})
    return {"projectId": projectId, "released": bool(result.get("disconnected"))}


class CloudProjectStore(RevitTableStore):
    """Keep the Loadwise project UUID on Project Information independently of bridge keys."""

    def GetSchema(self, create=False):
        """Reading a publish destination never creates model metadata."""
        schema = self.SDK["Schema"].Lookup(self.SDK["Guid"](CLOUD_PROJECT_SCHEMA_GUID))
        if schema is None and create:
            builder = self.SDK["SchemaBuilder"](self.SDK["Guid"](CLOUD_PROJECT_SCHEMA_GUID))
            builder.SetSchemaName("FFEHVACLoadwiseProjectV1")
            builder.SetReadAccessLevel(self.SDK["AccessLevel"].Public)
            builder.SetWriteAccessLevel(self.SDK["AccessLevel"].Public)
            builder.AddSimpleField("ProjectId", self.SDK["String"])
            schema = builder.Finish()
        return schema

    def Read(self):
        """Return an existing project binding, including on a read-only linked model."""
        schema = self.GetSchema()
        if schema is None:
            return None
        entity = self.Document.ProjectInformation.GetEntity(schema)
        if not entity.IsValid():
            return None
        return str(uuid.UUID(str(entity.Get[self.SDK["String"]](schema.GetField("ProjectId")))))

    def Ensure(self, projectId):
        """Persist the chosen identity once; reject checkout races and roll back failures."""
        projectId = str(uuid.UUID(projectId))
        existing = self.Read()
        if existing == projectId:
            return False
        if existing is not None:
            raise ValueError("This model's Loadwise project connection changed. Reopen Sync Spaces before retrying.")
        try:
            self.CheckEditable(self.Document.ProjectInformation)
        except ValueError as error:
            raise ValueError(str(error).replace("saved table", "Loadwise project connection"))
        # Checkout may refresh model metadata; never overwrite another user's binding.
        existing = self.Read()
        if existing is not None:
            if existing == projectId:
                return False
            raise ValueError("This model's Loadwise project connection changed. Reopen Sync Spaces before retrying.")
        transaction = self.DB.Transaction(self.Document, "Connect HVAC Data to Loadwise project")
        try:
            if transaction.Start() != self.DB.TransactionStatus.Started:
                raise ValueError("Revit could not start the Loadwise project connection transaction.")
            schema = self.GetSchema(create=True)
            entity = self.SDK["Entity"](schema)
            entity.Set[self.SDK["String"]](schema.GetField("ProjectId"), projectId)
            self.Document.ProjectInformation.SetEntity(entity)
            if transaction.Commit() != self.DB.TransactionStatus.Committed:
                raise ValueError("Revit did not commit the Loadwise project connection.")
        except Exception:
            if transaction.GetStatus() == self.DB.TransactionStatus.Started:
                transaction.RollBack()
            raise
        finally:
            transaction.Dispose()
        return True

    def Clear(self):
        """Remove this model's saved project connection; False when there was none to remove.

        Clearing is how a copied model (which carries the original's connection) is pointed at its
        own project. Spaces already in Loadwise are not touched here.
        """
        if self.Read() is None:
            return False
        try:
            self.CheckEditable(self.Document.ProjectInformation)
        except ValueError as error:
            raise ValueError(str(error).replace("saved table", "Loadwise project connection"))
        transaction = self.DB.Transaction(self.Document, "Disconnect HVAC Data from Loadwise project")
        try:
            if transaction.Start() != self.DB.TransactionStatus.Started:
                raise ValueError("Revit could not start the Loadwise project disconnection transaction.")
            self.Document.ProjectInformation.DeleteEntity(self.GetSchema())
            if transaction.Commit() != self.DB.TransactionStatus.Committed:
                raise ValueError("Revit did not commit the Loadwise project disconnection.")
        except Exception:
            if transaction.GetStatus() == self.DB.TransactionStatus.Started:
                transaction.RollBack()
            raise
        finally:
            transaction.Dispose()
        return True
