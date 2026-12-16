(function attachKeynoteManager(globalScope) {
  "use strict";

  var UNGROUPED_ID = "__ungrouped__";
  var REMOTE_ENTRY_REFRESH_DELAY_MS = 600;
  var EDIT_CLAIM_HEARTBEAT_MS = 60000;
  var HISTORY_LIMIT = 50;
  var NOTE_KEY_COLUMN_DEFAULT_WIDTH = 120;
  var NOTE_KEY_COLUMN_MIN_WIDTH = 96;
  var NOTE_DESCRIPTION_COLUMN_MIN_WIDTH = 180;
  var NOTE_ACTION_COLUMN_WIDTH = 64;
  var activeRowActionMenu = null;

  var state = {
    payload: null,
    entries: [],
    sourceIssues: [],
    selectedDivisionId: null,
    selectedNoteId: null,
    selectedId: null,
    dirty: false,
    saving: false,
    storageBusy: false,
    pendingStorageMode: null,
    setupMode: null,
    setupDocumentKey: null,
    setupFeedback: null,
    manualSetup: false,
    familySyncing: false,
    pendingFamilySync: null,
    loadGeneration: 0,
    dbReady: false,
    dbInitializing: false,
    dbSnapshot: null,
    baselineEntries: [],
    pendingDbChanges: null,
    remoteEditClaims: {},
    remoteEntrySnapshot: null,
    remoteEntriesPending: false,
    remoteEntriesTimer: null,
    localEditClaimSignature: "",
    localEditClaimHeartbeat: null,
    syncIssues: [],
    operationIssues: [],
    analyticsCollecting: false,
    analyticsRequestedOnOpen: false,
    lastAnalyticsResult: null,
    modelHealth: null,
    modelIssuesOpen: false,
    placedKeynotesOpen: false,
    placedKeynoteFocusKey: "",
    reviewedModelHealthSignature: "",
    safeModeAutoOpenedSignature: "",
    modelIssueScrollTarget: "",
    modelIssueResolutions: {},
    remotePending: false,
    allowNextLoad: false,
    collapsedEntryIds: {},
    sheetVisibleKeynotes: {},
    otherModelKeynotes: {},
    placementMode: "userKeynote",
    placementFilter: "all",
    divisionsCollapsed: false,
    warningSidebarOpen: false,
    nextLocalId: 1,
    undoHistory: [],
    redoHistory: [],
    activeFieldEdit: null,
    historyBaselineSignature: "",
    noteKeyColumnWidth: NOTE_KEY_COLUMN_DEFAULT_WIDTH
  };

  var STATUS_TITLES = {
    setupRequired: "Project Setup",
    ready: "Ready",
    syncing: "Syncing",
    conflict: "Conflict",
    invalidFormat: "Validation Required",
    missingFile: "File Missing",
    unsupported: "Unsupported Keynote Reference",
    error: "Error",
    warning: "Working",
    idle: "<Messages>"
  };

  function hasWebViewBridge() {
    return Boolean(
      globalScope.chrome &&
      globalScope.chrome.webview &&
      typeof globalScope.chrome.webview.postMessage === "function"
    );
  }

  function postWebViewMessage(message) {
    if (!hasWebViewBridge()) {
      setStatus({
        status: "error",
        message: "Open this manager from pyRevit to connect it to Revit."
      });
      return false;
    }

    globalScope.chrome.webview.postMessage(JSON.stringify(message));
    return true;
  }

  function byId(id) {
    return document.getElementById(id);
  }

  function text(value) {
    if (value === null || value === undefined) {
      return "";
    }
    return String(value);
  }

  function trim(value) {
    return text(value).replace(/^\s+|\s+$/g, "");
  }

  function normalizePlacementMode(value) {
    return value === "genericAnnotation" ? "genericAnnotation" : "userKeynote";
  }

  function normalizePlacementFilter(value) {
    return value === "placed" || value === "unused" ? value : "all";
  }

  function setText(target, value) {
    var element = typeof target === "string" ? byId(target) : target;
    if (element) {
      element.textContent = text(value);
    }
  }

  function clearElement(element) {
    if (!element) {
      return;
    }
    while (element.firstChild) {
      element.removeChild(element.firstChild);
    }
  }

  function formatNumber(value) {
    var number = Number(value || 0);
    try {
      return number.toLocaleString();
    } catch (ignore) {
      return String(number);
    }
  }

  function naturalCompareText(first, second) {
    var firstParts = trim(first).toLowerCase().match(/\d+|\D+/g) || [""];
    var secondParts = trim(second).toLowerCase().match(/\d+|\D+/g) || [""];
    var length = Math.max(firstParts.length, secondParts.length);
    var index;
    var firstPart;
    var secondPart;
    var firstNumber;
    var secondNumber;

    for (index = 0; index < length; index += 1) {
      firstPart = firstParts[index] || "";
      secondPart = secondParts[index] || "";

      if (/^\d+$/.test(firstPart) && /^\d+$/.test(secondPart)) {
        firstNumber = Number(firstPart);
        secondNumber = Number(secondPart);
        if (firstNumber !== secondNumber) {
          return firstNumber - secondNumber;
        }
        if (firstPart.length !== secondPart.length) {
          return firstPart.length - secondPart.length;
        }
      } else if (firstPart !== secondPart) {
        return firstPart < secondPart ? -1 : 1;
      }
    }

    return 0;
  }

  function compareEntriesByKey(first, second) {
    return naturalCompareText(first && first.key, second && second.key) ||
      naturalCompareText(first && first.text, second && second.text) ||
      ((first && first.originalIndex) || 0) - ((second && second.originalIndex) || 0);
  }

  function makeLocalId() {
    var id = "local-" + state.nextLocalId;
    state.nextLocalId += 1;
    return id;
  }

  function normalizeEntry(entry, index) {
    var dbId = text(entry.dbId || "");
    return {
      id: text(entry.id || makeLocalId()),
      dbId: dbId,
      key: trim(entry.key),
      text: trim(entry.text),
      parentKey: trim(entry.parentKey),
      rowVersion: entry.rowVersion || null,
      sortOrder: entry.sortOrder === 0 ? 0 : (entry.sortOrder || index),
      lineNumber: entry.lineNumber || null,
      originalIndex: index
    };
  }

  function normalizeSheetVisibleKeynotes(value) {
    var result = {};
    Object.keys(value || {}).forEach(function (key) {
      var normalizedKey = trim(key);
      if (normalizedKey && value[key]) {
        result[normalizedKey] = true;
      }
    });
    return result;
  }

  function normalizeModelHealth(value) {
    value = value || {};
    return {
      status: text(value.status || "notScanned"),
      message: text(value.message || "Model health has not been scanned."),
      scannedAt: text(value.scannedAt),
      safeModeRecommended: Boolean(value.safeModeRecommended),
      signature: text(value.signature),
      placedKeyCount: Number(value.placedKeyCount || 0),
      placedCount: Number(value.placedCount || 0),
      missingKeyCount: Number(value.missingKeyCount || 0),
      missingPlacedCount: Number(value.missingPlacedCount || 0),
      missingRatio: Number(value.missingRatio || 0),
      userKeynoteCount: Number(value.userKeynoteCount || 0),
      genericAnnotationCount: Number(value.genericAnnotationCount || 0),
      sheetCount: Number(value.sheetCount || 0),
      unsheetedCount: Number(value.unsheetedCount || 0),
      skippedCount: Number(value.skippedCount || 0),
      placedKeyMap: normalizeSheetVisibleKeynotes(value.placedKeyMap || {}),
      placedKeynotes: (value.placedKeynotes || []).map(function (row) {
        return {
          key: trim(row.keynoteKey || row.key),
          text: trim(row.keynoteText || row.text),
          placedCount: Number(row.placedCount || 0),
          userKeynoteCount: Number(row.userKeynoteCount || 0),
          genericAnnotationCount: Number(row.genericAnnotationCount || 0),
          sheetCount: Number(row.sheetCount || 0),
          unsheetedCount: Number(row.unsheetedCount || 0),
          elementIds: (row.elementIds || []).map(text).filter(Boolean),
          placements: (row.placements || []).map(function (placement) {
            return {
              elementId: text(placement.elementId),
              sourceType: text(placement.sourceType),
              view: placement.view || {},
              sheets: placement.sheets || []
            };
          }),
          sheets: row.sheets || []
        };
      }),
      issues: (value.issues || []).map(function (issue) {
        return {
          severity: text(issue.severity || "warning"),
          code: text(issue.code),
          key: trim(issue.key),
          message: text(issue.message),
          details: text(issue.details),
          placedCount: Number(issue.placedCount || 0),
          userKeynoteCount: Number(issue.userKeynoteCount || 0),
          genericAnnotationCount: Number(issue.genericAnnotationCount || 0),
          sheetCount: Number(issue.sheetCount || 0),
          unsheetedCount: Number(issue.unsheetedCount || 0),
          elementIds: (issue.elementIds || []).map(text).filter(Boolean),
          sheets: issue.sheets || [],
          typeNames: issue.typeNames || [],
          repair: issue.repair ? {
            action: text(issue.repair.action),
            types: (issue.repair.types || []).map(function (type) {
              return { id: text(type.id), name: text(type.name), key: text(type.key), text: text(type.text) };
            })
          } : null,
          resolution: issue.resolution ? {
            resolutionType: text(issue.resolution.resolutionType),
            familyTypeName: text(issue.resolution.familyTypeName),
            familyTypeText: text(issue.resolution.familyTypeText),
            fileText: text(issue.resolution.fileText)
          } : null
        };
      })
    };
  }

  function currentModelHealth() {
    return state.modelHealth || normalizeModelHealth(null);
  }

  function modelHealthSignature() {
    var health = currentModelHealth();
    if (health.signature) {
      return health.signature;
    }
    return [
      health.status,
      health.safeModeRecommended ? "safe" : "ok",
      health.placedKeyCount,
      health.missingKeyCount,
      health.issues.map(function (issue) {
        return [
          issue.severity,
          issue.code,
          issue.key,
          issue.placedCount,
          issue.elementIds.join(","),
          issue.resolution && issue.resolution.familyTypeName,
          issue.resolution && issue.resolution.familyTypeText,
          issue.resolution && issue.resolution.fileText
        ].join(":");
      }).join("|")
    ].join("|");
  }

  function modelIssueCount() {
    return currentModelHealth().issues.length;
  }

  function modelIssueResolutionId(issue) {
    var resolution = issue && issue.resolution;
    return [
      text(issue && issue.code),
      trim(issue && issue.key),
      trim(resolution && resolution.familyTypeName)
    ].join("|");
  }

  // Division lookup for keynotes added from family types. Division rows are
  // top-level entries keyed "12", "1", or "DIVISION 12".
  function findDivisionForCode(code) {
    var target = divisionCode(code);
    return rootEntries().filter(function (entry) {
      return divisionCode(normalizeChildKeyPrefix(entry.key)) === target;
    })[0] || null;
  }

  // Keys in the standard ##.## pattern go straight into division ##.
  function automaticDivisionForKey(key) {
    var match = trim(key).match(/^(\d{2})\.\d{2}$/);
    return match ? findDivisionForCode(match[1]) : null;
  }

  // Keynotes that match no division are collected in Division 00.
  var MISC_DIVISION_KEY = "DIVISION 00";
  var MISC_DIVISION_TEXT = "NO DIVISION";

  function ensureMiscDivision() {
    var division = findDivisionForCode("00");
    if (!division) {
      division = normalizeEntry({
        id: makeLocalId(),
        key: MISC_DIVISION_KEY,
        text: MISC_DIVISION_TEXT,
        parentKey: "",
        sortOrder: state.entries.length,
        lineNumber: null
      }, state.entries.length);
      state.entries.push(division);
    }
    return division;
  }

  // Remove a Division 00 this session created once nothing is left in it.
  function pruneEmptyMiscDivision() {
    var division = findDivisionForCode("00");
    if (
      !division ||
      division.key !== MISC_DIVISION_KEY ||
      state.baselineEntries.some(function (entry) { return entry.key === division.key; }) ||
      state.entries.some(function (entry) { return trim(entry.parentKey) === division.key; })
    ) {
      return;
    }
    state.entries = state.entries.filter(function (entry) {
      return entry.id !== division.id;
    });
  }

  function divisionKeyForFamilyTypeKeynote(key) {
    var division = automaticDivisionForKey(key) || ensureMiscDivision();
    return division.key;
  }

  function isResolvableMissingKeyIssue(issue) {
    return Boolean(
      issue &&
      issue.resolution &&
      issue.resolution.resolutionType === "missingGenericAnnotationKey"
    );
  }

  function resolvableMissingKeyIssues() {
    return currentModelHealth().issues.filter(isResolvableMissingKeyIssue);
  }

  function isModelIssueResolved(issue) {
    return Boolean(state.modelIssueResolutions[modelIssueResolutionId(issue)]);
  }

  function unresolvedMissingKeyIssues() {
    return resolvableMissingKeyIssues().filter(function (issue) {
      return !isModelIssueResolved(issue);
    });
  }

  function unresolvedModelIssueCount() {
    return unresolvedMissingKeyIssues().length;
  }

  function nextUnresolvedModelIssue() {
    return unresolvedMissingKeyIssues()[0] || null;
  }

  function modelIssueProgressText() {
    var total = resolvableMissingKeyIssues().length;
    if (!total) {
      return "";
    }
    return formatNumber(total - unresolvedModelIssueCount()) + " of " + formatNumber(total) + " resolved";
  }

  function isModelSafeModeActive() {
    var health = currentModelHealth();
    var signature = modelHealthSignature();
    return Boolean(
      health.safeModeRecommended &&
      signature &&
      state.reviewedModelHealthSignature !== signature
    );
  }

  function modelSafeModeMessage() {
    var health = currentModelHealth();
    if (!health.safeModeRecommended) {
      return "";
    }
    var instances = health.missingPlacedCount
      ? " (" + formatNumber(health.missingPlacedCount) + " placed instance(s))"
      : "";
    return formatNumber(health.missingKeyCount) + " placed keynote key(s)" + instances +
      " are missing from the active keynote file. Resolve them before editing or saving.";
  }

  // Open Model Issues once per scan signature so closing the panel sticks
  // until a new scan reports different results. The caller renders next.
  function maybeAutoOpenSafeMode() {
    var signature;
    if (!isModelSafeModeActive() || projectSetupActive()) {
      return;
    }
    signature = modelHealthSignature();
    if (signature === state.safeModeAutoOpenedSignature) {
      return;
    }
    state.safeModeAutoOpenedSignature = signature;
    state.modelIssuesOpen = true;
    state.placedKeynotesOpen = false;
    queueScrollToNextUnresolvedModelIssue();
  }

  function blockForSafeMode(actionLabel) {
    if (projectSetupActive()) { return true; }
    if (state.storageBusy || state.saving) {
      setStatus({ status: "warning", message: "Wait for the current keynote operation to finish." });
      return true;
    }
    if (!isModelSafeModeActive()) {
      return false;
    }
    setModelIssuesOpen(true);
    setStatus({
      status: "warning",
      message: (actionLabel || "This action") + " is paused until model issues are reviewed."
    });
    renderAll();
    return true;
  }

  function keyIsPlaced(key) {
    return Boolean(state.sheetVisibleKeynotes[trim(key)]);
  }

  function keyPlacementCount(key) {
    var targetKey = trim(key);
    var row = (currentModelHealth().placedKeynotes || []).filter(function (candidate) {
      return candidate.key === targetKey;
    })[0] || null;

    if (row) {
      return Math.max(Number(row.placedCount || row.elementIds.length || 0), 0);
    }
    return keyIsPlaced(targetKey) ? 1 : 0;
  }

  function isAnnotationOnly(payload) {
    return (payload || state.payload || {}).storageMode === "annotation";
  }

  function projectSetupActive(payload) {
    if (!payload && state.manualSetup) { return true; }
    var setup = (payload || state.payload || {}).projectSetup || {};
    return setup.state === "required" || setup.state === "blocked";
  }

  function projectSetupCanContinue() {
    if (state.manualSetup) {
      return Boolean(state.payload && state.payload.documentKeySource && state.payload.documentKeySource !== "title");
    }
    var setup = (state.payload || {}).projectSetup || {};
    return setup.state === "required" && setup.canContinue === true;
  }

  function keynoteLoadFailed() {
    return Boolean(state.payload && ["error", "missingFile", "unsupported", "invalidFormat"].indexOf(state.payload.status) !== -1);
  }

  function recoveryBusy() {
    return state.storageBusy || state.saving || state.familySyncing || state.dbInitializing || state.analyticsCollecting;
  }

  function renderKeynoteRecovery() {
    var active = projectSetupActive();
    var failed = keynoteLoadFailed();
    var actions = byId("keynote-recovery-actions");
    var setupButton = byId("open-project-setup");
    var reconnectButton = byId("reconnect-keynote-file");
    if (actions) { actions.hidden = !failed && !active; }
    if (setupButton) {
      setupButton.hidden = !failed || state.payload.status === "missingFile" || state.manualSetup ||
        (active && (state.payload.projectSetup || {}).state !== "blocked");
      setupButton.disabled = Boolean(recoveryBusy());
    }
    if (reconnectButton) { reconnectButton.disabled = Boolean(recoveryBusy()); }
  }

  function openProjectSetup() {
    if (!keynoteLoadFailed() || state.payload.status === "missingFile" || recoveryBusy()) { return; }
    state.manualSetup = true;
    state.setupFeedback = null;
    setSettingsOpen(false);
    renderAll();
    setStatus({ status: "setupRequired", message: projectSetupCanContinue()
      ? "Choose a keynote type, or reconnect an existing keynote text file."
      : "Save the Revit project, then Refresh before setting up keynotes." });
  }

  function closeProjectSetup() {
    if (!state.manualSetup || recoveryBusy()) { return; }
    state.manualSetup = false;
    state.setupFeedback = null;
    renderAll();
    setStatusFromPayload(state.payload || {});
  }

  function requestReconnectFile() {
    if (recoveryBusy() || (!keynoteLoadFailed() && !projectSetupActive())) { return; }
    if (!confirmDiscardChanges("Reconnecting a keynote file will discard unsaved edits and switch to Text File mode. Continue?")) { return; }
    setSettingsOpen(false);
    state.storageBusy = true;
    renderMeta();
    setStatus({ status: "syncing", message: "Choose the existing keynote text file to reconnect..." });
    clearLocalEditClaims().then(function () {
      if (!postWebViewMessage({ type: "reconnectFile" })) {
        handleStorageResult({ status: "error", message: "Could not send file reconnection to Revit. Open the manager from pyRevit and retry." });
      }
    }).catch(function (error) {
      handleStorageResult({ status: "error", message: "Could not prepare file reconnection: " + (error.message || text(error)) });
    });
  }

  function renderProjectSetup() {
    var active = projectSetupActive();
    var setup = (state.payload || {}).projectSetup || {};
    var panel = byId("project-setup");
    var shell = document.querySelector(".app-shell");
    var workspace = document.querySelector(".workspace");
    var busy = state.storageBusy || state.saving || state.familySyncing || state.dbInitializing || state.analyticsCollecting;
    if (panel) {
      panel.hidden = !active;
      panel.setAttribute("aria-busy", busy ? "true" : "false");
    }
    if (shell) { shell.classList.toggle("is-project-setup", active); }
    if (workspace) {
      workspace.hidden = active;
      workspace.inert = active || Boolean(busy);
    }
    if (!active) { return; }
    setText("project-setup-eyebrow", state.manualSetup ? "PROJECT RECOVERY" : "NEW PROJECT");
    setText("project-setup-intro", state.manualSetup
      ? "Choose how this project will use keynotes. An existing project cloud library will be reused when available."
      : "Choose how this project will use keynotes. Both options start with the FFE division template.");
    var back = byId("project-setup-back");
    if (back) {
      back.hidden = !state.manualSetup;
      back.disabled = Boolean(busy);
    }
    ["setup-revit-keynotes", "setup-annotation-keynotes"].forEach(function (id) {
      var input = byId(id);
      if (input) {
        input.checked = input.value === state.setupMode;
        input.disabled = Boolean(busy);
      }
    });
    var button = byId("project-setup-continue");
    if (button) {
      button.disabled = Boolean(busy || !state.setupMode || !projectSetupCanContinue());
      button.textContent = busy ? "Setting up..." : "Continue";
    }
    var feedback = state.setupFeedback || { message: state.manualSetup && !projectSetupCanContinue()
      ? "Save the Revit project, then Refresh before setting up keynotes." : setup.message, error: setup.state === "blocked" };
    var message = byId("project-setup-message");
    setText(message, feedback.message || "");
    if (message) { message.setAttribute("data-error", feedback.error ? "true" : "false"); }
    setText("project-setup-next", state.setupMode === "file"
      ? (state.manualSetup ? "Next: save a new text file and replace the current Revit keynote assignment." : "Next: choose where to save RevitKeynotes.txt.")
      : (state.setupMode === "annotation" ? "Next: create the project cloud library." : "Select a keynote type to continue."));
  }

  function requestProjectSetup() {
    if (!projectSetupActive() || !projectSetupCanContinue() || !state.setupMode) { return; }
    requestStorage(state.setupMode, state.setupMode === "file");
  }

  function sourceAvailable() {
    return Boolean(!projectSetupActive() && state.payload && (isAnnotationOnly() ? state.payload.libraryId : state.payload.keynotePath));
  }

  function sourceText(value) {
    if (!isAnnotationOnly()) { return value; }
    return text(value).replace(/Use Text File/g, "Use Supabase Library")
      .replace(/text-file|keynote-file/g, "Supabase library")
      .replace(/shared keynote file|keynote file|text file/g, "Supabase library");
  }

  function attachAnnotationSupabase(payload) {
    var db = dbManager();
    try {
      db.configure(payload.supabase || {});
      // The Python bridge loaded this snapshot from Supabase, never from RVT.
      state.dbReady = true;
      applySnapshotMetadata(payload);
      subscribeToLibrary(payload);
      subscribeToEntries(payload);
      subscribeToAnalytics(payload);
      subscribeToEditClaims(payload);
      refreshEditClaims();
      syncLocalEditClaims();
      refreshOtherModelUsage();
      collectAnalyticsOnOpen();
    } catch (error) {
      state.dbReady = false;
      upsertSyncIssue(makeIssue("warning", "Supabase is unavailable: " + error.message, "", "supabaseUnavailable"));
      renderAll();
    }
  }

  function requestFamilySync(request) {
    if (!isAnnotationOnly() || state.saving || state.familySyncing || state.dirty) { return; }
    request = request || state.pendingFamilySync || {
      libraryKey: state.payload.libraryKey,
      datasetVersion: state.payload.datasetVersion,
      baselineEntries: state.baselineEntries,
      modelIssueResolutions: []
    };
    // A refresh may advance the cloud revision while family changes still need retrying.
    request = Object.assign({}, request, { datasetVersion: state.payload.datasetVersion });
    state.pendingFamilySync = request;
    state.familySyncing = true;
    renderSaveState();
    if (!postWebViewMessage({ type: "syncAnnotationFamily", payload: request })) {
      state.familySyncing = false;
      renderSaveState();
    }
  }

  function handleFamilySyncResult(result) {
    state.familySyncing = false;
    if (result.status === "ready") {
      state.pendingFamilySync = null;
      clearSyncIssueCode("familySyncFailed");
      collectAnalytics();
    } else {
      upsertSyncIssue(makeIssue("warning", result.message || "Family updates failed. Use Update Family Types to retry.", "", "familySyncFailed"));
    }
    setStatus(result);
    renderAll();
  }

  function saveAnnotationLibrary() {
    var issues = validateAll();
    if (blockForSafeMode("Save") || hasErrorIssues(issues) || hasBlockingSourceIssue()) {
      renderValidation();
      return;
    }
    if (!state.dbReady || !state.dbSnapshot || !sourceAvailable()) {
      setStatus({ status: "error", message: "Connect to Supabase and Refresh before saving. Your unsaved edits are retained." });
      return;
    }
    var db = dbManager();
    var client = currentClient();
    var payload = state.payload;
    var generation = state.loadGeneration;
    var pending = state.pendingFamilySync;
    var baseline = ((pending && pending.baselineEntries) || state.baselineEntries)
      .map(function (entry) { return Object.assign({}, entry); });
    var resolutions = ((pending && pending.modelIssueResolutions) || []).concat(
      Object.keys(state.modelIssueResolutions).map(function (key) { return state.modelIssueResolutions[key]; }));
    state.saving = true;
    renderSaveState();
    setStatus({ status: "syncing", message: "Saving keynote library to Supabase..." });
    db.saveAnnotationChanges({
      libraryKey: payload.libraryKey, clientId: client.clientId, clientName: client.clientName,
      baseDatasetVersion: state.dbSnapshot.datasetVersion, changes: buildPendingDbChanges()
    }).then(function (snapshot) {
      if (generation !== state.loadGeneration) { return; }
      state.saving = false;
      if (snapshot.status === "conflict") {
        state.syncIssues = makeSupabaseConflictIssues(snapshot);
        setStatus({ status: "conflict", message: snapshot.message || "The library changed in Supabase. Your edits are retained; Refresh before retrying." });
        renderAll();
        return;
      }
      if (snapshot.status !== "ready" || !snapshot.entries || !snapshot.libraryId) {
        throw new Error("Supabase did not return a saved library snapshot. Refresh to check the result before retrying.");
      }
      // Commit the editor baseline only after the authoritative database save.
      var nextPayload = Object.assign({}, payload, snapshot);
      clearLocalEditClaims();
      applyData(nextPayload);
      state.syncIssues = [];
      state.dbReady = true;
      applySnapshotMetadata(snapshot);
      requestFamilySync({ libraryKey: snapshot.libraryKey, datasetVersion: snapshot.datasetVersion,
        baselineEntries: baseline, modelIssueResolutions: resolutions });
    }).catch(function (error) {
      if (generation !== state.loadGeneration) { return; }
      state.saving = false;
      upsertSyncIssue(makeIssue("warning", "Supabase save could not be confirmed: " + error.message + ". Your edits are retained; Refresh to check the server before retrying.", "", "supabaseSaveFailed"));
      setStatus({ status: "error", message: "Supabase save could not be confirmed. No local library was saved." });
      renderAll();
    });
  }

  function setSettingsOpen(open) {
    var dialog = byId("settings-dialog");
    if (!dialog) { return; }
    if (open) {
      setAboutOpen(false);
      if (!dialog.open) {
        state.pendingStorageMode = null;
        var settings = (state.payload && state.payload.supabase) || {};
        byId("supabase-project-url").value = settings.url || "";
        byId("supabase-publishable-key").value = settings.anonKey || "";
        setSupabaseSettingsMessage("");
      }
      renderMeta();
      if (!dialog.open) { dialog.showModal(); }
    } else if (dialog.open) {
      state.pendingStorageMode = null;
      dialog.close();
    }
  }

  function setAboutOpen(open) {
    var dialog = byId("about-dialog");
    if (!dialog) { return; }
    if (open) {
      setSettingsOpen(false);
      renderMeta();
      if (!dialog.open) { dialog.showModal(); }
    } else if (dialog.open) {
      dialog.close();
    }
  }

  function renderStorageModeControls() {
    var currentMode = (state.payload || {}).storageMode || "file";
    var selectedMode = state.pendingStorageMode || currentMode;
    var disabled = Boolean(recoveryBusy() || projectSetupActive());
    var select = byId("storage-mode");
    var apply = byId("apply-storage-mode");
    if (select) {
      select.value = selectedMode;
      select.disabled = disabled;
    }
    if (apply) {
      apply.disabled = disabled || selectedMode === currentMode ||
        (selectedMode !== "file" && selectedMode !== "annotation");
    }
  }

  function applyStorageMode() {
    var mode = state.pendingStorageMode;
    if (recoveryBusy() || projectSetupActive() || (mode !== "file" && mode !== "annotation") ||
        mode === ((state.payload || {}).storageMode || "file")) { return; }
    requestStorage(mode, false);
  }

  function bindStorageModeControls() {
    var select = byId("storage-mode");
    if (select) {
      select.addEventListener("change", function () {
        state.pendingStorageMode = select.value;
        renderStorageModeControls();
      });
    }
    bindClick("apply-storage-mode", applyStorageMode);
  }

  function requestStorage(mode, createFile) {
    if (state.saving || state.storageBusy || state.familySyncing || state.dbInitializing || state.analyticsCollecting) {
      renderMeta();
      return;
    }
    var initializing = projectSetupActive();
    if (initializing && (!projectSetupCanContinue() || (mode !== "file" && mode !== "annotation"))) { renderMeta(); return; }
    var converting = isAnnotationOnly() && mode === "file";
    if (!confirmDiscardChanges(converting
      ? "Export the saved Supabase library and discard unsaved edits? Cancel and Save first to include your edits."
      : "Changing keynote storage will discard unsaved edits. Continue?")) {
      renderMeta();
      return;
    }
    setSettingsOpen(false);
    state.storageBusy = true;
    renderMeta();
    if (initializing) { setStatus({ status: "syncing", message: "Setting up project keynotes..." }); }
    clearLocalEditClaims().then(function () {
      var request = { storageMode: mode, createFile: Boolean(createFile || (initializing && mode === "file")) };
      if (initializing) {
        if (state.manualSetup) { request.recoverySetup = true; }
        else { request.projectSetup = true; }
      }
      if (!postWebViewMessage({ type: "setupStorage", payload: request })) {
        handleStorageResult({ status: "error", message: "Could not send keynote setup to Revit. Open the manager from pyRevit and retry." });
      }
    }).catch(function (error) {
      handleStorageResult({ status: "error", message: "Could not prepare keynote setup: " + (error.message || text(error)) });
    });
  }

  function requestLibraryAssociation(operation) {
    if (recoveryBusy() || projectSetupActive() || (operation !== "choose" && operation !== "fork")) { return; }
    if (!confirmDiscardChanges("Changing the library association will discard unsaved edits. Continue?")) { return; }
    setSettingsOpen(false);
    state.storageBusy = true;
    renderMeta();
    clearLocalEditClaims().then(function () {
      if (!postWebViewMessage({ type: "changeLibraryAssociation", payload: { operation: operation } })) {
        handleStorageResult({ status: "error", message: "Could not send the library association change to Revit." });
      }
    }).catch(function (error) {
      handleStorageResult({ status: "error", message: error.message || text(error) });
    });
  }

  function handleStorageResult(result) {
    result = result || {};
    if (result.status === "needsTemplate") {
      var db = dbManager();
      try {
        if (!state.dbReady) { db.configure((state.payload && state.payload.supabase) || {}); }
      } catch (error) {
        handleStorageResult({ status: "error", message: "Supabase is required to initialize a new library: " + error.message });
        return;
      }
      setStatus({ status: "syncing", message: "Loading keynote divisions from Supabase..." });
      db.getTemplate().then(function (template) {
        if (!template || !template.content) { throw new Error("The keynote template has not been deployed to Supabase."); }
        var request = result.request || {};
        request.template = template;
        if (!postWebViewMessage({ type: "setupStorage", payload: request })) {
          handleStorageResult({ status: "error", message: "Could not initialize keynote storage." });
        }
      }).catch(function (error) {
        handleStorageResult({ status: "error", message: error.message || text(error) });
      });
      return;
    }
    state.storageBusy = false;
    if (result.status === "ready" && result.payload && result.payload.status === "ready" && !projectSetupActive(result.payload)) {
      state.pendingStorageMode = null;
      state.manualSetup = false;
      state.allowNextLoad = true;
      loadData(result.payload);
      state.operationIssues = result.issues || [];
      renderValidation();
    } else {
      setStatus({ status: result.status === "canceled" ? "ready" : "error", message: (result.payload && result.payload.message) || result.message || "Could not change keynote storage." });
      syncLocalEditClaims({ force: true });
      renderMeta();
    }
  }

  function normalizeOtherModelUsage(rows) {
    var map = {};
    (rows || []).forEach(function (row) {
      var key = trim(row && (row.keynoteKey || row.keynote_key));
      var models;
      if (!key) {
        return;
      }
      models = (row.models || []).map(function (model) {
        return {
          documentKey: text(model.documentKey || model.document_key),
          documentTitle: trim(model.documentTitle || model.document_title) || "Untitled model",
          placedCount: Math.max(Number(model.placedCount || model.placed_count || 0), 0),
          collectedAt: text(model.collectedAt || model.collected_at)
        };
      });
      map[key] = {
        documentCount: Math.max(Number(row.documentCount || row.document_count || models.length), models.length),
        placedCount: Math.max(Number(row.placedCount || row.placed_count || 0), 0),
        models: models
      };
    });
    return map;
  }

  function otherModelUsageForKey(key) {
    return state.otherModelKeynotes[trim(key)] || null;
  }

  function createPlacedKeyBadge(key) {
    var badge;
    var placementCount = keyPlacementCount(key);
    if (!placementCount) {
      return null;
    }

    badge = document.createElement("span");
    badge.setAttribute("class", "sheet-visible-marker");
    badge.setAttribute("tabindex", "0");
    badge.setAttribute("role", "button");
    badge.setAttribute("aria-controls", "placed-keynotes-panel");
    badge.setAttribute(
      "aria-label",
      formatNumber(placementCount) + " placed keynote element(s) for " + trim(key) + ". View element IDs."
    );
    badge.setAttribute(
      "title",
      formatNumber(placementCount) + " placed keynote element(s). View element IDs."
    );
    badge.textContent = formatNumber(placementCount) + "x";
    badge.addEventListener("click", function (event) {
      event.preventDefault();
      event.stopPropagation();
      setPlacedKeynotesOpen(true, key);
    });
    badge.addEventListener("keydown", function (event) {
      if (event.key !== "Enter" && event.key !== " " && event.key !== "Spacebar") {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      setPlacedKeynotesOpen(true, key);
    });
    return badge;
  }

  function createOtherModelKeyBadge(key) {
    var usage = otherModelUsageForKey(key);
    var modelCount = usage ? Number(usage.documentCount || 0) : 0;
    var placedCount = usage ? Number(usage.placedCount || 0) : 0;
    var modelDetails;
    var description;
    var badge;

    if (!usage || !modelCount) {
      return null;
    }

    modelDetails = (usage.models || []).map(function (model) {
      return model.documentTitle + " — " + formatNumber(model.placedCount) + "x";
    });
    description = "Used in " + formatNumber(modelCount) +
      (modelCount === 1 ? " other model" : " other models") +
      " (" + formatNumber(placedCount) + " placement" + (placedCount === 1 ? "" : "s") + ")";

    badge = document.createElement("span");
    badge.setAttribute("class", "other-model-marker");
    badge.setAttribute("tabindex", "0");
    badge.setAttribute("aria-label", description + (modelDetails.length ? ": " + modelDetails.join("; ") : "."));
    badge.setAttribute("title", description + (modelDetails.length ? ":\n" + modelDetails.join("\n") : "."));
    badge.textContent = formatNumber(modelCount) + "M";
    return badge;
  }

  function clearKeyUsageBadges(parent) {
    var markers = parent ? parent.querySelector(".keynote-usage-markers") : null;
    if (markers && markers.parentNode) {
      markers.parentNode.removeChild(markers);
    }
    if (parent) {
      parent.classList.remove("sheet-marker-anchor");
      parent.classList.remove("has-multiple-usage-markers");
    }
  }

  function appendPlacedKeyBadge(parent, key) {
    var placedBadge = createPlacedKeyBadge(key);
    var otherModelBadge = createOtherModelKeyBadge(key);
    var markers;

    if (!parent || (!placedBadge && !otherModelBadge)) {
      return null;
    }

    markers = document.createElement("span");
    markers.className = "keynote-usage-markers";
    markers.setAttribute("aria-label", "Keynote usage");
    if (placedBadge) {
      markers.appendChild(placedBadge);
    }
    if (otherModelBadge) {
      markers.appendChild(otherModelBadge);
    }
    parent.classList.add("sheet-marker-anchor");
    if (placedBadge && otherModelBadge) {
      parent.classList.add("has-multiple-usage-markers");
    }
    parent.appendChild(markers);
    return markers;
  }

  function sourceIssueBlocksSave(issue) {
    var code = text(issue.code);
    return (
      code === "malformedLine" ||
      code === "unsupportedReference" ||
      code === "missingFile" ||
      code === "loadError" ||
      code === "writeUnavailable" ||
      code.indexOf("libraryAssociation") === 0
    );
  }

  function hasSourceIssueCode(code) {
    return state.sourceIssues.some(function (issue) {
      return text(issue.code) === code;
    });
  }

  function makeIssue(severity, message, key, code) {
    return {
      severity: severity || "error",
      message: message || "",
      key: key || "",
      code: code || ""
    };
  }

  function issueHasCode(issue, code) {
    return text(issue && issue.code) === code;
  }

  function clearSyncIssueCode(code) {
    state.syncIssues = (state.syncIssues || []).filter(function (issue) {
      return !issueHasCode(issue, code);
    });
  }

  function upsertSyncIssue(issue) {
    if (!issue || !issue.code) {
      return;
    }
    clearSyncIssueCode(issue.code);
    state.syncIssues.push(issue);
  }

  function findEntryById(id) {
    var index;
    for (index = 0; index < state.entries.length; index += 1) {
      if (state.entries[index].id === id) {
        return state.entries[index];
      }
    }
    return null;
  }

  function selectedDivisionEntry() {
    if (state.selectedDivisionId === UNGROUPED_ID) {
      return null;
    }
    return findEntryById(state.selectedDivisionId);
  }

  function selectedNoteEntry() {
    return findEntryById(state.selectedNoteId);
  }

  function selectedEntry() {
    return selectedNoteEntry() || selectedDivisionEntry();
  }

  function entriesByKey() {
    var map = {};
    state.entries.forEach(function (entry) {
      if (entry.key && !map[entry.key]) {
        map[entry.key] = entry;
      }
    });
    return map;
  }

  function childCount(key) {
    var count = 0;
    var parentKey = trim(key);
    state.entries.forEach(function (entry) {
      if (trim(entry.parentKey) === parentKey) {
        count += 1;
      }
    });
    return count;
  }

  function entryHasChildren(entry) {
    return Boolean(entry && childCount(entry.key));
  }

  function rootEntries() {
    return state.entries.filter(function (entry) {
      return !trim(entry.parentKey);
    }).sort(compareEntriesByKey);
  }

  function buildChildrenMap() {
    var children = {};
    var byKey = entriesByKey();

    state.entries.forEach(function (entry) {
      var parentKey = entry.parentKey && byKey[entry.parentKey] ? entry.parentKey : "";
      if (!children[parentKey]) {
        children[parentKey] = [];
      }
      children[parentKey].push(entry);
    });
    Object.keys(children).forEach(function (parentKey) {
      children[parentKey].sort(compareEntriesByKey);
    });

    return children;
  }

  function appendDescendants(children, parentKey, depth, rows, visited) {
    (children[parentKey] || []).forEach(function (entry) {
      if (visited[entry.id]) {
        return;
      }
      visited[entry.id] = true;
      rows.push({ entry: entry, depth: depth });
      appendDescendants(children, entry.key, depth + 1, rows, visited);
    });
  }

  function buildRowsForDivision(entry) {
    var rows = [];
    var children = buildChildrenMap();
    appendDescendants(children, entry.key, 0, rows, {});
    return rows;
  }

  function buildUngroupedRows() {
    var rows = [];
    var byKey = entriesByKey();
    var children = buildChildrenMap();
    var roots = rootEntries();
    var visited = {};

    state.entries.forEach(function (entry) {
      var shouldStart = false;

      if (!roots.length) {
        shouldStart = !entry.parentKey || !byKey[entry.parentKey];
      } else {
        shouldStart = Boolean(entry.parentKey && !byKey[entry.parentKey]);
      }

      if (shouldStart && !visited[entry.id]) {
        visited[entry.id] = true;
        rows.push({ entry: entry, depth: 0 });
        appendDescendants(children, entry.key, 1, rows, visited);
      }
    });

    if (!roots.length) {
      state.entries.forEach(function (entry) {
        if (!visited[entry.id]) {
          visited[entry.id] = true;
          rows.push({ entry: entry, depth: 0 });
        }
      });
    }

    return rows;
  }

  function divisionCode(key) {
    var value = trim(key);
    var match = value.match(/^\d+$/);
    if (match && value.length === 1) {
      return "0" + value;
    }
    return value || "--";
  }

  function divisionTitle(entry) {
    if (!entry) {
      return "UNGROUPED";
    }
    // return "DIVISION " + divisionCode(entry.key);
    return divisionCode(entry.key);
  }

  function getDivisionModels() {
    var models = rootEntries().map(function (entry) {
      return {
        id: entry.id,
        entry: entry,
        title: divisionTitle(entry),
        text: entry.text || "Untitled division",
        rows: buildRowsForDivision(entry)
      };
    });
    var ungroupedRows = buildUngroupedRows();

    if (!models.length || ungroupedRows.length) {
      models.push({
        id: UNGROUPED_ID,
        entry: null,
        title: "UNGROUPED",
        text: "Keynotes without a root division",
        rows: ungroupedRows
      });
    }

    return models;
  }

  function selectedDivisionModel() {
    var models = getDivisionModels();
    var index;

    for (index = 0; index < models.length; index += 1) {
      if (models[index].id === state.selectedDivisionId) {
        return models[index];
      }
    }
    return models[0] || null;
  }

  function rootAncestorFor(entry) {
    var byKey = entriesByKey();
    var seen = {};
    var cursor = entry;
    var parent;

    while (cursor && cursor.parentKey && byKey[cursor.parentKey]) {
      if (seen[cursor.id]) {
        return null;
      }
      seen[cursor.id] = true;
      parent = byKey[cursor.parentKey];
      if (!parent.parentKey) {
        return parent;
      }
      cursor = parent;
    }

    return cursor && !cursor.parentKey ? cursor : null;
  }

  function entryIsDescendantOf(entry, ancestor) {
    var byKey = entriesByKey();
    var seen = {};
    var cursor = entry;
    var parent;

    if (!entry || !ancestor || entry.id === ancestor.id) {
      return false;
    }

    while (cursor && cursor.parentKey) {
      parent = byKey[cursor.parentKey];
      if (!parent || seen[parent.id]) {
        return false;
      }
      if (parent.id === ancestor.id) {
        return true;
      }
      seen[parent.id] = true;
      cursor = parent;
    }

    return false;
  }

  function expandAncestorsForEntry(entry) {
    var byKey = entriesByKey();
    var seen = {};
    var cursor = entry;
    var parent;

    while (cursor && cursor.parentKey) {
      parent = byKey[cursor.parentKey];
      if (!parent || seen[parent.id]) {
        return;
      }
      delete state.collapsedEntryIds[parent.id];
      seen[parent.id] = true;
      cursor = parent;
    }
  }

  function setSelectionForEntry(entry) {
    var root = entry ? rootAncestorFor(entry) : null;

    if (!entry) {
      state.selectedDivisionId = null;
      state.selectedNoteId = null;
      state.selectedId = null;
      return;
    }

    expandAncestorsForEntry(entry);

    if (root && root.id === entry.id) {
      state.selectedDivisionId = root.id;
      state.selectedNoteId = null;
      state.selectedId = root.id;
      return;
    }

    state.selectedDivisionId = root ? root.id : UNGROUPED_ID;
    state.selectedNoteId = entry.id;
    state.selectedId = entry.id;
  }

  function ensureSelection() {
    var models = getDivisionModels();
    var selectedModel = null;
    var selectedNote = selectedNoteEntry();
    var noteIsVisible = false;
    var index;

    if (!models.length) {
      state.selectedDivisionId = null;
      state.selectedNoteId = null;
      state.selectedId = null;
      return null;
    }

    for (index = 0; index < models.length; index += 1) {
      if (models[index].id === state.selectedDivisionId) {
        selectedModel = models[index];
        break;
      }
    }

    if (!selectedModel) {
      selectedModel = models[0];
      state.selectedDivisionId = selectedModel.id;
      state.selectedNoteId = null;
    }

    if (selectedNote) {
      noteIsVisible = selectedModel.rows.some(function (row) {
        return row.entry.id === selectedNote.id;
      });
      if (!noteIsVisible) {
        state.selectedNoteId = null;
      } else if (!currentSearchQuery() && !visibleRowIdMapForModel(selectedModel)[selectedNote.id]) {
        selectedNote = collapsedAncestorForEntry(selectedNote, selectedModel);
        state.selectedNoteId = selectedNote ? selectedNote.id : null;
      }
    }

    state.selectedId = state.selectedNoteId || (selectedModel.entry ? selectedModel.entry.id : null);
    return selectedModel;
  }

  function currentSearchQuery() {
    return trim(byId("search-input") ? byId("search-input").value : "").toLowerCase();
  }

  function currentPlacementFilter() {
    return normalizePlacementFilter(state.placementFilter);
  }

  function currentRemoteEntrySnapshot() {
    if (!state.remoteEntriesPending || !state.remoteEntrySnapshot) {
      return null;
    }
    return state.remoteEntrySnapshot;
  }

  function remoteClaimForKey(key) {
    return state.remoteEditClaims["key:" + trim(key)] || null;
  }

  function localEntryNeedsKeyReservationCheck(entry) {
    var baselineEntry = findBaselineEntry(entry);
    var key = trim(entry && entry.key);

    if (!key) {
      return false;
    }
    return !baselineEntry || key !== trim(baselineEntry.key);
  }

  function localEntryMatchesRemoteSavedEntry(entry, remoteEntry) {
    var baselineEntry = findBaselineEntry(entry);
    var baselineDbId = text(baselineEntry && baselineEntry.dbId);
    var remoteDbId = text(remoteEntry && (remoteEntry.dbId || remoteEntry.id));

    if (baselineDbId && remoteDbId) {
      return baselineDbId === remoteDbId;
    }
    return Boolean(
      baselineEntry &&
      trim(baselineEntry.key) === trim(remoteEntry && remoteEntry.key) &&
      trim(entry && entry.key) === trim(remoteEntry && remoteEntry.key)
    );
  }

  function appendRealtimeConflictIssues(issues) {
    var remoteSnapshot = currentRemoteEntrySnapshot();
    var remoteByKey = remoteSnapshot ? indexEntriesByKey(remoteSnapshot.entries) : {};

    state.entries.forEach(function (entry) {
      var key = trim(entry.key);
      var claim;
      var remoteEntry;
      var clientName;

      if (!localEntryNeedsKeyReservationCheck(entry)) {
        return;
      }

      claim = remoteClaimForKey(key);
      if (claim) {
        clientName = trim(claim.clientName) || "another user";
        issues.push(makeIssue(
          "error",
          "Key '" + key + "' is currently reserved by " + clientName + ". Choose another key or wait for them to save/close.",
          key,
          "remoteReservedKey"
        ));
      }

      remoteEntry = remoteByKey[key];
      if (remoteEntry && !localEntryMatchesRemoteSavedEntry(entry, remoteEntry)) {
        issues.push(makeIssue(
          "error",
          "Key '" + key + "' was added by another user. Refresh before saving or choose another key.",
          key,
          "remoteSavedKey"
        ));
      }
    });
  }

  function validateAll() {
    var issues = state.sourceIssues.concat(state.operationIssues || [], state.syncIssues || []);
    var keyCounts = {};
    var keyMap = {};
    var parentMap = {};

    state.entries.forEach(function (entry) {
      var key = trim(entry.key);
      var valueText = trim(entry.text);
      var parentKey = trim(entry.parentKey);

      if (!key) {
        issues.push(makeIssue("error", "Key is required.", key, "emptyKey"));
      }

      [
        { label: "Key", value: key },
        { label: "Text", value: valueText },
        { label: "Parent", value: parentKey }
      ].forEach(function (field) {
        if (field.value.indexOf("\t") !== -1 || /[\r\n]/.test(field.value)) {
          issues.push(makeIssue(
            "error",
            field.label + " cannot contain tabs or line breaks.",
            key,
            "invalidFieldCharacter"
          ));
        }
      });

      if (key) {
        keyCounts[key] = (keyCounts[key] || 0) + 1;
        if (!keyMap[key]) {
          keyMap[key] = entry;
        }
        parentMap[key] = parentKey;
      }
    });

    Object.keys(keyCounts).forEach(function (key) {
      if (keyCounts[key] > 1) {
        issues.push(makeIssue("error", "Duplicate keynote key: " + key, key, "duplicateKey"));
      }
    });

    appendRealtimeConflictIssues(issues);

    state.entries.forEach(function (entry) {
      if (entry.parentKey && !keyMap[entry.parentKey]) {
        issues.push(makeIssue(
          "error",
          "Parent key '" + entry.parentKey + "' was not found.",
          entry.key,
          "missingParent"
        ));
      }
    });

    state.entries.forEach(function (entry) {
      var seen = {};
      var cursor = entry.key;

      while (cursor) {
        if (seen[cursor]) {
          issues.push(makeIssue(
            "error",
            "Parent cycle detected at key '" + cursor + "'.",
            entry.key,
            "parentCycle"
          ));
          return;
        }
        seen[cursor] = true;
        cursor = parentMap[cursor] || "";
      }
    });

    if (!state.entries.length) {
      issues.push(makeIssue("warning", "The keynote file contains no entries.", "", "emptyFile"));
    }

    return issues;
  }

  function hasErrorIssues(issues) {
    return (issues || []).some(function (issue) {
      return text(issue.severity).toLowerCase() === "error";
    });
  }

  function hasBlockingSourceIssue() {
    return state.sourceIssues.some(sourceIssueBlocksSave);
  }

  function entryMatchesQuery(entry, query) {
    var haystack = (entry.key + " " + entry.text + " " + entry.parentKey).toLowerCase();
    return !query || haystack.indexOf(query) !== -1;
  }

  function rowMatchesQuery(row, query) {
    return entryMatchesQuery(row.entry, query);
  }

  function entryMatchesPlacementFilter(entry, placementFilter) {
    placementFilter = normalizePlacementFilter(placementFilter);
    if (placementFilter === "placed") {
      return keyIsPlaced(entry && entry.key);
    }
    if (placementFilter === "unused") {
      return !keyIsPlaced(entry && entry.key);
    }
    return true;
  }

  function rowMatchesFilters(row, query, placementFilter) {
    return rowMatchesQuery(row, query) && entryMatchesPlacementFilter(row.entry, placementFilter);
  }

  function divisionMatchesQuery(model, query) {
    var haystack = (model.title + " " + model.text).toLowerCase();

    if (!query || haystack.indexOf(query) !== -1) {
      return true;
    }

    return model.rows.some(function (row) {
      return rowMatchesQuery(row, query);
    });
  }

  function makeTreeRow(row, options) {
    var hasChildren = entryHasChildren(row.entry);
    var isSearchMode = Boolean(options && options.isSearchMode);
    var isSearchMatch = Boolean(options && options.matchIds && options.matchIds[row.entry.id]);
    var isSearchContext = Boolean(
      options &&
      options.contextIds &&
      options.contextIds[row.entry.id] &&
      !isSearchMatch
    );

    return {
      entry: row.entry,
      depth: row.depth,
      hasChildren: hasChildren,
      isCollapsed: hasChildren && !isSearchMode && Boolean(state.collapsedEntryIds[row.entry.id]),
      isSearchMatch: isSearchMatch,
      isSearchContext: isSearchContext
    };
  }

  function expandedRowsForModel(model) {
    var rows = [];
    var hiddenDepth = null;

    (model.rows || []).forEach(function (row) {
      var treeRow;

      if (hiddenDepth !== null) {
        if (row.depth > hiddenDepth) {
          return;
        }
        hiddenDepth = null;
      }

      treeRow = makeTreeRow(row, {});
      rows.push(treeRow);

      if (treeRow.isCollapsed) {
        hiddenDepth = row.depth;
      }
    });

    return rows;
  }

  function searchRowsForModel(model, query) {
    return filteredRowsForModel(model, query, "all");
  }

  function filteredRowsForModel(model, query, placementFilter) {
    var byKey = entriesByKey();
    var rowIds = {};
    var matchIds = {};
    var contextIds = {};
    var includeIds = {};
    placementFilter = normalizePlacementFilter(placementFilter);

    (model.rows || []).forEach(function (row) {
      rowIds[row.entry.id] = true;
    });

    (model.rows || []).forEach(function (row) {
      var cursor;
      var parent;
      var seen = {};

      if (!rowMatchesFilters(row, query, placementFilter)) {
        return;
      }

      matchIds[row.entry.id] = true;
      includeIds[row.entry.id] = true;
      cursor = row.entry;

      while (cursor && cursor.parentKey) {
        parent = byKey[cursor.parentKey];
        if (!parent || seen[parent.id]) {
          return;
        }

        if (rowIds[parent.id]) {
          includeIds[parent.id] = true;
          contextIds[parent.id] = true;
        }

        seen[parent.id] = true;
        cursor = parent;
      }
    });

    return (model.rows || []).filter(function (row) {
      return includeIds[row.entry.id];
    }).map(function (row) {
      return makeTreeRow(row, {
        isSearchMode: true,
        matchIds: matchIds,
        contextIds: contextIds
      });
    });
  }

  function visibleRowIdMapForModel(model) {
    var ids = {};
    expandedRowsForModel(model).forEach(function (row) {
      ids[row.entry.id] = true;
    });
    return ids;
  }

  function collapsedAncestorForEntry(entry, model) {
    var byKey = entriesByKey();
    var modelRowIds = {};
    var cursor = entry;
    var parent;
    var result = null;
    var seen = {};

    (model.rows || []).forEach(function (row) {
      modelRowIds[row.entry.id] = true;
    });

    while (cursor && cursor.parentKey) {
      parent = byKey[cursor.parentKey];
      if (!parent || seen[parent.id]) {
        return result;
      }

      if (modelRowIds[parent.id] && state.collapsedEntryIds[parent.id]) {
        result = parent;
      }

      seen[parent.id] = true;
      cursor = parent;
    }

    return result;
  }

  function selectedRows() {
    var model = ensureSelection();
    var query = currentSearchQuery();
    var placementFilter = currentPlacementFilter();

    if (!model) {
      return [];
    }

    if (query || placementFilter !== "all") {
      return filteredRowsForModel(model, query, placementFilter);
    }

    return expandedRowsForModel(model);
  }

  function setStatus(statusOrState, message) {
    var statusState = typeof statusOrState === "object"
      ? statusOrState
      : { status: statusOrState || "idle", message: message || "" };
    var status = statusState.status || "idle";
    var banner = byId("state-banner");

    if (banner) {
      banner.setAttribute("data-tone", status);
    }

    setText("state-title", STATUS_TITLES[status] || "Status");
    setText("state-message", sourceText(statusState.message || ""));
    if (projectSetupActive()) {
      state.setupFeedback = { message: statusState.message || "", error: status === "error" };
      renderProjectSetup();
    }
  }

  function confirmDiscardChanges(message) {
    if (!state.dirty) {
      return true;
    }
    return globalScope.confirm(message || "Discard unsaved keynote edits?");
  }

  function setDirty(isDirty) {
    var nextDirty = Boolean(isDirty);
    var didChange = state.dirty !== nextDirty;
    var dirtyElement = byId("dirty-state");

    state.dirty = nextDirty;
    setText(dirtyElement, state.dirty ? "UNSAVED CHANGES" : "NO CHANGES");
    if (dirtyElement) {
      dirtyElement.setAttribute("data-dirty", state.dirty ? "true" : "false");
    }
    renderSaveState();

    if (didChange && hasWebViewBridge()) {
      postWebViewMessage({ type: "dirtyStateChanged", dirty: state.dirty });
    }
  }

  function markDirty() {
    state.allowNextLoad = false;
    setDirty(true);
  }

  function cloneHistoryValue(value, fallback) {
    if (value === undefined || value === null) {
      return fallback;
    }
    return JSON.parse(JSON.stringify(value));
  }

  function captureEditorState() {
    return {
      entries: cloneHistoryValue(state.entries, []),
      selectedDivisionId: state.selectedDivisionId,
      selectedNoteId: state.selectedNoteId,
      selectedId: state.selectedId,
      collapsedEntryIds: cloneHistoryValue(state.collapsedEntryIds, {}),
      modelIssueResolutions: cloneHistoryValue(state.modelIssueResolutions, {}),
      reviewedModelHealthSignature: state.reviewedModelHealthSignature
    };
  }

  function historyContentSignature(snapshot) {
    var resolutions = snapshot.modelIssueResolutions || {};
    var orderedResolutions = {};

    Object.keys(resolutions).sort().forEach(function (key) {
      orderedResolutions[key] = resolutions[key];
    });

    return JSON.stringify({
      entries: (snapshot.entries || []).map(function (entry) {
        return {
          id: text(entry.id),
          key: text(entry.key),
          text: text(entry.text),
          parentKey: text(entry.parentKey),
          lineNumber: entry.lineNumber || null
        };
      }),
      modelIssueResolutions: orderedResolutions
    });
  }

  function historyStatesEqual(first, second) {
    return historyContentSignature(first) === historyContentSignature(second);
  }

  function updateDirtyFromEditorState() {
    state.allowNextLoad = false;
    setDirty(historyContentSignature(captureEditorState()) !== state.historyBaselineSignature);
  }

  function trimHistoryStack(stack) {
    while (stack.length > HISTORY_LIMIT) {
      stack.shift();
    }
  }

  function historyLabelForField(fieldName) {
    if (fieldName === "key") {
      return "Edit keynote key";
    }
    if (fieldName === "parentKey") {
      return "Edit keynote parent";
    }
    return "Edit keynote text";
  }

  function renderHistoryState() {
    var undoButton = byId("undo-change");
    var redoButton = byId("redo-change");
    var activeEdit = state.activeFieldEdit;
    var undoItem = state.undoHistory[state.undoHistory.length - 1];
    var redoItem = state.redoHistory[state.redoHistory.length - 1];
    var undoLabel = activeEdit && activeEdit.changed
      ? activeEdit.label
      : (undoItem && undoItem.label);
    var redoLabel = redoItem && redoItem.label;

    if (undoButton) {
      undoButton.disabled = state.saving || state.storageBusy || !undoLabel;
      undoButton.setAttribute("title", undoLabel ? "Undo " + undoLabel : "Nothing to undo");
      undoButton.setAttribute("aria-label", undoLabel ? "Undo " + undoLabel : "Nothing to undo");
    }
    if (redoButton) {
      redoButton.disabled = state.saving || state.storageBusy || !redoLabel;
      redoButton.setAttribute("title", redoLabel ? "Redo " + redoLabel : "Nothing to redo");
      redoButton.setAttribute("aria-label", redoLabel ? "Redo " + redoLabel : "Nothing to redo");
    }
  }

  function resetHistory() {
    state.undoHistory = [];
    state.redoHistory = [];
    state.activeFieldEdit = null;
    state.historyBaselineSignature = historyContentSignature(captureEditorState());
    renderHistoryState();
  }

  function commitHistorySnapshot(label, beforeState) {
    var afterState = captureEditorState();

    if (!beforeState || historyStatesEqual(beforeState, afterState)) {
      updateDirtyFromEditorState();
      renderHistoryState();
      return false;
    }

    state.undoHistory.push({
      label: label || "Change",
      snapshot: beforeState
    });
    trimHistoryStack(state.undoHistory);
    state.redoHistory = [];
    updateDirtyFromEditorState();
    renderHistoryState();
    return true;
  }

  function finishActiveFieldEdit() {
    var activeEdit = state.activeFieldEdit;

    state.activeFieldEdit = null;
    if (!activeEdit || !activeEdit.changed) {
      renderHistoryState();
      return false;
    }
    return commitHistorySnapshot(activeEdit.label, activeEdit.snapshot);
  }

  function beginFieldEdit(entryId, fieldName) {
    var activeEdit = state.activeFieldEdit;

    if (
      activeEdit &&
      activeEdit.entryId === entryId &&
      activeEdit.fieldName === fieldName
    ) {
      return;
    }

    finishActiveFieldEdit();
    state.activeFieldEdit = {
      entryId: entryId,
      fieldName: fieldName,
      label: historyLabelForField(fieldName),
      snapshot: captureEditorState(),
      changed: false
    };
    renderHistoryState();
  }

  function noteFieldEditMutation(entryId, fieldName) {
    var activeEdit = state.activeFieldEdit;

    if (
      !activeEdit ||
      activeEdit.entryId !== entryId ||
      activeEdit.fieldName !== fieldName
    ) {
      beginFieldEdit(entryId, fieldName);
      activeEdit = state.activeFieldEdit;
    }

    if (activeEdit && !activeEdit.changed) {
      activeEdit.changed = true;
      state.redoHistory = [];
    }
    renderHistoryState();
  }

  function beginHistoryMutation() {
    finishActiveFieldEdit();
    return captureEditorState();
  }

  function completeHistoryMutation(label, beforeState) {
    return commitHistorySnapshot(label, beforeState);
  }

  function restoreEditorState(snapshot) {
    state.entries = cloneHistoryValue(snapshot.entries, []);
    state.selectedDivisionId = snapshot.selectedDivisionId;
    state.selectedNoteId = snapshot.selectedNoteId;
    state.selectedId = snapshot.selectedId;
    state.collapsedEntryIds = cloneHistoryValue(snapshot.collapsedEntryIds, {});
    state.modelIssueResolutions = cloneHistoryValue(snapshot.modelIssueResolutions, {});
    state.reviewedModelHealthSignature = text(snapshot.reviewedModelHealthSignature);
    ensureSelection();
    updateDirtyFromEditorState();
    renderAll();
    syncLocalEditClaims();
  }

  function undoEditorChange() {
    if (state.storageBusy || state.saving) { return; }
    var item;
    var currentState;

    if (state.saving) {
      return;
    }

    finishActiveFieldEdit();
    item = state.undoHistory.pop();
    if (!item) {
      renderHistoryState();
      return;
    }

    currentState = captureEditorState();
    state.redoHistory.push({ label: item.label, snapshot: currentState });
    trimHistoryStack(state.redoHistory);
    restoreEditorState(item.snapshot);
    setStatus({ status: "ready", message: "Undid " + item.label + "." });
  }

  function redoEditorChange() {
    if (state.storageBusy || state.saving) { return; }
    var item;
    var currentState;

    if (state.saving) {
      return;
    }

    finishActiveFieldEdit();
    item = state.redoHistory.pop();
    if (!item) {
      renderHistoryState();
      return;
    }

    currentState = captureEditorState();
    state.undoHistory.push({ label: item.label, snapshot: currentState });
    trimHistoryStack(state.undoHistory);
    restoreEditorState(item.snapshot);
    setStatus({ status: "ready", message: "Redid " + item.label + "." });
  }

  function renderMeta() {
    var payload = state.payload || {};
    var workspace = document.querySelector(".workspace");
    if (workspace) { workspace.inert = Boolean(state.saving || state.storageBusy); }
    var createFile = byId("create-keynote-file");
    var familyButton = byId("sync-annotation-family");
    if (familyButton) {
      familyButton.hidden = !isAnnotationOnly();
      familyButton.disabled = state.saving || state.storageBusy || state.familySyncing || state.dirty || !state.dbReady;
    }
    if (byId("keynote-file-strip")) { byId("keynote-file-strip").hidden = !familyButton || familyButton.hidden; }
    var busy = state.storageBusy || state.saving || state.familySyncing || state.dbInitializing || state.analyticsCollecting;
    renderStorageModeControls();
    var associationDisabled = Boolean(busy || projectSetupActive() || !(payload.supabase || {}).configured);
    if (byId("change-keynote-library")) { byId("change-keynote-library").disabled = associationDisabled; }
    if (byId("fork-keynote-library")) { byId("fork-keynote-library").disabled = associationDisabled || !payload.libraryId; }
    if (createFile) {
      createFile.disabled = Boolean(busy || projectSetupActive());
      createFile.textContent = isAnnotationOnly() ? "Export Library to Text File" : "Create Text File";
    }
    setText("create-keynote-file-help", isAnnotationOnly()
      ? "Export all saved keynotes, assign the file in Revit, and switch to Text File mode."
      : "Create and assign a new file from the division template.");
    var configureButton = byId("configure-supabase");
    if (configureButton) {
      configureButton.disabled = Boolean(busy);
    }
    ["supabase-project-url", "supabase-publishable-key"].forEach(function (id) {
      if (byId(id)) { byId(id).disabled = Boolean(busy); }
    });
    setText("doc-title", payload.docTitle || "No Revit document");
    setText("keynote-path", payload.displayPath || payload.keynotePath || "No keynote file loaded");
    setText("encoding-label", isAnnotationOnly() ? "Supabase library" : (payload.encoding || "-"));
    setText("entry-count", formatNumber(state.entries.length));
    if (byId("refresh-data")) { byId("refresh-data").disabled = Boolean(busy); }
    renderKeynoteRecovery();
    renderProjectSetup();
  }

  function renderDivisions() {
    var list = byId("division-list");
    var query = trim(byId("search-input") ? byId("search-input").value : "").toLowerCase();
    var models = getDivisionModels().filter(function (model) {
      return divisionMatchesQuery(model, query);
    });
    var selectedModel = selectedDivisionModel();

    if (!list) {
      return;
    }

    clearElement(list);
    setText("filter-summary", formatNumber(models.length) + " divisions");

    if (!models.length) {
      var empty = document.createElement("div");
      empty.className = "empty-cell";
      empty.textContent = state.entries.length ? "No divisions match the search." : "No divisions loaded.";
      list.appendChild(empty);
      return;
    }

    models.forEach(function (model) {
      var item = document.createElement("div");
      var copy = document.createElement("span");
      var title = document.createElement("strong");
      var subtitle = document.createElement("span");
      var badge = document.createElement("span");
      var actionControls = document.createElement("span");
      var menuButton;
      var isSelected = selectedModel && model.id === selectedModel.id;
      var claimTitle = model.entry ? editClaimTitle(model.entry) : "";

      item.className = "list-group-item list-group-item-action division-row" +
        (isSelected ? " active is-selected" : "") +
        (claimTitle ? " is-claimed" : "");
      item.setAttribute("role", "option");
      item.setAttribute("aria-selected", isSelected ? "true" : "false");
      item.setAttribute("data-entry-id", model.id);
      item.setAttribute("title", claimTitle || (model.title + " - " + model.text));
      item.tabIndex = -1;

      copy.className = "division-row-copy";
      title.textContent = model.title;
      appendPlacedKeyBadge(title, model.entry ? model.entry.key : "");
      subtitle.textContent = model.text || "Untitled division";
      badge.className = "badge rounded-pill division-note-badge";
      badge.textContent = formatNumber(model.rows.length);
      badge.setAttribute("aria-label", formatNumber(model.rows.length) + (model.rows.length === 1 ? " note" : " notes"));
      actionControls.className = "division-row-actions";

      copy.appendChild(title);
      copy.appendChild(subtitle);
      item.appendChild(copy);
      actionControls.appendChild(badge);
      if (model.entry) {
        menuButton = document.createElement("button");
        menuButton.type = "button";
        menuButton.className = "division-more-button";
        menuButton.appendChild(createEllipsisVerticalIcon());
        menuButton.setAttribute("aria-label", "More actions for parent " + (model.entry.key || "new parent"));
        menuButton.setAttribute("aria-haspopup", "menu");
        menuButton.setAttribute("aria-expanded", "false");
        menuButton.setAttribute("title", "More parent actions");
        menuButton.addEventListener("click", function (event) {
          event.preventDefault();
          event.stopPropagation();
          openParentActionMenu(model.entry, menuButton, false);
        });
        actionControls.appendChild(menuButton);
      }
      item.appendChild(actionControls);
      item.addEventListener("click", function () {
        selectDivision(model.id);
      });

      list.appendChild(item);
    });
  }

  function renderDivisionSelect() {
    var toggle = byId("division-select-toggle");
    var menu = byId("division-select-menu");
    var models = getDivisionModels();
    var selectedModel = selectedDivisionModel();

    if (!toggle || !menu) {
      return;
    }

    toggle.disabled = !models.length;
    toggle.setAttribute(
      "aria-label",
      selectedModel ? "Select division, current " + selectedModel.title : "Select division"
    );

    clearElement(menu);
    models.forEach(function (model) {
      var item = document.createElement("li");
      var button = document.createElement("button");
      var label = document.createElement("span");
      var isSelected = selectedModel && model.id === selectedModel.id;
      var claimTitle = model.entry ? editClaimTitle(model.entry) : "";

      button.type = "button";
      button.className = "dropdown-item" + (isSelected ? " active" : "") + (claimTitle ? " is-claimed" : "");
      button.setAttribute("data-division-id", model.id);
      button.setAttribute("title", claimTitle || (model.title + " - " + model.text));
      if (isSelected) {
        button.setAttribute("aria-current", "true");
      }
      label.textContent = model.title + " - " + model.text;
      button.appendChild(label);
      appendPlacedKeyBadge(button, model.entry ? model.entry.key : "");

      item.appendChild(button);
      menu.appendChild(item);
    });
  }

  function renderDivisionHeader() {
    var model = selectedDivisionModel();
    var keyInput = byId("division-key-input");
    var textInput = byId("division-text-input");
    var menuButton = byId("division-more-button");
    var hasEntry = Boolean(model && model.entry);
    var claimTitle = hasEntry ? editClaimTitle(model.entry) : "";
    var safeMode = isModelSafeModeActive();
    var card = document.querySelector(".selected-division-card");
    var keyField = document.querySelector(".division-key-field");
    if (keyField) {
      clearKeyUsageBadges(keyField);
    }

    if (card) {
      card.classList.toggle("is-claimed", Boolean(claimTitle));
      card.setAttribute("title", claimTitle || "");
    }

    if (keyInput) {
      keyInput.disabled = safeMode || !hasEntry || Boolean(claimTitle);
      lockKeyInput(keyInput);
      keyInput.value = hasEntry ? model.entry.key : "UNGROUPED";
      keyInput.setAttribute("title", safeMode ? "Review model issues before editing." : (claimTitle || "Double-click to edit division key"));
    }
    if (keyField && hasEntry) {
      appendPlacedKeyBadge(keyField, model.entry.key);
    }
    if (textInput) {
      textInput.disabled = safeMode || !hasEntry || Boolean(claimTitle);
      textInput.value = hasEntry ? model.entry.text : "Keynotes without a root division";
      textInput.setAttribute("title", safeMode ? "Review model issues before editing." : (claimTitle || ""));
    }
    if (menuButton) {
      menuButton.disabled = !hasEntry;
      menuButton.setAttribute(
        "aria-label",
        hasEntry ? "More actions for parent " + (model.entry.key || "new parent") : "No parent actions available"
      );
    }
  }

  function lockKeyInput(input) {
    if (!input) {
      return;
    }

    input.readOnly = true;
    input.setAttribute("aria-readonly", "true");
    input.classList.remove("is-key-editing");
  }

  function unlockKeyInput(input) {
    if (!input || input.disabled) {
      return;
    }

    input.readOnly = false;
    input.setAttribute("aria-readonly", "false");
    input.classList.add("is-key-editing");
    input.focus();
    if (typeof input.select === "function") {
      input.select();
    }
  }

  function createPlaceKeynoteIcon() {
    var svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    var path = document.createElementNS("http://www.w3.org/2000/svg", "path");

    svg.setAttribute("class", "bi bi-arrow-right-square-fill");
    svg.setAttribute("viewBox", "0 0 16 16");
    svg.setAttribute("fill", "currentColor");
    svg.setAttribute("focusable", "false");
    svg.setAttribute("aria-hidden", "true");
    path.setAttribute("d", "M0 14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V2a2 2 0 0 0-2-2H2a2 2 0 0 0-2 2zm4.5-6.5h5.793L8.146 5.354a.5.5 0 1 1 .708-.708l3 3a.5.5 0 0 1 0 .708l-3 3a.5.5 0 0 1-.708-.708L10.293 8.5H4.5a.5.5 0 0 1 0-1");
    svg.appendChild(path);
    return svg;
  }

  function createEllipsisVerticalIcon() {
    var svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");

    svg.setAttribute("class", "lucide lucide-ellipsis-vertical");
    svg.setAttribute("viewBox", "0 0 24 24");
    svg.setAttribute("fill", "none");
    svg.setAttribute("stroke", "currentColor");
    svg.setAttribute("stroke-width", "2");
    svg.setAttribute("stroke-linecap", "round");
    svg.setAttribute("stroke-linejoin", "round");
    svg.setAttribute("focusable", "false");
    svg.setAttribute("aria-hidden", "true");

    [5, 12, 19].forEach(function (cy) {
      var circle = document.createElementNS("http://www.w3.org/2000/svg", "circle");
      circle.setAttribute("cx", "12");
      circle.setAttribute("cy", String(cy));
      circle.setAttribute("r", "1");
      svg.appendChild(circle);
    });
    return svg;
  }

  function closeRowActionMenu(restoreFocus) {
    var trigger;

    if (!activeRowActionMenu) {
      return;
    }

    trigger = activeRowActionMenu.trigger;
    if (trigger) {
      trigger.setAttribute("aria-expanded", "false");
    }
    if (activeRowActionMenu.element && activeRowActionMenu.element.parentNode) {
      activeRowActionMenu.element.parentNode.removeChild(activeRowActionMenu.element);
    }
    activeRowActionMenu = null;

    if (restoreFocus && trigger && document.documentElement.contains(trigger)) {
      trigger.focus();
    }
  }

  function positionRowActionMenu(menu, trigger) {
    var triggerRect;
    var menuRect;
    var left;
    var top;
    var viewportPadding = 8;

    if (!menu || !trigger) {
      return;
    }

    menu.style.visibility = "hidden";
    menu.style.left = "0px";
    menu.style.top = "0px";
    triggerRect = trigger.getBoundingClientRect();
    menuRect = menu.getBoundingClientRect();
    left = triggerRect.right - menuRect.width;
    top = triggerRect.bottom + 4;

    if (left < viewportPadding) {
      left = viewportPadding;
    }
    if (left + menuRect.width > globalScope.innerWidth - viewportPadding) {
      left = globalScope.innerWidth - menuRect.width - viewportPadding;
    }
    if (top + menuRect.height > globalScope.innerHeight - viewportPadding) {
      top = triggerRect.top - menuRect.height - 4;
    }
    if (top < viewportPadding) {
      top = viewportPadding;
    }

    menu.style.left = Math.round(left) + "px";
    menu.style.top = Math.round(top) + "px";
    menu.style.visibility = "visible";
  }

  function createRowActionButton(label, handler, options) {
    var button = document.createElement("button");

    options = options || {};
    button.type = "button";
    button.className = 
    "row-action-menu-item" + 
    (options.danger ? " is-danger" : "") + 
    (options.addition ? " is-addition" : "");
    button.textContent = label;
    button.setAttribute("role", "menuitem");
    button.disabled = Boolean(options.disabled);
    if (options.title) {
      button.setAttribute("title", options.title);
    }
    button.addEventListener("click", function (event) {
      event.preventDefault();
      event.stopPropagation();
      if (button.disabled) {
        return;
      }
      handler();
    });
    return button;
  }

  function copyNoteText(entry) {
    var noteText = text(entry && entry.text);
    var clipboard = globalScope.navigator && globalScope.navigator.clipboard;
    var copyPromise;

    function fallbackCopy() {
      var textarea = document.createElement("textarea");
      var copied;

      textarea.value = noteText;
      textarea.setAttribute("readonly", "readonly");
      textarea.className = "clipboard-copy-source";
      document.body.appendChild(textarea);
      textarea.select();
      copied = document.execCommand && document.execCommand("copy");
      document.body.removeChild(textarea);
      if (!copied) {
        throw new Error("Clipboard copy was not available.");
      }
    }

    closeRowActionMenu(false);
    try {
      copyPromise = clipboard && typeof clipboard.writeText === "function"
        ? clipboard.writeText(noteText)
        : Promise.resolve().then(fallbackCopy);
      copyPromise.then(function () {
        setStatus({
          status: "ready",
          message: "Copied text for keynote '" + (entry.key || "new keynote") + "'."
        });
      }).catch(function () {
        try {
          fallbackCopy();
          setStatus({
            status: "ready",
            message: "Copied text for keynote '" + (entry.key || "new keynote") + "'."
          });
        } catch (ignore) {
          setStatus({ status: "error", message: "Could not copy the keynote text to the clipboard." });
        }
      });
    } catch (ignore) {
      setStatus({ status: "error", message: "Could not copy the keynote text to the clipboard." });
    }
  }

  function renderMoveToDivisionMenu(menu, entry, trigger) {
    var heading = document.createElement("div");
    var currentRoot = rootAncestorFor(entry);
    var roots = rootEntries();

    clearElement(menu);
    menu.classList.add("is-division-picker");
    menu.appendChild(createRowActionButton("Back", function () {
      renderRowActionMenuContent(menu, entry, trigger);
    }));

    heading.className = "row-action-menu-heading";
    heading.textContent = "Move Note to Division";
    menu.appendChild(heading);

    roots.forEach(function (division) {
      var isDirectParent = trim(entry.parentKey) === trim(division.key);
      var isCurrentDivision = currentRoot && currentRoot.id === division.id;
      var label = divisionTitle(division) + " - " + (division.text || "Untitled division");
      if (isCurrentDivision) {
        label += " (current)";
      }
      menu.appendChild(createRowActionButton(label, function () {
        closeRowActionMenu(false);
        moveNoteToDivision(entry, division);
      }, {
        disabled: isDirectParent,
        title: isDirectParent ? "This note is already directly under this division." : ""
      }));
    });

    if (!roots.length) {
      heading = document.createElement("div");
      heading.className = "row-action-menu-empty";
      heading.textContent = "No divisions are available.";
      menu.appendChild(heading);
    }

    positionRowActionMenu(menu, trigger);
    if (menu.querySelector(".row-action-menu-item:not(:disabled)")) {
      menu.querySelector(".row-action-menu-item:not(:disabled)").focus();
    }
  }

  function renderRowActionMenuContent(menu, entry, trigger) {
    var safeMode = isModelSafeModeActive();
    var claimed = isEntryRemotelyClaimed(entry);
    var parentKey = trim(entry && entry.parentKey);
    var sequenceParent = parentKey ? entriesByKey()[parentKey] || null : null;
    var sequenceParentClaimed = sequenceParent && isEntryRemotelyClaimed(sequenceParent);
    var editingDisabled = safeMode || claimed;
    var sequenceDisabled = safeMode || !sequenceParent || sequenceParentClaimed;
    var disabledTitle = safeMode
      ? "Review model issues before editing."
      : (claimed ? editClaimTitle(entry) : "");
    var sequenceDisabledTitle = safeMode
      ? "Review model issues before editing."
      : (sequenceParentClaimed
        ? editClaimTitle(sequenceParent)
        : (!sequenceParent ? "This keynote does not have a valid parent." : ""));

    clearElement(menu);
    menu.classList.remove("is-division-picker");
    menu.appendChild(createRowActionButton("Copy Text", function () {
      copyNoteText(entry);
    }));
    menu.appendChild(createRowActionButton("Delete Note", function () {
      closeRowActionMenu(false);
      deleteEntry(entry);
    }, { disabled: editingDisabled, title: disabledTitle, danger: true }));
    menu.appendChild(createRowActionButton("Move Note to Division", function () {
      renderMoveToDivisionMenu(menu, entry, trigger);
    }, { disabled: editingDisabled, title: disabledTitle }));
    menu.appendChild(createRowActionButton("Promote to Parent", function () {
      closeRowActionMenu(false);
      promoteNoteToParent(entry);
    }, { disabled: editingDisabled, title: disabledTitle }));
    menu.appendChild(createRowActionButton("Add Note in Sequence", function () {
      closeRowActionMenu(false);
      addNoteInSequenceForEntry(entry);
    }, { disabled: sequenceDisabled, title: sequenceDisabledTitle, addition: true }));
    menu.appendChild(createRowActionButton("UPPER CASE", function () {
      closeRowActionMenu(false);
      uppercaseNoteText(entry);
    }, { disabled: editingDisabled, title: disabledTitle }));
    positionRowActionMenu(menu, trigger);
    if (menu.querySelector(".row-action-menu-item:not(:disabled)")) {
      menu.querySelector(".row-action-menu-item:not(:disabled)").focus();
    }
  }

  function openRowActionMenu(entry, trigger) {
    var menu;

    if (
      activeRowActionMenu &&
      activeRowActionMenu.entryId === entry.id &&
      activeRowActionMenu.menuKind === "note"
    ) {
      closeRowActionMenu(true);
      return;
    }

    closeRowActionMenu(false);
    selectNote(entry.id, false);
    menu = document.createElement("div");
    menu.className = "row-action-menu";
    menu.id = "row-action-menu";
    menu.setAttribute("role", "menu");
    menu.setAttribute("aria-label", "Actions for keynote " + (entry.key || "new keynote"));
    menu.addEventListener("click", function (event) {
      event.stopPropagation();
    });
    document.body.appendChild(menu);
    activeRowActionMenu = {
      element: menu,
      entryId: entry.id,
      menuKind: "note",
      trigger: trigger
    };
    trigger.setAttribute("aria-expanded", "true");
    trigger.setAttribute("aria-controls", menu.id);
    renderRowActionMenuContent(menu, entry, trigger);
  }

  function descendantEntriesFor(entry) {
    if (!entry) {
      return [];
    }
    return state.entries.filter(function (candidate) {
      return entryIsDescendantOf(candidate, entry);
    });
  }

  function directChildEntriesFor(entry) {
    var parentKey = trim(entry && entry.key);
    return state.entries.filter(function (candidate) {
      return trim(candidate.parentKey) === parentKey;
    });
  }

  function firstRemotelyClaimedEntry(entries) {
    var index;
    for (index = 0; index < entries.length; index += 1) {
      if (isEntryRemotelyClaimed(entries[index])) {
        return entries[index];
      }
    }
    return null;
  }

  function renderParentDestinationMenu(menu, entry, trigger, mode) {
    var heading = document.createElement("div");
    var roots = rootEntries().filter(function (candidate) {
      return candidate.id !== entry.id;
    });
    var isDeleteMove = mode === "deleteMove";

    clearElement(menu);
    menu.classList.add("is-division-picker");
    menu.appendChild(createRowActionButton("Back", function () {
      if (isDeleteMove) {
        renderDeleteParentMenu(menu, entry, trigger);
      } else {
        renderParentActionMenuContent(menu, entry, trigger);
      }
    }));

    heading.className = "row-action-menu-heading";
    heading.textContent = isDeleteMove ? "Move Subnotes to Parent" : "Demote Under Parent";
    menu.appendChild(heading);

    roots.forEach(function (destination) {
      var label = divisionTitle(destination) + " - " + (destination.text || "Untitled division");
      menu.appendChild(createRowActionButton(label, function () {
        closeRowActionMenu(false);
        if (isDeleteMove) {
          deleteParentAndMoveSubnotes(entry, destination);
        } else {
          demoteParentToNote(entry, destination);
        }
      }));
    });

    if (!roots.length) {
      heading = document.createElement("div");
      heading.className = "row-action-menu-empty";
      heading.textContent = "Create another parent before using this action.";
      menu.appendChild(heading);
    }

    positionRowActionMenu(menu, trigger);
    if (menu.querySelector(".row-action-menu-item:not(:disabled)")) {
      menu.querySelector(".row-action-menu-item:not(:disabled)").focus();
    }
  }

  function renderDeleteParentMenu(menu, entry, trigger) {
    var descendants = descendantEntriesFor(entry);
    var directChildren = directChildEntriesFor(entry);
    var safeMode = isModelSafeModeActive();
    var deleteAllClaimedEntry = firstRemotelyClaimedEntry([entry].concat(descendants));
    var moveClaimedEntry = firstRemotelyClaimedEntry([entry].concat(directChildren));
    var alternateParentCount = rootEntries().filter(function (candidate) {
      return candidate.id !== entry.id;
    }).length;
    var heading = document.createElement("div");
    var summary = document.createElement("div");
    var deleteLabel = descendants.length
      ? "Delete Parent + All " + formatNumber(descendants.length) + " Subnotes"
      : "Delete Parent";
    var deleteDisabledTitle = safeMode
      ? "Review model issues before editing."
      : (deleteAllClaimedEntry ? editClaimTitle(deleteAllClaimedEntry) : "");
    var moveDisabledTitle = safeMode
      ? "Review model issues before editing."
      : (moveClaimedEntry
        ? editClaimTitle(moveClaimedEntry)
        : (!alternateParentCount ? "Create another parent before moving these subnotes." : ""));

    clearElement(menu);
    menu.classList.remove("is-division-picker");
    menu.appendChild(createRowActionButton("Back", function () {
      renderParentActionMenuContent(menu, entry, trigger);
    }));

    heading.className = "row-action-menu-heading";
    heading.textContent = "Delete Parent " + (entry.key || "");
    menu.appendChild(heading);

    summary.className = "row-action-menu-summary";
    summary.textContent = descendants.length
      ? "Choose whether to delete every subnote or move them before deleting this parent."
      : "This parent has no subnotes.";
    menu.appendChild(summary);

    menu.appendChild(createRowActionButton(deleteLabel, function () {
      closeRowActionMenu(false);
      deleteParentAndSubnotes(entry);
    }, {
      disabled: safeMode || Boolean(deleteAllClaimedEntry),
      title: deleteDisabledTitle,
      danger: true
    }));

    if (descendants.length) {
      menu.appendChild(createRowActionButton("Move Subnotes to Another Parent", function () {
        renderParentDestinationMenu(menu, entry, trigger, "deleteMove");
      }, {
        disabled: safeMode || Boolean(moveClaimedEntry) || !alternateParentCount,
        title: moveDisabledTitle
      }));
    }

    positionRowActionMenu(menu, trigger);
    if (menu.querySelector(".row-action-menu-item:not(:disabled)")) {
      menu.querySelector(".row-action-menu-item:not(:disabled)").focus();
    }
  }

  function renderParentActionMenuContent(menu, entry, trigger) {
    var safeMode = isModelSafeModeActive();
    var claimed = isEntryRemotelyClaimed(entry);
    var editingDisabled = safeMode || claimed;
    var alternateParentCount = rootEntries().filter(function (candidate) {
      return candidate.id !== entry.id;
    }).length;
    var disabledTitle = safeMode
      ? "Review model issues before editing."
      : (claimed ? editClaimTitle(entry) : "");

    clearElement(menu);
    menu.classList.remove("is-division-picker");
    menu.appendChild(createRowActionButton("Copy Text", function () {
      copyNoteText(entry);
    }));
    menu.appendChild(createRowActionButton("Demote to a Note", function () {
      renderParentDestinationMenu(menu, entry, trigger, "demote");
    }, {
      disabled: editingDisabled || !alternateParentCount,
      title: disabledTitle || (!alternateParentCount ? "Create another parent before demoting this parent." : "")
    }));
    menu.appendChild(createRowActionButton("Delete Parent", function () {
      renderDeleteParentMenu(menu, entry, trigger);
    }, { disabled: editingDisabled, title: disabledTitle, danger: true }));
    positionRowActionMenu(menu, trigger);
    if (menu.querySelector(".row-action-menu-item:not(:disabled)")) {
      menu.querySelector(".row-action-menu-item:not(:disabled)").focus();
    }
  }

  function openParentActionMenu(entry, trigger, showDeleteOptions) {
    var menu;

    if (!entry || trim(entry.parentKey)) {
      return;
    }
    if (
      activeRowActionMenu &&
      activeRowActionMenu.entryId === entry.id &&
      activeRowActionMenu.menuKind === "parent"
    ) {
      closeRowActionMenu(true);
      return;
    }

    closeRowActionMenu(false);
    menu = document.createElement("div");
    menu.className = "row-action-menu";
    menu.id = "parent-action-menu";
    menu.setAttribute("role", "menu");
    menu.setAttribute("aria-label", "Actions for parent " + (entry.key || "new parent"));
    menu.addEventListener("click", function (event) {
      event.stopPropagation();
    });
    document.body.appendChild(menu);
    activeRowActionMenu = {
      element: menu,
      entryId: entry.id,
      menuKind: "parent",
      trigger: trigger
    };
    trigger.setAttribute("aria-expanded", "true");
    trigger.setAttribute("aria-controls", menu.id);
    if (showDeleteOptions) {
      renderDeleteParentMenu(menu, entry, trigger);
    } else {
      renderParentActionMenuContent(menu, entry, trigger);
    }
  }

  function placementModeLabel() {
    return state.placementMode === "genericAnnotation" ? "Generic Annotation keynote" : "User Keynote";
  }

  function syncPlacementModeControl() {
    var placementModeControl = byId("placement-mode-control");
    var placementModeButton = byId("placement-mode-button");
    var placementModeMenu = byId("placement-mode-menu");
    var modeLabel = state.placementMode === "genericAnnotation" ? "Generic Annotation" : "User Keynote";

    if (placementModeControl) {
      placementModeControl.setAttribute("data-placement-mode", state.placementMode);
    }
    if (placementModeButton) {
      placementModeButton.textContent = modeLabel;
      placementModeButton.setAttribute("aria-label", "Placement mode: " + modeLabel + ". Select placement mode");
    }
    if (placementModeMenu) {
      Array.prototype.forEach.call(placementModeMenu.querySelectorAll("[data-placement-mode]"), function (option) {
        option.disabled = isAnnotationOnly() && option.getAttribute("data-placement-mode") === "userKeynote";
        var isSelected = option.getAttribute("data-placement-mode") === state.placementMode;
        option.classList.toggle("active", isSelected);
        if (isSelected) {
          option.setAttribute("aria-current", "true");
        } else {
          option.removeAttribute("aria-current");
        }
      });
    }
  }

  function syncPlacementFilterSelect() {
    var placementFilterSelect = byId("placement-filter-select");
    if (placementFilterSelect) {
      placementFilterSelect.value = currentPlacementFilter();
    }
  }

  function setPlacementMode(value) {
    state.placementMode = isAnnotationOnly() ? "genericAnnotation" : normalizePlacementMode(value);
    if (state.payload) {
      state.payload.preferences = state.payload.preferences || {};
      state.payload.preferences.placementMode = state.placementMode;
    }
    syncPlacementModeControl();
  }

  function setPlacementFilter(value) {
    state.placementFilter = normalizePlacementFilter(value);
    syncPlacementFilterSelect();
  }

  function entryCanPlaceKeynote(entry) {
    var baselineEntry = findBaselineEntry(entry);
    var key = trim(entry && entry.key);

    return Boolean(
      key &&
      !state.storageBusy && !state.saving && (!isAnnotationOnly() || state.dbReady) &&
      baselineEntry &&
      entryFieldsEqual(entry, baselineEntry) &&
      remoteSnapshotAllowsPlacement(entry)
    );
  }

  function remoteSnapshotAllowsPlacement(entry) {
    var remoteSnapshot = currentRemoteEntrySnapshot();
    var key = trim(entry && entry.key);
    var dbId = text(entry && entry.dbId);
    var remoteEntry;

    if (!key) {
      return true;
    }
    if (state.remoteEntriesPending && !remoteSnapshot) {
      return false;
    }
    if (!remoteSnapshot) {
      return true;
    }

    if (dbId) {
      remoteEntry = indexEntriesByDbId(remoteSnapshot.entries)[dbId];
      return Boolean(remoteEntry && trim(remoteEntry.key) === key);
    }

    return Boolean(indexEntriesByKey(remoteSnapshot.entries)[key]);
  }

  function placementBlockedByRemoteDelete(entry) {
    return Boolean(
      state.remoteEntriesPending &&
      entry &&
      trim(entry.key) &&
      !remoteSnapshotAllowsPlacement(entry)
    );
  }

  function placeKeynote(entry) {
    var key = trim(entry && entry.key);
    var messageType = state.placementMode === "genericAnnotation"
      ? "placeGenericAnnotation"
      : "placeUserKeynote";
    var label = placementModeLabel();

    if (!entry) {
      return;
    }

    selectNote(entry.id, false);

    if (blockForSafeMode("Placement")) {
      return;
    }

    if (!key) {
      setStatus({
        status: "warning",
        message: "Save this keynote with a key before placing it in Revit."
      });
      return;
    }

    if (!entryCanPlaceKeynote(entry)) {
      if (placementBlockedByRemoteDelete(entry)) {
        setStatus({
          status: "warning",
          message: "Refresh before placing this keynote. It may have been deleted by another user."
        });
        return;
      }
      setStatus({
        status: "warning",
        message: "Save this keynote before placing it in Revit."
      });
      return;
    }

    if (postWebViewMessage({
      type: messageType,
      payload: {
        id: entry.id,
        key: key,
        libraryKey: state.payload && state.payload.libraryKey,
        datasetVersion: state.payload && state.payload.datasetVersion
      }
    })) {
      setStatus({
        status: "warning",
        message: "Starting Revit " + label + " placement for key '" + key + "'..."
      });
    }
  }

  // function resizeNoteTextInput(input) {
  //   var borderSize;

  //   if (!input) {
  //     return;
  //   }

  //   input.style.height = "auto";
  //   borderSize = input.offsetHeight - input.clientHeight;
  //   input.style.height = (input.scrollHeight + borderSize) + "px";
  // }

  function toggleTreeRow(entryId) {
    var entry = findEntryById(entryId);
    var selected = selectedNoteEntry();

    if (!entry || !entryHasChildren(entry)) {
      return;
    }

    if (state.collapsedEntryIds[entry.id]) {
      delete state.collapsedEntryIds[entry.id];
    } else {
      state.collapsedEntryIds[entry.id] = true;
      if (selected && entryIsDescendantOf(selected, entry)) {
        setSelectionForEntry(entry);
      }
    }

    if (!selected || selected.id !== entry.id) {
      setSelectionForEntry(entry);
    }

    renderAll();
  }

  function renderNotes() {
    var body = byId("keynote-table-body");
    var rows = selectedRows();
    var placementFilter = currentPlacementFilter();

    if (!body) {
      return;
    }

    closeRowActionMenu(false);
    clearElement(body);

    if (!rows.length) {
      var emptyRow = document.createElement("tr");
      var empty = document.createElement("td");
      empty.className = "empty-cell";
      empty.setAttribute("colspan", "3");
      if (!state.entries.length) {
        empty.textContent = "No keynote notes loaded.";
      } else if (placementFilter === "placed") {
        empty.textContent = "No placed keynotes in this division.";
      } else if (placementFilter === "unused") {
        empty.textContent = "No unused keynotes in this division.";
      } else {
        empty.textContent = "No notes in this division.";
      }
      emptyRow.appendChild(empty);
      body.appendChild(emptyRow);
      return;
    }

    rows.forEach(function (row) {
      var entry = row.entry;
      var item = document.createElement("tr");
      var actionCell = document.createElement("td");
      var actionWrap = document.createElement("div");
      var keyCell = document.createElement("td");
      var textCell = document.createElement("td");
      var keyWrap = document.createElement("div");
      var placeButton = document.createElement("button");
      var menuButton = document.createElement("button");
      var treeControl;
      var keyInput = document.createElement("input");
      var textInput = document.createElement("textarea");
      var claimTitle = editClaimTitle(entry);
      var canPlaceKeynote = entryCanPlaceKeynote(entry);
      var placementLabel = placementModeLabel();
      var safeMode = isModelSafeModeActive();
      var placeTitle = canPlaceKeynote
        ? "Place " + placementLabel + " " + (entry.key || "")
        : "Save this keynote before placing it in Revit";
      if (safeMode) {
        placeTitle = "Review model issues before placing keynotes.";
      }

      item.className = "note-row" +
        (row.hasChildren ? " is-parent-row" : "") +
        (row.isCollapsed ? " is-collapsed" : "") +
        (row.isSearchContext ? " is-search-context" : "") +
        (row.isSearchMatch ? " is-search-match" : "") +
        (entry.id === state.selectedNoteId ? " is-selected" : "") +
        (claimTitle ? " is-claimed" : "");
      item.setAttribute("data-entry-id", entry.id);
      item.setAttribute("title", claimTitle || "");
      item.setAttribute("aria-level", String(row.depth + 1));
      if (row.hasChildren) {
        item.setAttribute("aria-expanded", row.isCollapsed ? "false" : "true");
      }
      item.tabIndex = -1;
      item.style.setProperty("--depth", row.depth);

      actionCell.className = "note-cell note-action-cell";
      actionWrap.className = "note-action-wrap";
      keyCell.className = "note-cell note-key-cell";
      textCell.className = "note-cell note-text-cell";
      keyWrap.className = "note-key-wrap";
      keyWrap.style.setProperty("--depth", row.depth);

      placeButton.type = "button";
      placeButton.className = "note-place-button" + (canPlaceKeynote && !safeMode ? "" : " needs-save");
      placeButton.setAttribute("aria-label", "Place " + placementLabel + " " + (entry.key || "new keynote"));
      placeButton.setAttribute("title", placeTitle);
      placeButton.disabled = safeMode;
      placeButton.appendChild(createPlaceKeynoteIcon());
      placeButton.addEventListener("click", function (event) {
        event.preventDefault();
        event.stopPropagation();
        placeKeynote(entry);
      });

      menuButton.type = "button";
      menuButton.className = "note-more-button";
      menuButton.appendChild(createEllipsisVerticalIcon());
      menuButton.setAttribute("aria-label", "More actions for keynote " + (entry.key || "new keynote"));
      menuButton.setAttribute("aria-haspopup", "menu");
      menuButton.setAttribute("aria-expanded", "false");
      menuButton.setAttribute("title", "More actions");
      menuButton.addEventListener("click", function (event) {
        event.preventDefault();
        event.stopPropagation();
        openRowActionMenu(entry, menuButton);
      });

      if (row.hasChildren) {
        treeControl = document.createElement("button");
        treeControl.type = "button";
        treeControl.className = "note-tree-toggle";
        treeControl.textContent = row.isCollapsed ? ">" : "v";
        treeControl.setAttribute("aria-expanded", row.isCollapsed ? "false" : "true");
        treeControl.setAttribute(
          "aria-label",
          (row.isCollapsed ? "Expand " : "Collapse ") + (entry.key || "keynote group")
        );
        treeControl.addEventListener("click", function (event) {
          event.preventDefault();
          event.stopPropagation();
          toggleTreeRow(entry.id);
        });
      } else {
        treeControl = document.createElement("span");
        treeControl.className = "note-tree-spacer";
        treeControl.setAttribute("aria-hidden", "true");
      }

      keyInput.type = "text";
      keyInput.className = "form-control form-control-sm note-input note-key-input";
      keyInput.value = entry.key;
      keyInput.setAttribute("aria-label", "Key for " + (entry.key || "new keynote"));
      keyInput.disabled = safeMode || Boolean(claimTitle);
      lockKeyInput(keyInput);
      keyInput.setAttribute("title", safeMode ? "Review model issues before editing." : (claimTitle || "Double-click to edit key"));

      textInput.className = "form-control form-control-sm note-input note-text-input";
      textInput.rows = 2;
      textInput.value = entry.text;
      textInput.setAttribute("aria-label", "Description for " + (entry.key || "new keynote"));
      textInput.disabled = safeMode || Boolean(claimTitle);
      textInput.setAttribute("title", safeMode ? "Review model issues before editing." : (claimTitle || ""));

      [keyInput, textInput].forEach(function (input) {
        input.addEventListener("focus", function () {
          selectNote(entry.id, false);
        });
        input.addEventListener("blur", function () {
          if (input === keyInput) {
            lockKeyInput(keyInput);
          }
          deferRenderAllWhenEditingSettles();
        });
      });

      keyInput.addEventListener("dblclick", function (event) {
        event.preventDefault();
        unlockKeyInput(keyInput);
      });

      keyInput.addEventListener("focus", function () {
        beginFieldEdit(entry.id, "key");
      });

      textInput.addEventListener("focus", function () {
        beginFieldEdit(entry.id, "text");
      });

      keyInput.addEventListener("blur", finishActiveFieldEdit);
      textInput.addEventListener("blur", finishActiveFieldEdit);

      keyInput.addEventListener("input", function () {
        updateEntryField(entry.id, "key", keyInput.value, false);
      });

      textInput.addEventListener("input", function () {
        updateEntryField(entry.id, "text", textInput.value, false);
        // resizeNoteTextInput(textInput);
      });

      item.addEventListener("click", function (event) {
        if (
          event.target.tagName !== "INPUT" &&
          event.target.tagName !== "TEXTAREA" &&
          event.target.tagName !== "BUTTON"
        ) {
          selectNote(entry.id, true);
        }
      });

      keyWrap.appendChild(treeControl);
      keyWrap.appendChild(keyInput);
      appendPlacedKeyBadge(keyWrap, entry.key);
      actionWrap.appendChild(placeButton);
      actionWrap.appendChild(menuButton);
      actionCell.appendChild(actionWrap);
      keyCell.appendChild(keyWrap);
      textCell.appendChild(textInput);
      item.appendChild(actionCell);
      item.appendChild(keyCell);
      item.appendChild(textCell);
      body.appendChild(item);
      // resizeNoteTextInput(textInput);
    });
  }

  function renderValidation() {
    var container = byId("validation-list");
    var warningPill = byId("warning-pill");
    var issues = validateAll();
    var errors = issues.filter(function (issue) {
      return text(issue.severity).toLowerCase() === "error";
    });
    var warnings = issues.filter(function (issue) {
      return text(issue.severity).toLowerCase() !== "error";
    });
    var total = errors.length + warnings.length;

    setText("validation-summary", formatNumber(total));
    if (warningPill) {
      warningPill.setAttribute("data-severity", errors.length ? "error" : (warnings.length ? "warning" : "none"));
    }

    if (!container) {
      return;
    }

    clearElement(container);

    if (!issues.length) {
      var empty = document.createElement("div");
      empty.className = "empty-state";
      empty.textContent = "No validation messages.";
      container.appendChild(empty);
      return;
    }

    issues.forEach(function (issue) {
      var item = document.createElement("button");
      var label = document.createElement("span");
      var message = document.createElement("strong");
      var detail = document.createElement("span");

      item.type = "button";
      item.className = "validation-item";
      item.setAttribute("data-severity", issue.severity || "error");

      label.className = "validation-label";
      label.textContent = text(issue.severity || "error").toUpperCase();
      message.textContent = sourceText(issue.message || "");
      detail.className = "validation-detail";
      detail.textContent = issue.key ? "Key: " + issue.key : issue.lineNumber ? "Line: " + issue.lineNumber : "";

      item.appendChild(label);
      item.appendChild(message);
      item.appendChild(detail);

      if (issue.key) {
        item.addEventListener("click", function () {
          selectEntryByKey(issue.key, true);
        });
      }

      container.appendChild(item);
    });
  }

  function formatPercent(value) {
    var number = Number(value || 0) * 100;
    if (!isFinite(number)) {
      number = 0;
    }
    return number.toFixed(number >= 10 ? 0 : 1) + "%";
  }

  function modelIssueDetail(issue) {
    var parts = [];
    var sheetLabels = [];

    if (issue.key) {
      parts.push("Key: " + issue.key);
    }
    if (issue.placedCount) {
      parts.push(formatNumber(issue.placedCount) + " placed");
    }
    if (issue.userKeynoteCount) {
      parts.push(formatNumber(issue.userKeynoteCount) + " user keynote");
    }
    if (issue.genericAnnotationCount) {
      parts.push(formatNumber(issue.genericAnnotationCount) + " generic annotation");
    }
    if (issue.sheetCount) {
      parts.push(formatNumber(issue.sheetCount) + " sheet(s)");
    }
    if (issue.unsheetedCount) {
      parts.push(formatNumber(issue.unsheetedCount) + " unsheeted");
    }
    if ((issue.elementIds || []).length) {
      parts.push(
        (issue.elementIds.length === 1 ? "Element ID: " : "Element IDs: ") +
        issue.elementIds.join(", ")
      );
    }
    (issue.sheets || []).slice(0, 4).forEach(function (sheet) {
      var number = trim(sheet && sheet.number);
      var name = trim(sheet && sheet.name);
      if (number || name) {
        sheetLabels.push(trim(number + " " + name));
      }
    });
    if (sheetLabels.length) {
      parts.push("Sheets: " + sheetLabels.join(", "));
    }
    if ((issue.sheets || []).length > sheetLabels.length) {
      parts.push("+" + formatNumber((issue.sheets || []).length - sheetLabels.length) + " more sheet(s)");
    }
    if ((issue.typeNames || []).length) {
      parts.push("Types: " + issue.typeNames.join(", "));
    }
    if (issue.details) {
      parts.push(issue.details);
    }

    return parts.join(" | ");
  }

  function createModelHealthStat(label, value) {
    var item = document.createElement("div");
    var strong = document.createElement("strong");
    var span = document.createElement("span");

    strong.textContent = value;
    span.textContent = label;
    item.appendChild(strong);
    item.appendChild(span);
    return item;
  }

  function modelIssueGroupTitle(issue) {
    var code = text(issue && issue.code);
    if (code === "placedKeyMissingFromLibrary") {
      return "Missing Placed Keys";
    }
    if (code === "genericAnnotationTextMismatch") {
      return "Generic Annotation Text";
    }
    if (code === "genericAnnotationDuplicateTypes") {
      return "Duplicate Generic Annotation Types";
    }
    if (code === "genericAnnotationUnlistedType") {
      return "Unlisted Family Types";
    }
    if (code.indexOf("genericAnnotation") === 0) {
      return "Generic Annotation Setup";
    }
    return "Model Health";
  }

  function applyModelIssueResolution(issue, source, replacementKey) {
    if (state.storageBusy || state.saving) { return; }
    var resolution = issue && issue.resolution;
    var entry = issue && entriesByKey()[issue.key];
    var resolutionId = modelIssueResolutionId(issue);
    var previousResolution = state.modelIssueResolutions[resolutionId] || {};
    var createdEntry;
    var newKey = "";
    var originalText;
    var replacementEntry;
    var historyState;

    if (!resolution || (source !== "familyType" && source !== "textFile" && source !== "keepBoth")) {
      return;
    }
    if (entry && isEntryRemotelyClaimed(entry)) {
      setStatus({
        status: "warning",
        message: editClaimTitle(entry) || "This keynote is being edited by another user."
      });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();

    if (previousResolution.createdEntryId) {
      state.entries = state.entries.filter(function (candidate) {
        return candidate.id !== previousResolution.createdEntryId;
      });
    }

    if (resolution.resolutionType === "genericAnnotationTextMismatch") {
      entry = entriesByKey()[issue.key];
      if (!entry) {
        setStatus({ status: "warning", message: "Keynote " + issue.key + " is no longer in the text file." });
        completeHistoryMutation("Resolve model issue", historyState);
        renderAll();
        return;
      }

      originalText = Object.prototype.hasOwnProperty.call(previousResolution, "originalText")
        ? previousResolution.originalText
        : entry.text;
      entry.text = originalText;
      if (source === "familyType") {
        entry.text = text(resolution.familyTypeText);
      } else if (source === "keepBoth") {
        newKey = trim(entry.parentKey)
          ? makeChildKey(entry.parentKey)
          : makeUniqueKey(issue.key + "-FAMILY");
        createdEntry = normalizeEntry({
          id: makeLocalId(),
          key: newKey,
          text: resolution.familyTypeText,
          parentKey: entry.parentKey,
          sortOrder: state.entries.length,
          lineNumber: null
        }, state.entries.length);
        state.entries.push(createdEntry);
      }

      state.modelIssueResolutions[resolutionId] = {
        issueKey: issue.key,
        source: source,
        resolutionType: resolution.resolutionType,
        familyTypeName: resolution.familyTypeName,
        familyTypeText: resolution.familyTypeText,
        originalText: originalText,
        newKey: newKey,
        createdEntryId: createdEntry ? createdEntry.id : ""
      };
      markDirty();
      syncLocalEditClaims();
      completeHistoryMutation("Resolve model issue", historyState);
      setStatus({
        status: "warning",
        message: source === "familyType"
          ? "Keynote " + issue.key + " will use the family type text when saved."
          : (source === "textFile"
            ? "The family type for keynote " + issue.key + " will use the text-file description when saved."
            : "Created keynote " + newKey + " from the family type; the existing text-file note will be kept.")
      });
      renderAll();
      return;
    }

    if (source === "familyType") {
      stageFamilyTypeResolution(issue);
    } else {
      replacementKey = trim(replacementKey);
      replacementEntry = entriesByKey()[replacementKey];
      if (!replacementEntry) {
        setStatus({ status: "warning", message: "Select a keynote entry from the text file first." });
        return;
      }
      if (entry && !state.baselineEntries.some(function (baselineEntry) {
        return baselineEntry.key === issue.key;
      })) {
        state.entries = state.entries.filter(function (candidate) {
          return candidate.id !== entry.id;
        });
        pruneEmptyMiscDivision();
      }
      state.modelIssueResolutions[resolutionId] = {
        issueKey: issue.key,
        source: source,
        resolutionType: resolution.resolutionType,
        familyTypeName: resolution.familyTypeName,
        familyTypeText: resolution.familyTypeText,
        replacementKey: replacementKey
      };
    }

    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Resolve model issue", historyState);
    entry = entriesByKey()[issue.key];
    setStatus({
      status: "warning",
      message: source === "familyType"
        ? "Keynote " + issue.key + " will be added" +
          (entry && trim(entry.parentKey) ? " under division " + entry.parentKey : "") +
          " from the family type when saved."
        : "Family keynote " + issue.key + " will be replaced by text-file keynote " + replacementKey + " when saved."
    });
    if (isResolvableMissingKeyIssue(issue)) {
      queueScrollToNextUnresolvedModelIssue();
    }
    renderAll();
  }

  // Stage a "Use Family Type" choice for a missing-key issue. State only: the
  // caller owns history, dirty state, status, and rendering. New rows go under
  // their ##.## division, or Division 00 when no division matches.
  function stageFamilyTypeResolution(issue) {
    var resolution = issue && issue.resolution;
    var entry = issue && entriesByKey()[issue.key];

    if (!resolution || (entry && isEntryRemotelyClaimed(entry))) {
      return false;
    }
    if (!entry) {
      entry = normalizeEntry({
        id: makeLocalId(),
        key: issue.key,
        text: resolution.familyTypeText,
        parentKey: divisionKeyForFamilyTypeKeynote(issue.key),
        sortOrder: state.entries.length,
        lineNumber: null
      }, state.entries.length);
      state.entries.push(entry);
    } else {
      entry.text = text(resolution.familyTypeText);
    }
    state.modelIssueResolutions[modelIssueResolutionId(issue)] = {
      issueKey: issue.key,
      source: "familyType",
      resolutionType: resolution.resolutionType,
      familyTypeName: resolution.familyTypeName,
      familyTypeText: resolution.familyTypeText,
      replacementKey: ""
    };
    return true;
  }

  function resolveAllMissingKeysFromFamilyType() {
    var pending;
    var historyState;
    var resolvedCount = 0;
    var skippedCount = 0;
    var message;

    if (state.storageBusy || state.saving) { return; }
    pending = unresolvedMissingKeyIssues();
    if (!pending.length) { return; }

    historyState = beginHistoryMutation();
    pending.forEach(function (issue) {
      if (stageFamilyTypeResolution(issue)) {
        resolvedCount += 1;
      } else {
        skippedCount += 1;
      }
    });

    if (resolvedCount) {
      markDirty();
      syncLocalEditClaims();
    }
    completeHistoryMutation("Resolve model issues", historyState);

    message = formatNumber(resolvedCount) + " keynote(s) will be added from family types when saved.";
    if (skippedCount) {
      message += " " + formatNumber(skippedCount) + " skipped because another user is editing them.";
    }
    setStatus({ status: "warning", message: message });
    queueScrollToNextUnresolvedModelIssue();
    renderAll();
  }

  function createModelIssueResolutionControls(issue) {
    var resolution = issue.resolution;
    var selectedResolution = state.modelIssueResolutions[modelIssueResolutionId(issue)] || {};
    var selectedSource = selectedResolution.source || "";
    var controls = document.createElement("div");
    var familyButton = document.createElement("button");
    var fileChoice = document.createElement("div");
    var fileSelect = document.createElement("select");
    var fileButton = document.createElement("button");
    var placeholderOption = document.createElement("option");
    var keepBothButton;

    controls.className = "model-issue-resolution";
    familyButton.type = "button";
    familyButton.className = "model-resolution-button";
    familyButton.setAttribute("data-selected", selectedSource === "familyType" ? "true" : "false");
    familyButton.textContent = "Use Family Type: " + (resolution.familyTypeText || "(blank)");
    familyButton.title = sourceText("Write the family type text to the keynote file.");
    familyButton.addEventListener("click", function () {
      applyModelIssueResolution(issue, "familyType");
    });

    if (resolution.resolutionType === "genericAnnotationTextMismatch") {
      controls.setAttribute("data-choice-count", "3");
      familyButton.textContent = "Use Family Type";
      familyButton.title = sourceText("Write the family type text to the existing keynote-file row.");

      fileButton.type = "button";
      fileButton.className = "model-resolution-button";
      fileButton.setAttribute("data-selected", selectedSource === "textFile" ? "true" : "false");
      fileButton.textContent = sourceText("Use Text File");
      fileButton.title = sourceText("Update the Generic Annotation family type from the existing keynote-file row.");
      fileButton.addEventListener("click", function () {
        applyModelIssueResolution(issue, "textFile");
      });

      keepBothButton = document.createElement("button");
      keepBothButton.type = "button";
      keepBothButton.className = "model-resolution-button";
      keepBothButton.setAttribute("data-selected", selectedSource === "keepBoth" ? "true" : "false");
      keepBothButton.textContent = "Keep Both + New Note";
      keepBothButton.title = sourceText("Keep the text-file row and create the next keynote in sequence from the family type.");
      keepBothButton.addEventListener("click", function () {
        applyModelIssueResolution(issue, "keepBoth");
      });

      controls.appendChild(familyButton);
      controls.appendChild(fileButton);
      controls.appendChild(keepBothButton);
      return controls;
    }

    fileChoice.className = "model-resolution-file-choice";
    fileSelect.className = "model-resolution-select";
    fileSelect.setAttribute("aria-label", "Replacement keynote from text file for " + issue.key);
    placeholderOption.value = "";
    placeholderOption.textContent = sourceText("Choose text-file keynote...");
    fileSelect.appendChild(placeholderOption);
    state.baselineEntries.slice().sort(compareEntriesByKey).forEach(function (entry) {
      var option;
      if (!trim(entry.key) || entry.key === issue.key) {
        return;
      }
      option = document.createElement("option");
      option.value = entry.key;
      option.textContent = entry.key + " - " + (entry.text || "(blank)");
      fileSelect.appendChild(option);
    });
    fileSelect.value = selectedResolution.replacementKey || "";

    fileButton.type = "button";
    fileButton.className = "model-resolution-button";
    fileButton.setAttribute("data-selected", selectedSource === "textFile" ? "true" : "false");
    fileButton.textContent = sourceText("Use Text File");
    fileButton.disabled = !fileSelect.value;
    fileButton.title = sourceText("Overwrite the family type and migrate its placed instances to the selected text-file keynote.");
    fileSelect.addEventListener("change", function () {
      fileButton.disabled = !fileSelect.value;
    });
    fileButton.addEventListener("click", function () {
      applyModelIssueResolution(issue, "textFile", fileSelect.value);
    });

    fileChoice.appendChild(fileSelect);
    fileChoice.appendChild(fileButton);
    controls.appendChild(familyButton);
    controls.appendChild(fileChoice);
    return controls;
  }

  function duplicateKeyInputError(issue, newKeys) {
    var types = issue.repair.types || [];
    if (!newKeys || newKeys.length !== types.length) { return "Enter a key for each type."; }
    var seen = Object.create(null);
    for (var i = 0; i < types.length; i += 1) {
      var assignment = newKeys[i];
      var key = text(assignment.key).trim();
      if (assignment.id !== types[i].id || !key || /[\t\r\n]/.test(text(assignment.key))) {
        return "Enter a nonblank key for each type, without tabs or line breaks.";
      }
      if (seen[key]) { return "Use a distinct key for each type. One type may keep the original key."; }
      seen[key] = true;
    }
    return "";
  }

  function requestModelIssueRepair(issue, newKeys) {
    if (recoveryBusy() || !issue || !issue.repair) { return; }
    if (issue.repair.action !== "renameType" && issue.repair.action !== "renumberDuplicateTypes") { return; }
    if (issue.repair.action === "renumberDuplicateTypes" && duplicateKeyInputError(issue, newKeys)) { return; }
    state.storageBusy = true;
    renderAll();
    setStatus({ status: "warning", message: "Repairing Generic Annotation keynote types..." });
    if (!postWebViewMessage({ type: "repairModelIssue", payload: {
      documentKey: (state.payload || {}).documentKey,
      issueKey: issue.key,
      action: issue.repair.action,
      types: issue.repair.types,
      newKeys: newKeys || []
    } })) {
      handleModelIssueRepairResult({ status: "error", message: "Could not send the type repair to Revit. Reopen Keynotes and retry." });
    }
  }

  function handleModelIssueRepairResult(result) {
    result = result || {};
    state.storageBusy = false;
    if (result.modelHealth) {
      state.modelHealth = normalizeModelHealth(result.modelHealth);
      state.sheetVisibleKeynotes = state.modelHealth.placedKeyMap;
      maybeAutoOpenSafeMode();
    }
    if (result.status === "ready") {
      clearSyncIssueCode("modelIssueRepairFailed");
    } else {
      upsertSyncIssue(makeIssue("warning", result.message || "The type repair failed. Retry after resolving ownership or model changes.",
        "", "modelIssueRepairFailed"));
    }
    setStatus(result);
    renderAll();
    if (state.remoteEntriesPending) { scheduleRemoteEntryChange(); }
  }

  function createModelIssueRepairControls(issue) {
    var repair = issue.repair;
    var types = repair.types || [];
    var controls = document.createElement("div");
    var button = document.createElement("button");
    var inputs = [];
    var assignments = function () {
      return types.map(function (type, index) { return { id: type.id, key: inputs[index].value }; });
    };
    controls.className = "model-issue-repair";
    button.type = "button";
    button.className = "model-resolution-button";
    if (repair.action === "renumberDuplicateTypes") {
      var guidance = document.createElement("span");
      guidance.className = "validation-detail";
      guidance.textContent = "Enter a distinct key for each type. All types, descriptions, and placed annotations will be preserved.";
      controls.appendChild(guidance);
      var validation = document.createElement("span");
      validation.className = "validation-detail";
      validation.setAttribute("aria-live", "polite");
      var updateKeys = function () {
        var error = duplicateKeyInputError(issue, assignments());
        validation.textContent = error;
        button.disabled = Boolean(recoveryBusy()) || Boolean(error);
      };
      types.forEach(function (type) {
        var label = document.createElement("label");
        label.textContent = type.name;
        var description = document.createElement("span");
        description.className = "validation-detail";
        description.textContent = "Description: " + (type.text || "(blank)");
        var input = document.createElement("input");
        input.type = "text";
        input.className = "model-repair-key-input";
        input.value = type.key;
        input.setAttribute("aria-label", "New key for type " + type.name);
        input.disabled = Boolean(recoveryBusy());
        input.addEventListener("input", updateKeys);
        inputs.push(input);
        label.appendChild(description);
        label.appendChild(input);
        controls.appendChild(label);
      });
      controls.appendChild(validation);
      button.textContent = "Renumber Duplicate Keys";
      button.title = "Apply these keys to each type's Number parameter and name.";
      updateKeys();
    } else {
      button.textContent = "Rename Type to " + issue.key;
      button.title = "Use the Number parameter as the type name. The keynote number and description stay the same.";
      button.disabled = Boolean(recoveryBusy());
    }
    button.addEventListener("click", function () {
      requestModelIssueRepair(issue, inputs.length ? assignments() : []);
    });
    controls.appendChild(button);
    return controls;
  }

  function renderModelHealth() {
    var health = currentModelHealth();
    var issueCount = modelIssueCount();
    var isSafeMode = isModelSafeModeActive();
    var pill = byId("model-health-pill");
    var summary = byId("model-health-summary");
    var safeStrip = byId("safe-mode-strip");
    var safeMessage = byId("safe-mode-message");
    var overlay = byId("model-issues-overlay");
    var status = byId("model-health-status");
    var stats = byId("model-health-stats");
    var list = byId("model-issues-list");
    var listScrollTop = list ? list.scrollTop : 0;
    var acknowledge = byId("acknowledge-model-health");
    var safeProgress = byId("safe-mode-progress");
    var reviewButton = byId("review-model-issues");
    var bannerUnlock = byId("safe-mode-unlock");
    var footerProgress = byId("model-issues-progress");
    var nextButton = byId("next-unresolved-issue");
    var resolveAllButton = byId("resolve-all-family-types");
    var unresolvedCount = unresolvedModelIssueCount();
    var progressText = modelIssueProgressText();
    var busy = Boolean(state.storageBusy || state.saving);
    // Same condition that enables the panel's Reviewed - Unlock Editing button.
    var canUnlock = isSafeMode && !unresolvedCount;
    var severity = isSafeMode ? "error" : (issueCount ? "warning" : "none");

    if (summary) {
      summary.textContent = formatNumber(issueCount);
    }
    if (pill) {
      pill.setAttribute("data-severity", severity);
      pill.setAttribute("aria-expanded", state.modelIssuesOpen ? "true" : "false");
      pill.setAttribute("aria-pressed", state.modelIssuesOpen ? "true" : "false");
      pill.setAttribute("title", sourceText(health.message || "Show model issues"));
    }

    if (safeStrip) {
      safeStrip.hidden = !isSafeMode;
    }
    if (safeMessage) {
      safeMessage.textContent = sourceText(modelSafeModeMessage());
    }
    if (safeProgress) {
      safeProgress.textContent = progressText;
      safeProgress.hidden = !progressText;
    }
    if (reviewButton) {
      reviewButton.hidden = canUnlock;
    }
    if (bannerUnlock) {
      bannerUnlock.hidden = !canUnlock;
    }
    if (footerProgress) {
      footerProgress.textContent = progressText;
      footerProgress.hidden = !progressText;
    }
    if (nextButton) {
      nextButton.hidden = !unresolvedCount;
    }
    if (resolveAllButton) {
      resolveAllButton.hidden = !unresolvedCount;
      resolveAllButton.disabled = busy;
      resolveAllButton.textContent = "Use Family Type for all (" + formatNumber(unresolvedCount) + ")";
    }

    if (overlay) {
      overlay.hidden = !state.modelIssuesOpen;
    }
    if (status) {
      status.textContent = sourceText(health.message || "Model health has not been scanned.");
    }

    if (stats) {
      clearElement(stats);
      stats.appendChild(createModelHealthStat("Placed keys", formatNumber(health.placedKeyCount)));
      stats.appendChild(createModelHealthStat("Missing keys", formatNumber(health.missingKeyCount)));
      stats.appendChild(createModelHealthStat("Missing ratio", formatPercent(health.missingRatio)));
      stats.appendChild(createModelHealthStat("Sheets", formatNumber(health.sheetCount)));
    }

    if (list) {
      clearElement(list);
      if (!issueCount) {
        var empty = document.createElement("div");
        empty.className = "empty-state";
        empty.textContent = "No model issues.";
        list.appendChild(empty);
      } else {
        var lastGroupTitle = "";
        health.issues.forEach(function (issue) {
          var canJump = Boolean(issue.key && entriesByKey()[issue.key]);
          var canResolve = Boolean(issue.resolution || issue.repair);
          var item = document.createElement(canResolve ? "div" : "button");
          var label = document.createElement("span");
          var message = document.createElement("strong");
          var detail = document.createElement("span");
          var groupTitle = modelIssueGroupTitle(issue);

          if (groupTitle !== lastGroupTitle) {
            var group = document.createElement("h3");
            group.className = "model-issue-group";
            group.textContent = groupTitle;
            list.appendChild(group);
            lastGroupTitle = groupTitle;
          }

          if (!canResolve) {
            item.type = "button";
          }
          // Any card with resolution choices (errors and warnings) turns green
          // once a choice is staged.
          var resolvable = Boolean(issue.resolution);
          var resolved = resolvable && isModelIssueResolved(issue);

          item.className = "model-issue-item";
          item.setAttribute("data-severity", issue.severity || "warning");
          if (resolvable) {
            item.setAttribute("data-resolution-id", modelIssueResolutionId(issue));
            item.setAttribute("data-resolved", resolved ? "true" : "false");
          }
          if (!canResolve) {
            item.disabled = !canJump;
            item.setAttribute(
              "title",
              canJump ? "Jump to keynote " + issue.key : "This issue is not tied to a row in the keynote file."
            );
          }

          label.className = "validation-label";
          label.textContent = resolved ? "✓ RESOLVED" : text(issue.severity || "warning").toUpperCase();
          message.textContent = sourceText(issue.message || "");
          detail.className = "validation-detail";
          detail.textContent = sourceText(modelIssueDetail(issue));

          item.appendChild(label);
          item.appendChild(message);
          item.appendChild(detail);

          if (issue.repair) {
            item.appendChild(createModelIssueRepairControls(issue));
          } else if (canResolve) {
            item.appendChild(createModelIssueResolutionControls(issue));
          } else if (canJump) {
            item.addEventListener("click", function () {
              setModelIssuesOpen(false);
              selectEntryByKey(issue.key, true);
            });
          }

          list.appendChild(item);
        });
      }
      list.scrollTop = listScrollTop;
    }

    if (state.modelIssueScrollTarget && state.modelIssuesOpen) {
      scrollToModelIssueAfterRender(state.modelIssueScrollTarget);
      state.modelIssueScrollTarget = "";
    }

    if (acknowledge) {
      acknowledge.disabled = !health.safeModeRecommended || (isSafeMode && unresolvedCount > 0);
      acknowledge.textContent = isSafeMode && unresolvedCount
        ? "Resolve " + formatNumber(unresolvedCount) + " missing keynote(s) to unlock"
        : (isSafeMode ? "Reviewed - Unlock Editing" : "Reviewed");
    }
  }

  function setModelIssuesOpen(isOpen) {
    state.modelIssuesOpen = Boolean(isOpen);
    if (state.modelIssuesOpen) {
      state.placedKeynotesOpen = false;
    }
    renderModelHealth();
    syncSidebarState();
  }

  function queueScrollToNextUnresolvedModelIssue() {
    var next = nextUnresolvedModelIssue();
    state.modelIssueScrollTarget = next ? modelIssueResolutionId(next) : "";
  }

  function findModelIssueCard(resolutionId) {
    var list = byId("model-issues-list");
    var cards = list ? list.querySelectorAll("[data-resolution-id]") : [];
    var index;
    for (index = 0; index < cards.length; index += 1) {
      if (cards[index].getAttribute("data-resolution-id") === resolutionId) {
        return cards[index];
      }
    }
    return null;
  }

  // renderModelHealth restores scrollTop after rebuilding the list, so scroll
  // on the next frame to land on the requested card.
  function scrollToModelIssueAfterRender(resolutionId) {
    var schedule = globalScope.requestAnimationFrame || function (callback) {
      return globalScope.setTimeout(callback, 0);
    };
    schedule(function () {
      var card = findModelIssueCard(resolutionId);
      if (!card) {
        return;
      }
      if (card.scrollIntoView) {
        card.scrollIntoView({ block: "nearest", behavior: "smooth" });
      }
      card.classList.add("is-highlighted");
      globalScope.setTimeout(function () {
        card.classList.remove("is-highlighted");
      }, 1600);
    });
  }

  function showNextUnresolvedModelIssue() {
    var next = nextUnresolvedModelIssue();
    if (!next) {
      setStatus({ status: "ready", message: "Every missing keynote has a resolution. Click Reviewed - Unlock Editing." });
      return;
    }
    scrollToModelIssueAfterRender(modelIssueResolutionId(next));
  }

  function placedKeynoteLocation(placement) {
    var sheetLabels = (placement.sheets || []).map(function (sheet) {
      var number = trim(sheet && sheet.number);
      var name = trim(sheet && sheet.name);
      return number && name ? number + " - " + name : (number || name);
    }).filter(Boolean);
    var viewName = trim(placement.view && placement.view.name);

    if (sheetLabels.length) {
      return sheetLabels.join(", ");
    }
    return viewName ? "Unsheeted - " + viewName : "Unsheeted";
  }

  function renderPlacedKeynotes() {
    var health = currentModelHealth();
    var focusKey = trim(state.placedKeynoteFocusKey);
    var row = (health.placedKeynotes || []).filter(function (candidate) {
      return candidate.key === focusKey;
    })[0] || null;
    var status = byId("placed-keynotes-status");
    var stats = byId("placed-keynotes-stats");
    var list = byId("placed-keynotes-list");
    var elementCount = row ? row.elementIds.length : 0;

    if (status) {
      status.textContent = row
        ? formatNumber(elementCount) + " placed element ID(s) for keynote " + row.key + "."
        : "No placed keynote element IDs found.";
    }

    if (stats) {
      clearElement(stats);
      stats.appendChild(createModelHealthStat("Keynote keys", row ? "1" : "0"));
      stats.appendChild(createModelHealthStat("Element IDs", formatNumber(elementCount)));
      stats.appendChild(createModelHealthStat("User keynotes", formatNumber(row && row.userKeynoteCount)));
      stats.appendChild(createModelHealthStat("Generic annotations", formatNumber(row && row.genericAnnotationCount)));
    }

    if (!list) {
      return;
    }

    clearElement(list);
    if (!row) {
      var empty = document.createElement("div");
      empty.className = "empty-state";
      empty.textContent = "No placed keynotes found.";
      list.appendChild(empty);
      return;
    }

    var item = document.createElement("section");
    var heading = document.createElement("div");
    var key = document.createElement("strong");
    var placements = row.placements.length
      ? row.placements.slice()
      : row.elementIds.map(function (elementId) {
        return { elementId: elementId, sheets: [], view: {} };
      });

    item.className = "placed-keynote-item";
    heading.className = "placed-keynote-heading";
    key.textContent = row.key || "(No keynote key)";
    heading.appendChild(key);
    item.appendChild(heading);

    placements.sort(function (first, second) {
      return naturalCompareText(first.elementId, second.elementId);
    });
    placements.forEach(function (placement) {
      var placementRow = document.createElement("div");
      var pill = document.createElement("button");
      var location = document.createElement("span");

      placementRow.className = "placed-keynote-element";
      pill.type = "button";
      pill.className = "element-id-pill";
      pill.textContent = placement.elementId;
      pill.setAttribute("aria-label", "Select Revit element " + placement.elementId);
      pill.title = "Select Revit element " + placement.elementId;
      pill.addEventListener("click", function () {
        if (postWebViewMessage({
          type: "selectElement",
          elementId: placement.elementId
        })) {
          setStatus({
            status: "warning",
            message: "Selecting Revit element " + placement.elementId + "..."
          });
        }
      });
      location.className = "placed-keynote-location";
      location.textContent = placedKeynoteLocation(placement);
      placementRow.appendChild(pill);
      placementRow.appendChild(location);
      item.appendChild(placementRow);
    });

    if (!placements.length) {
      var unavailable = document.createElement("span");
      unavailable.className = "validation-detail";
      unavailable.textContent = "Element IDs are unavailable for this placement scan.";
      item.appendChild(unavailable);
    }

    list.appendChild(item);
  }

  function setPlacedKeynotesOpen(isOpen, focusKey) {
    state.placedKeynotesOpen = Boolean(isOpen);
    if (focusKey !== undefined) {
      state.placedKeynoteFocusKey = trim(focusKey);
    }
    if (state.placedKeynotesOpen) {
      state.modelIssuesOpen = false;
    }
    renderPlacedKeynotes();
    syncSidebarState();
  }

  function acknowledgeModelHealthReview() {
    if (!currentModelHealth().safeModeRecommended) {
      setModelIssuesOpen(false);
      return;
    }
    if (isModelSafeModeActive() && unresolvedModelIssueCount()) {
      setStatus({
        status: "warning",
        message: "Choose the family type or a replacement text-file keynote for each available missing-key error."
      });
      return;
    }
    var pendingFixes = Object.keys(state.modelIssueResolutions).length;
    state.reviewedModelHealthSignature = modelHealthSignature();
    setModelIssuesOpen(false);
    setStatus({
      status: "ready",
      message: pendingFixes
        ? "Editing unlocked. Click Save to apply " + formatNumber(pendingFixes) + " model-issue fix(es)."
        : "Model issues reviewed. Editing is unlocked for this scan."
    });
    renderAll();
  }

  // Older Supabase installations have no queue. Keep file editing available
  // even if this optional read fails. Review always fetches fresh requests.
  function checkWebNotes() {
    var source = pendingSource();
    var generation = state.loadGeneration;
    var db = dbManager();
    state.webNotesAvailable = false;
    if (!source || !db || !db.getPendingKeynotes) { return; }
    db.getPendingKeynotes(source).then(function (requests) {
      if (state.loadGeneration !== generation || pendingSource() !== source) { return; }
      state.webNotesAvailable = true;
      var button = byId("review-pending");
      if (button) {
        button.textContent = "Review Web Notes" + (requests.length ? " (" + requests.length + ")" : "");
        renderRowActions();
      }
    }).catch(function () { /* Optional workflow. Refresh retries discovery. */ });
  }

  function pendingSource() {
    return !isAnnotationOnly() && sourceAvailable() && state.dbReady && state.dbSnapshot &&
      state.payload.libraryId === state.dbSnapshot.libraryId && state.payload.libraryId;
  }

  function pendingConflict(request, libraryId, generation) {
    if (!libraryId || pendingSource() !== libraryId || generation !== state.loadGeneration ||
        state.saving || state.storageBusy || isModelSafeModeActive() || hasBlockingSourceIssue()) {
      return "Refresh the project and review this request again.";
    }
    if (!request || !trim(request.key) || !trim(request.text) || !trim(request.parentKey)) {
      return "Request is incomplete or withdrawn.";
    }
    var parent = state.entries.find(function (entry) { return entry.key === request.parentKey; });
    if (!parent) { return "Parent missing. Refresh or choose another parent in Analytics."; }
    if (state.entries.some(function (entry) { return trim(entry.key) === request.key; })) {
      return "Key already present. Check the editor and refresh after Save.";
    }
    var reserved = Object.create(null);
    addRemoteReservedKeys(reserved);
    if (isEntryRemotelyClaimed(parent) || reserved[request.key]) {
      return "This key or its parent is being edited. Refresh before retrying.";
    }
    return "";
  }

  function importPendingKeynote(request, libraryId, generation) {
    var message = pendingConflict(request, libraryId, generation);
    if (message) { throw new Error(message); }
    var before = beginHistoryMutation();
    var entry = {
      id: makeLocalId(), key: request.key, text: request.text, parentKey: request.parentKey,
      lineNumber: null, originalIndex: state.entries.length
    };
    state.entries.push(entry);
    setSelectionForEntry(entry);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Import web keynote", before);
    renderAll();
    setStatus({ status: "warning", message: "Imported " + entry.key + ". Save to update the shared file." });
  }

  function reviewPendingKeynotes() {
    var libraryId = pendingSource();
    var generation = state.loadGeneration;
    var db = dbManager();
    if (!libraryId || !db || !db.getPendingKeynotes) { return; }
    var dialog = byId("pending-dialog");
    var list = byId("pending-list");
    var review = {};
    dialog.currentReview = review;
    list.textContent = "Loading...";
    dialog.showModal();
    function active() { return dialog.open && dialog.currentReview === review; }
    function failure(error) {
      if (active()) { list.textContent = "Unable to import. " + error.message; }
    }
    db.getPendingKeynotes(libraryId).then(function (requests) {
      if (!active()) { return; }
      list.textContent = requests.length ? "" : "No pending web notes.";
      requests.forEach(function (request) {
        var row = document.createElement("div");
        row.textContent = request.key + " (under " + request.parentKey + ") - " + request.text;
        var button = document.createElement("button");
        var conflict = pendingConflict(request, libraryId, generation);
        button.type = "button";
        button.className = "btn btn-primary action-button";
        button.disabled = Boolean(conflict);
        button.textContent = conflict || "Import into editor";
        button.addEventListener("click", function () {
          if (!active() || button.disabled) { return; }
          button.disabled = true;
          db.getPendingKeynotes(libraryId).then(function (fresh) {
            if (!active()) { return; }
            importPendingKeynote(fresh.find(function (item) { return item.id === request.id; }), libraryId, generation);
            dialog.close();
          }).catch(failure);
        });
        row.appendChild(button);
        list.appendChild(row);
      });
    }).catch(failure);
  }

  function renderRowActions() {
    var selectedNote = selectedNoteEntry();
    var target = selectedNote || selectedDivisionEntry();
    var sequenceParent = selectedSequenceParentEntry();
    var addRootButton = byId("add-root");
    var deleteButton = byId("delete-row");
    var addSequenceButton = byId("add-sequence");
    var addSubNoteButton = byId("add-sub-note");
    var duplicateButton = byId("duplicate-row");
    var targetClaimed = target && isEntryRemotelyClaimed(target);
    var sequenceParentClaimed = sequenceParent && isEntryRemotelyClaimed(sequenceParent);
    var subNoteParentClaimed = selectedNote && isEntryRemotelyClaimed(selectedNote);
    var safeMode = isModelSafeModeActive();

    var pendingButton = byId("review-pending");
    if (pendingButton) {
      pendingButton.hidden = !state.webNotesAvailable || !pendingSource();
      pendingButton.disabled = safeMode || state.saving || state.storageBusy || hasBlockingSourceIssue();
    }
    if (addRootButton) {
      addRootButton.disabled = safeMode;
    }
    if (addSequenceButton) {
      addSequenceButton.disabled = safeMode || !sequenceParent || sequenceParentClaimed;
    }
    if (addSubNoteButton) {
      addSubNoteButton.disabled = safeMode || !selectedNote || subNoteParentClaimed;
    }
    if (duplicateButton) {
      duplicateButton.disabled = safeMode || !target || targetClaimed;
    }
    if (deleteButton) {
      deleteButton.disabled = safeMode || !target || targetClaimed;
    }
  }

  function renderSaveState() {
    var saveButton = byId("save-data");
    var analyticsButton = byId("collect-analytics");
    var issues = validateAll();
    var safeMode = isModelSafeModeActive();
    var canSave = Boolean(
      state.payload &&
      sourceAvailable() &&
      state.dirty &&
      !state.saving &&
      !state.storageBusy && !state.familySyncing &&
      (!isAnnotationOnly() || state.dbReady) &&
      !safeMode &&
      !hasBlockingSourceIssue() &&
      !hasErrorIssues(issues)
    );

    if (saveButton) {
      saveButton.disabled = !canSave;
      saveButton.textContent = state.saving ? "Saving..." : "Save";
      saveButton.setAttribute(
        "title",
        safeMode ? "Review model issues before saving." : (isAnnotationOnly() ? "Save keynotes to Supabase" : "Save data to Keynote file")
      );
    }
    if (analyticsButton) {
      analyticsButton.disabled = state.analyticsCollecting || !state.payload || !state.payload.libraryKey;
      analyticsButton.textContent = state.analyticsCollecting ? "Collecting..." : "Collect Analytics";
    }
    renderHistoryState();
    renderMeta();
  }

  function syncSidebarState() {
    var workspace = document.querySelector(".workspace");
    var divisionPanel = byId("division-panel");
    var divisionBody = byId("keynotes-section-body");
    var divisionToggle = byId("toggle-divisions");
    var warningPill = byId("warning-pill");
    var modelHealthPill = byId("model-health-pill");
    var modelIssuesOverlay = byId("model-issues-overlay");
    var placedKeynotesOverlay = byId("placed-keynotes-overlay");
    var validationPanel = byId("validation-panel");
    var divisionsExpanded = !state.divisionsCollapsed;
    var warningsOpen = Boolean(state.warningSidebarOpen);
    var divisionToggleIcon;

    if (workspace) {
      workspace.classList.toggle("is-divisions-collapsed", state.divisionsCollapsed);
      workspace.classList.toggle("has-warning-sidebar", warningsOpen);
    }

    if (divisionPanel) {
      divisionPanel.hidden = !divisionsExpanded;
      divisionPanel.setAttribute("aria-hidden", divisionsExpanded ? "false" : "true");
    }

    if (divisionBody) {
      divisionBody.hidden = !divisionsExpanded;
    }

    if (divisionToggle) {
      divisionToggle.setAttribute("aria-expanded", divisionsExpanded ? "true" : "false");
      divisionToggle.setAttribute("aria-label", divisionsExpanded ? "Collapse divisions" : "Expand divisions");
      divisionToggle.setAttribute("title", divisionsExpanded ? "Collapse divisions" : "Expand divisions");
      divisionToggleIcon = divisionToggle.querySelector("[aria-hidden='true']");
      if (divisionToggleIcon) {
        divisionToggleIcon.textContent = divisionsExpanded ? "<" : ">";
      }
    }

    if (warningPill) {
      warningPill.setAttribute("aria-expanded", warningsOpen ? "true" : "false");
      warningPill.setAttribute("aria-pressed", warningsOpen ? "true" : "false");
      warningPill.setAttribute("aria-label", warningsOpen ? "Hide warnings" : "Show warnings");
    }

    if (modelHealthPill) {
      modelHealthPill.setAttribute("aria-expanded", state.modelIssuesOpen ? "true" : "false");
      modelHealthPill.setAttribute("aria-pressed", state.modelIssuesOpen ? "true" : "false");
      modelHealthPill.setAttribute("aria-label", state.modelIssuesOpen ? "Hide model issues" : "Show model issues");
    }

    if (modelIssuesOverlay) {
      modelIssuesOverlay.hidden = !state.modelIssuesOpen;
    }

    if (placedKeynotesOverlay) {
      placedKeynotesOverlay.hidden = !state.placedKeynotesOpen;
    }

    if (validationPanel) {
      validationPanel.hidden = !warningsOpen;
      validationPanel.setAttribute("aria-hidden", warningsOpen ? "false" : "true");
    }
  }

  function setDivisionsCollapsed(isCollapsed) {
    state.divisionsCollapsed = Boolean(isCollapsed);
    syncSidebarState();
  }

  function toggleDivisionsSidebar() {
    setDivisionsCollapsed(!state.divisionsCollapsed);
  }

  function setWarningSidebarOpen(isOpen) {
    state.warningSidebarOpen = Boolean(isOpen);
    syncSidebarState();
  }

  function toggleWarningSidebar() {
    setWarningSidebarOpen(!state.warningSidebarOpen);
  }

  function renderAll() {
    ensureSelection();
    renderMeta();
    if (projectSetupActive()) { return; }
    renderDivisions();
    renderDivisionSelect();
    renderDivisionHeader();
    renderNotes();
    renderValidation();
    renderModelHealth();
    renderPlacedKeynotes();
    renderSaveState();
    renderRowActions();
    syncSidebarState();
  }

  function deferRenderAllWhenEditingSettles() {
    globalScope.setTimeout(function () {
      var active = document.activeElement;
      if (
        active &&
        active.closest &&
        active.closest(".note-table-body, .selected-division-card, .row-action-menu")
      ) {
        return;
      }
      renderAll();
    }, 0);
  }

  function syncSelectionClasses() {
    Array.prototype.forEach.call(document.querySelectorAll(".division-row"), function (row) {
      var isSelected = row.getAttribute("data-entry-id") === state.selectedDivisionId;
      row.classList.toggle("is-selected", isSelected);
      row.classList.toggle("active", isSelected);
      row.setAttribute("aria-selected", isSelected ? "true" : "false");
    });

    Array.prototype.forEach.call(document.querySelectorAll(".note-row"), function (row) {
      row.classList.toggle("is-selected", row.getAttribute("data-entry-id") === state.selectedNoteId);
    });

    state.selectedId = state.selectedNoteId || (selectedDivisionEntry() ? selectedDivisionEntry().id : null);
    renderRowActions();
  }

  function selectDivision(id) {
    state.selectedDivisionId = id;
    state.selectedNoteId = null;
    state.selectedId = selectedDivisionEntry() ? selectedDivisionEntry().id : null;
    renderAll();
  }

  function selectNote(id, shouldRender) {
    var entry = findEntryById(id);
    if (!entry) {
      return;
    }
    setSelectionForEntry(entry);
    if (shouldRender) {
      renderAll();
    } else {
      syncSelectionClasses();
    }
  }

  function selectEntryByKey(key, shouldScroll) {
    var match = state.entries.filter(function (entry) {
      return entry.key === key;
    })[0];

    if (!match) {
      return;
    }

    setSelectionForEntry(match);
    renderAll();

    if (shouldScroll) {
      globalScope.setTimeout(function () {
        var selector = match.parentKey
          ? '.note-row[data-entry-id="' + match.id + '"]'
          : '.division-row[data-entry-id="' + match.id + '"]';
        var element = document.querySelector(selector);
        if (element && typeof element.scrollIntoView === "function") {
          element.scrollIntoView({ block: "nearest" });
        }
        if (element && typeof element.focus === "function") {
          element.focus();
        }
      }, 0);
    }
  }

  function dbManager() {
    return globalScope.ffeKeynoteDb || null;
  }

  function currentClient() {
    var settings = (state.payload && state.payload.supabase) || {};
    return {
      clientId: text(settings.clientId),
      clientName: text(settings.clientName)
    };
  }

  function analyticsRowsFromResult(analytics) {
    return (analytics && (analytics.analyticsRows || analytics.rows)) || [];
  }

  function analyticsPlacedKeyMap(analytics) {
    var map = {};
    if (analytics && analytics.placedKeyMap) {
      Object.keys(analytics.placedKeyMap).forEach(function (key) {
        var normalizedKey = trim(key);
        if (normalizedKey && analytics.placedKeyMap[key]) {
          map[normalizedKey] = true;
        }
      });
      return map;
    }

    analyticsRowsFromResult(analytics).forEach(function (row) {
      var key = trim(row && row.keynoteKey);
      if (key && row && Number(row.placedCount || 0) > 0) {
        map[key] = true;
      }
    });
    return map;
  }

  function applyOtherModelUsageResult(result, shouldRender) {
    state.otherModelKeynotes = normalizeOtherModelUsage(
      (result && (result.otherModelUsage || result.other_model_usage)) || []
    );
    if (shouldRender) {
      renderAll();
    }
  }

  function refreshOtherModelUsage() {
    var db = dbManager();
    var libraryKey = text(state.payload && state.payload.libraryKey);
    var documentKey = text(state.payload && state.payload.documentKey);

    if (!db || typeof db.getOtherModelUsage !== "function" || !libraryKey || !documentKey) {
      return Promise.resolve(null);
    }

    return db.getOtherModelUsage(libraryKey, documentKey).then(function (result) {
      if (
        !state.payload ||
        text(state.payload.libraryKey) !== libraryKey ||
        text(state.payload.documentKey) !== documentKey
      ) {
        return result;
      }
      applyOtherModelUsageResult(result, true);
      return result;
    }).catch(function () {
      // Analytics collection still works against older schema deployments.
      return null;
    });
  }

  function analyticsSummary(analytics) {
    analytics = analytics || {};
    return {
      entryCount: Number(analytics.entryCount || 0),
      analyticsRowCount: Number(analytics.analyticsRowCount || analyticsRowsFromResult(analytics).length || 0),
      placedKeyCount: Number(analytics.placedKeyCount || 0),
      placedCount: Number(analytics.placedCount || 0),
      userKeynoteCount: Number(analytics.userKeynoteCount || 0),
      genericAnnotationCount: Number(analytics.genericAnnotationCount || 0),
      sheetCount: Number(analytics.sheetCount || 0),
      unsheetedCount: Number(analytics.unsheetedCount || 0),
      orphanKeyCount: Number(analytics.orphanKeyCount || 0),
      skippedCount: Number(analytics.skippedCount || 0),
      collectedAt: text(analytics.collectedAt)
    };
  }

  function applyAnalyticsResultToUi(analytics, modelHealth) {
    state.lastAnalyticsResult = analytics || null;
    if (modelHealth) {
      state.modelHealth = normalizeModelHealth(modelHealth);
    }
    state.sheetVisibleKeynotes = analyticsPlacedKeyMap(analytics);
    if (state.modelHealth && Object.keys(state.modelHealth.placedKeyMap || {}).length) {
      state.sheetVisibleKeynotes = state.modelHealth.placedKeyMap;
    }
    maybeAutoOpenSafeMode();
    renderAll();
  }

  function analyticsSyncPayload(analytics) {
    var client = currentClient();
    analytics = analytics || {};
    return {
      libraryKey: analytics.libraryKey || (state.payload && state.payload.libraryKey) || "",
      documentKey: analytics.documentKey || "",
      documentTitle: analytics.documentTitle || "",
      documentPath: analytics.documentPath || "",
      centralPath: analytics.centralPath || "",
      documentKeySource: analytics.documentKeySource || "",
      summary: analyticsSummary(analytics),
      entries: analyticsRowsFromResult(analytics),
      clientId: client.clientId,
      clientName: client.clientName
    };
  }

  function ensureLibraryBeforeAnalyticsSync(db, analytics) {
    var client = currentClient();

    if (isAnnotationOnly(analytics)) {
      return db.getSnapshot(analytics.libraryKey).then(function (snapshot) {
        if (!snapshot.libraryId || snapshot.datasetVersion !== analytics.datasetVersion) {
          throw new Error("The Supabase library changed. Refresh and collect analytics again.");
        }
        return snapshot;
      });
    }

    if (!db || typeof db.ensureLibrary !== "function") {
      return Promise.reject(new Error("The Supabase library API was not available."));
    }

    return db.ensureLibrary({
      libraryId: analytics.libraryId || (state.payload && state.payload.libraryId) || "",
      libraryKey: analytics.libraryKey || (state.payload && state.payload.libraryKey) || "",
      fileLibraryKey: analytics.fileLibraryKey || (state.payload && state.payload.fileLibraryKey) || analytics.libraryKey || "",
      displayPath: analytics.displayPath || analytics.keynotePath || "",
      keynotePath: analytics.keynotePath || "",
      encoding: analytics.encoding || "utf-8",
      lineEnding: analytics.lineEnding || "\r\n",
      entries: analytics.entries || [],
      clientId: client.clientId,
      clientName: client.clientName
    });
  }

  function syncAnalyticsResult(analytics) {
    var db = dbManager();
    var payload = analyticsSyncPayload(analytics);

    if (!db || typeof db.syncAnalytics !== "function") {
      return Promise.reject(new Error("The Supabase analytics API was not available."));
    }

    if (!payload.libraryKey) {
      return Promise.reject(new Error("No keynote library key was available for analytics sync."));
    }

    if (!payload.documentKey) {
      return Promise.reject(new Error("No Revit document key was available for analytics sync."));
    }

    return ensureLibraryBeforeAnalyticsSync(db, analytics).then(function () {
      return db.syncAnalytics(payload);
    });
  }

  function findBaselineEntry(entry) {
    var index;
    if (!entry) {
      return null;
    }
    for (index = 0; index < state.baselineEntries.length; index += 1) {
      if (state.baselineEntries[index].id === entry.id) {
        return state.baselineEntries[index];
      }
    }
    return null;
  }

  function claimKeyForEntry(entry, baselineEntry) {
    var dbId = text((baselineEntry && baselineEntry.dbId) || (entry && entry.dbId));
    var key = trim(baselineEntry && baselineEntry.key);

    if (dbId) {
      return "db:" + dbId;
    }
    if (key) {
      return "key:" + key;
    }
    return "";
  }

  function claimKeysForEntry(entry) {
    var baselineEntry = findBaselineEntry(entry);
    var keys = [];
    var dbId = text((baselineEntry && baselineEntry.dbId) || (entry && entry.dbId));
    var baseKey = trim(baselineEntry && baselineEntry.key);
    var currentKey = trim(entry && entry.key);

    if (dbId) {
      keys.push("db:" + dbId);
    } else if (baseKey) {
      keys.push("key:" + baseKey);
    }
    if (!baselineEntry && currentKey) {
      keys.push("key:" + currentKey);
    } else if (currentKey && currentKey !== baseKey) {
      keys.push("key:" + currentKey);
    }
    return keys;
  }

  function remoteClaimForEntry(entry) {
    var keys = claimKeysForEntry(entry);
    var index;
    for (index = 0; index < keys.length; index += 1) {
      if (state.remoteEditClaims[keys[index]]) {
        return state.remoteEditClaims[keys[index]];
      }
    }
    return null;
  }

  function isEntryRemotelyClaimed(entry) {
    return Boolean(remoteClaimForEntry(entry));
  }

  function editClaimTitle(entry) {
    var claim = remoteClaimForEntry(entry);
    var name;
    if (!claim) {
      return "";
    }
    name = trim(claim.clientName) || "another user";
    return "Being edited by " + name;
  }

  function normalizeEditClaimsData(data) {
    data = data || {};
    data.claims = data.claims || [];
    return data;
  }

  function remoteEditClaimSignature(claims) {
    return Object.keys(claims || {}).sort().map(function (claimKey) {
      var claim = claims[claimKey] || {};
      return claimKey + ":" + text(claim.clientId) + ":" + text(claim.clientName);
    }).join("|");
  }

  function applyEditClaimsData(data) {
    var client = currentClient();
    var remote = {};
    var previousSignature = remoteEditClaimSignature(state.remoteEditClaims);
    var nextSignature;

    data = normalizeEditClaimsData(data);
    data.claims.forEach(function (claim) {
      var claimKey = text(claim.claimKey);
      if (!claimKey || (client.clientId && text(claim.clientId) === client.clientId)) {
        return;
      }
      remote[claimKey] = {
        claimKey: claimKey,
        dbId: text(claim.dbId),
        key: text(claim.key),
        clientId: text(claim.clientId),
        clientName: text(claim.clientName),
        updatedAt: text(claim.updatedAt)
      };
    });

    nextSignature = remoteEditClaimSignature(remote);
    state.remoteEditClaims = remote;
    if (previousSignature !== nextSignature) {
      renderAll();
    }
  }

  function entryHasClaimableEdit(entry, baselineEntry) {
    if (!entry) {
      return false;
    }
    if (!baselineEntry) {
      return Boolean(trim(entry.key));
    }
    return (
      trim(entry.key) !== trim(baselineEntry.key) ||
      trim(entry.text) !== trim(baselineEntry.text)
    );
  }

  function buildLocalEditClaims() {
    var claims = [];
    var seen = {};

    state.entries.forEach(function (entry) {
      var baselineEntry = findBaselineEntry(entry);
      var dbId = text((baselineEntry && baselineEntry.dbId) || entry.dbId || "");

      if (!entryHasClaimableEdit(entry, baselineEntry)) {
        return;
      }

      claimKeysForEntry(entry).forEach(function (claimKey) {
        var key = trim((baselineEntry && baselineEntry.key) || entry.key);

        if (!claimKey || seen[claimKey]) {
          return;
        }
        seen[claimKey] = true;
        if (claimKey.indexOf("key:") === 0) {
          key = claimKey.slice(4);
        }
        claims.push({
          claimKey: claimKey,
          dbId: claimKey.indexOf("db:") === 0 ? dbId : "",
          key: key
        });
      });
    });

    return claims;
  }

  function editClaimSignature(claims) {
    return (claims || []).map(function (claim) {
      return claim.claimKey;
    }).sort().join("|");
  }

  function claimsAreConfigured() {
    var settings = (state.payload && state.payload.supabase) || {};
    var db = dbManager();
    return Boolean(
      state.payload &&
      state.payload.libraryKey &&
      state.dbReady &&
      settings.configured &&
      db &&
      typeof db.setEditClaims === "function"
    );
  }

  function stopLocalEditClaimHeartbeat() {
    if (state.localEditClaimHeartbeat) {
      globalScope.clearInterval(state.localEditClaimHeartbeat);
      state.localEditClaimHeartbeat = null;
    }
  }

  function updateLocalEditClaimHeartbeat() {
    if (!state.localEditClaimSignature || !claimsAreConfigured()) {
      stopLocalEditClaimHeartbeat();
      return;
    }
    if (state.localEditClaimHeartbeat) {
      return;
    }
    state.localEditClaimHeartbeat = globalScope.setInterval(function () {
      if (!state.localEditClaimSignature) {
        stopLocalEditClaimHeartbeat();
        return;
      }
      syncLocalEditClaims({ force: true });
    }, EDIT_CLAIM_HEARTBEAT_MS);
  }

  function syncLocalEditClaims(options) {
    var db = dbManager();
    var client = currentClient();
    var claims = buildLocalEditClaims();
    var signature = editClaimSignature(claims);
    var previousSignature = state.localEditClaimSignature;

    options = options || {};

    if (signature === state.localEditClaimSignature && !options.force) {
      updateLocalEditClaimHeartbeat();
      return Promise.resolve(null);
    }

    if (!claimsAreConfigured()) {
      if (!signature) {
        stopLocalEditClaimHeartbeat();
      }
      return Promise.resolve(null);
    }
    state.localEditClaimSignature = signature;

    return db.setEditClaims({
      libraryKey: state.payload.libraryKey,
      clientId: client.clientId,
      clientName: client.clientName,
      claims: claims
    }).then(function (data) {
      clearSyncIssueCode("editClaimUpdateFailed");
      applyEditClaimsData(data);
      renderValidation();
      renderSaveState();
      updateLocalEditClaimHeartbeat();
      return data;
    }).catch(function (error) {
      state.localEditClaimSignature = previousSignature;
      upsertSyncIssue(makeIssue(
        "warning",
        "Could not update unsaved edit locks: " + (error.message || error),
        "",
        "editClaimUpdateFailed"
      ));
      renderValidation();
      renderSaveState();
      updateLocalEditClaimHeartbeat();
      return null;
    });
  }

  function clearLocalEditClaims() {
    var db = dbManager();
    var client = currentClient();
    var shouldClearRemote = state.localEditClaimSignature;

    if (!claimsAreConfigured() || !shouldClearRemote) {
      if (!shouldClearRemote) {
        stopLocalEditClaimHeartbeat();
      }
      return Promise.resolve(null);
    }
    state.localEditClaimSignature = "";
    stopLocalEditClaimHeartbeat();

    return db.setEditClaims({
      libraryKey: state.payload.libraryKey,
      clientId: client.clientId,
      clientName: client.clientName,
      claims: []
    }).then(function (data) {
      applyEditClaimsData(data);
      return data;
    }).catch(function () {
      state.localEditClaimSignature = shouldClearRemote;
      updateLocalEditClaimHeartbeat();
      return null;
    });
  }

  function refreshEditClaims() {
    var db = dbManager();
    if (
      !state.payload ||
      !state.payload.libraryKey ||
      !db ||
      typeof db.getEditClaims !== "function"
    ) {
      return Promise.resolve(null);
    }

    return db.getEditClaims(state.payload.libraryKey).then(function (data) {
      applyEditClaimsData(data);
      return data;
    }).catch(function () {
      return null;
    });
  }

  function subscribeToEditClaims(snapshot) {
    var db = dbManager();
    var client = currentClient();

    if (!db || !snapshot || !snapshot.libraryId || typeof db.subscribeEditClaims !== "function") {
      return;
    }

    db.subscribeEditClaims(snapshot.libraryId, client.clientId, {
      onClaimsChanged: function () {
        refreshEditClaims();
      }
    });
  }

  function indexEntriesById(entries) {
    var map = {};
    (entries || []).forEach(function (entry) {
      if (entry.id) {
        map[entry.id] = entry;
      }
    });
    return map;
  }

  function indexEntriesByKey(entries) {
    var map = {};
    (entries || []).forEach(function (entry) {
      var key = trim(entry.key);
      if (key && !map[key]) {
        map[key] = entry;
      }
    });
    return map;
  }

  function indexEntriesByDbId(entries) {
    var map = {};
    (entries || []).forEach(function (entry) {
      var dbId = text(entry.dbId || entry.id);
      if (dbId && !map[dbId]) {
        map[dbId] = entry;
      }
    });
    return map;
  }

  function entryFieldsEqual(first, second) {
    return Boolean(first && second) &&
      trim(first.key) === trim(second.key) &&
      trim(first.text) === trim(second.text) &&
      trim(first.parentKey) === trim(second.parentKey);
  }

  function numericVersion(value) {
    var number = Number(value || 0);
    return isNaN(number) ? 0 : number;
  }

  function nullableDbId(value) {
    // Supabase assigns UUIDs to new rows; JSON null prevents a blank value from reaching a UUID cast.
    var dbId = trim(value);
    return dbId || null;
  }

  function sortOrderFor(entry, fallbackIndex, baseEntry) {
    if (baseEntry && (baseEntry.sortOrder || baseEntry.sortOrder === 0)) {
      return Number(baseEntry.sortOrder);
    }
    if (entry && (entry.sortOrder || entry.sortOrder === 0)) {
      return Number(entry.sortOrder);
    }
    return fallbackIndex || 0;
  }

  function makeDbUpsert(entry, baseEntry, index) {
    return {
      dbId: nullableDbId((baseEntry && baseEntry.dbId) || entry.dbId),
      key: trim(entry.key),
      text: trim(entry.text),
      parentKey: trim(entry.parentKey),
      sortOrder: sortOrderFor(entry, index, baseEntry),
      baseVersion: numericVersion((baseEntry && baseEntry.rowVersion) || entry.rowVersion),
      previousKey: baseEntry ? trim(baseEntry.key) : ""
    };
  }

  function makeDbDelete(baseEntry) {
    return {
      dbId: nullableDbId(baseEntry.dbId),
      key: trim(baseEntry.key),
      baseVersion: numericVersion(baseEntry.rowVersion)
    };
  }

  function buildPendingDbChanges() {
    var baselineById = indexEntriesById(state.baselineEntries);
    var currentById = indexEntriesById(state.entries);
    var seen = {};
    var changes = {
      upserts: [],
      deletes: []
    };

    state.baselineEntries.forEach(function (baseEntry) {
      var currentEntry = currentById[baseEntry.id];
      seen[baseEntry.id] = true;

      if (!currentEntry) {
        changes.deletes.push(makeDbDelete(baseEntry));
        return;
      }

      if (!entryFieldsEqual(baseEntry, currentEntry)) {
        changes.upserts.push(makeDbUpsert(
          currentEntry,
          baseEntry,
          state.entries.indexOf(currentEntry)
        ));
      }
    });

    state.entries.forEach(function (entry, index) {
      if (!seen[entry.id]) {
        changes.upserts.push(makeDbUpsert(entry, null, index));
      }
    });

    return changes;
  }

  function addFileMetadataToChanges(changes, payload) {
    changes = changes || { upserts: [], deletes: [] };
    payload = payload || {};
    changes.metadata = {
      displayPath: payload.displayPath || payload.keynotePath || "",
      encoding: payload.encoding || "utf-8",
      lineEnding: payload.lineEnding || "\r\n",
      fileHash: payload.fileHash || "",
      lastWriteUtc: payload.lastWriteUtc || null
    };
    return changes;
  }

  function mergeSnapshotMetadataInto(entries, snapshot) {
    var snapshotByKey = indexEntriesByKey(snapshot && snapshot.entries);
    var count = 0;

    (entries || []).forEach(function (entry) {
      var match = snapshotByKey[trim(entry.key)];
      if (!match) {
        return;
      }

      entry.dbId = text(match.dbId || match.id || "");
      entry.rowVersion = match.rowVersion || null;
      entry.sortOrder = match.sortOrder === 0 ? 0 : (match.sortOrder || entry.sortOrder);
      count += 1;
    });

    return count;
  }

  function applySnapshotMetadata(snapshot) {
    if (!snapshot) {
      return;
    }

    state.dbSnapshot = snapshot;
    if (state.payload) {
      state.payload.libraryId = snapshot.libraryId || state.payload.libraryId || "";
      state.payload.libraryKey = snapshot.libraryKey || state.payload.libraryKey;
      state.payload.datasetVersion = snapshot.datasetVersion || 0;
    }

    checkWebNotes();
    mergeSnapshotMetadataInto(state.entries, snapshot);
    mergeSnapshotMetadataInto(state.baselineEntries, snapshot);

    if (!state.dirty) {
      rememberBaseline();
    }

    renderAll();
  }

  function clearRemoteEntryTimer() {
    if (state.remoteEntriesTimer) {
      globalScope.clearTimeout(state.remoteEntriesTimer);
      state.remoteEntriesTimer = null;
    }
  }

  function clearRemoteEntryState() {
    clearRemoteEntryTimer();
    state.remoteEntrySnapshot = null;
    state.remoteEntriesPending = false;
    state.remotePending = false;
    clearSyncIssueCode("remoteEntriesPending");
    clearSyncIssueCode("remoteEntrySnapshotFailed");
  }

  function rememberBaseline() {
    state.baselineEntries = state.entries.map(function (entry) {
      return {
        id: entry.id,
        dbId: entry.dbId,
        key: entry.key,
        text: entry.text,
        parentKey: entry.parentKey,
        rowVersion: entry.rowVersion,
        sortOrder: entry.sortOrder,
        lineNumber: entry.lineNumber || null
      };
    });
  }

  function markRemoteEntriesPending() {
    state.remotePending = true;
    state.remoteEntriesPending = true;
    upsertSyncIssue(makeIssue(
      "warning",
      "Remote keynote add/delete changes are available. Save will check conflicts; Refresh discards local edits and loads the latest data.",
      "",
      "remoteEntriesPending"
    ));
  }

  function fetchRemoteEntrySnapshotForDirtyWindow() {
    var db = dbManager();

    if (
      !state.payload ||
      !state.payload.libraryKey ||
      !db ||
      typeof db.getSnapshot !== "function"
    ) {
      markRemoteEntriesPending();
      setStatus({
        status: "warning",
        message: "Remote keynote add/delete changes are available while you have unsaved edits."
      });
      renderValidation();
      renderSaveState();
      return Promise.resolve(null);
    }

    return db.getSnapshot(state.payload.libraryKey).then(function (snapshot) {
      state.remoteEntrySnapshot = snapshot;
      clearSyncIssueCode("remoteEntrySnapshotFailed");
      markRemoteEntriesPending();
      setStatus({
        status: "warning",
        message: "Remote keynote add/delete changes are available while you have unsaved edits."
      });
      renderValidation();
      renderSaveState();
      return snapshot;
    }).catch(function (error) {
      markRemoteEntriesPending();
      upsertSyncIssue(makeIssue(
        "warning",
        "Remote keynote changes are available, but the latest Supabase snapshot could not be loaded: " + (error.message || error),
        "",
        "remoteEntrySnapshotFailed"
      ));
      setStatus({
        status: "warning",
        message: "Remote keynote changes are available, but the latest Supabase snapshot could not be loaded."
      });
      renderValidation();
      renderSaveState();
      return null;
    });
  }

  function processRemoteEntryChange() {
    state.remoteEntriesTimer = null;

    if (state.storageBusy) {
      state.remotePending = state.remoteEntriesPending = true;
      return;
    }
    if (state.saving || state.familySyncing || state.pendingDbChanges) {
      return;
    }

    if (state.dirty) {
      fetchRemoteEntrySnapshotForDirtyWindow();
      return;
    }

    clearRemoteEntryState();
    state.allowNextLoad = false;
    postWebViewMessage({ type: "refreshData" });
  }

  function scheduleRemoteEntryChange() {
    if (state.storageBusy) {
      state.remotePending = state.remoteEntriesPending = true;
      return;
    }
    if (state.saving || state.familySyncing || state.pendingDbChanges) {
      return;
    }

    clearRemoteEntryTimer();
    state.remoteEntriesTimer = globalScope.setTimeout(
      processRemoteEntryChange,
      REMOTE_ENTRY_REFRESH_DELAY_MS
    );
  }

  function subscribeToLibrary(snapshot) {
    var db = dbManager();
    var client = currentClient();

    if (!db || !snapshot || !snapshot.libraryId) {
      return;
    }

    db.subscribeLibrary(snapshot.libraryId, client.clientId, {
      datasetVersion: snapshot.datasetVersion,
      onRemoteChange: function () {
        if (state.storageBusy) { scheduleRemoteEntryChange(); return; }
        if (isAnnotationOnly()) {
          scheduleRemoteEntryChange();
          return;
        }
        if (state.dirty) {
          state.remotePending = true;
          upsertSyncIssue(makeIssue(
            "warning",
            "Remote Supabase changes are available. Save will check row conflicts; Refresh discards local edits and loads the latest data.",
            "",
            "remotePending"
          ));
          setStatus({
            status: "warning",
            message: "Remote Supabase changes are available while you have unsaved edits."
          });
          renderValidation();
          renderSaveState();
          return;
        }
        state.allowNextLoad = false;
        postWebViewMessage({ type: "refreshData" });
      },
      onStatus: function (status) {
        if (status === "SUBSCRIBED" && !state.dirty) {
          setStatus({ status: "ready", message: "Listening for shared keynote updates." });
        }
      }
    });
  }

  function subscribeToEntries(snapshot) {
    var db = dbManager();
    var client = currentClient();

    if (!db || !snapshot || !snapshot.libraryId || typeof db.subscribeEntries !== "function") {
      return;
    }

    db.subscribeEntries(snapshot.libraryId, client.clientId, {
      onEntriesChanged: function () {
        scheduleRemoteEntryChange();
      }
    });
  }

  function subscribeToAnalytics(snapshot) {
    var db = dbManager();
    var client = currentClient();

    if (!db || !snapshot || !snapshot.libraryId || typeof db.subscribeAnalyticsDocuments !== "function") {
      return;
    }

    db.subscribeAnalyticsDocuments(snapshot.libraryId, client.clientId, {
      onAnalyticsChanged: function () {
        refreshOtherModelUsage();
      }
    });
  }

  function filePayloadDiffersFromSnapshot(payload, snapshot) {
    var fileEntries = (payload && payload.entries) || [];
    var snapshotEntries = (snapshot && snapshot.entries) || [];
    var snapshotByKey;
    var differs = false;

    if (!snapshot || fileEntries.length !== snapshotEntries.length) {
      return true;
    }
    // Repair file metadata as well as rows when reattaching the file.
    if (payload.fileHash && payload.fileHash !== snapshot.fileHash) {
      return true;
    }

    snapshotByKey = indexEntriesByKey(snapshotEntries);
    fileEntries.forEach(function (entry) {
      var match = snapshotByKey[trim(entry.key)];
      if (!match) {
        differs = true;
      } else if (Object.prototype.hasOwnProperty.call(match, "text") &&
                 Object.prototype.hasOwnProperty.call(match, "parentKey")) {
        if (!entryFieldsEqual(entry, match)) { differs = true; }
      } else if (!payload.fileHash || !snapshot.fileHash) {
        // Metadata snapshots omit text/parents. The matching file hash verifies
        // their content; absent fields must not be compared as empty strings.
        differs = true;
      }
    });
    return differs;
  }

  function attachSupabaseLibrary(payload, reason) {
    var db = dbManager();
    var settings = (payload && payload.supabase) || {};
    var client = currentClient();

    if (!payload || projectSetupActive(payload) || !payload.libraryKey) {
      state.dbReady = false;
      return;
    }

    // Missing or malformed sources are not empty libraries. Never mirror a
    // partial/error payload over a previously valid shared snapshot.
    if (hasErrorIssues(payload.issues || [])) {
      state.dbReady = false;
      return;
    }

    if (isAnnotationOnly(payload)) {
      attachAnnotationSupabase(payload);
      return;
    }

    if (!settings.configured) {
      state.dbReady = false;
      state.syncIssues = [makeIssue(
        "warning",
        "Supabase is not configured, so realtime sync is disabled. Click Supabase to set the project URL and publishable key.",
        "",
        "supabaseConfigMissing"
      )];
      renderValidation();
      renderSaveState();
      return;
    }

    state.dbInitializing = true;

    if (!db) {
      state.dbInitializing = false;
      state.syncIssues = [makeIssue("warning", "The Supabase database manager did not load.", "", "supabaseClientMissing")];
      renderValidation();
      renderSaveState();
      return;
    }

    try {
      db.configure(settings);
    } catch (error) {
      state.dbInitializing = false;
      state.syncIssues = [makeIssue("warning", error.message, "", "supabaseConfigError")];
      renderValidation();
      renderSaveState();
      return;
    }

    db.ensureLibrary({
      libraryId: payload.libraryId || "",
      libraryKey: payload.libraryKey,
      fileLibraryKey: payload.fileLibraryKey || payload.libraryKey,
      displayPath: payload.displayPath || payload.keynotePath,
      keynotePath: payload.keynotePath,
      encoding: payload.encoding || "utf-8",
      lineEnding: payload.lineEnding || "\r\n",
      entries: payload.entries || [],
      clientId: client.clientId,
      clientName: client.clientName
    }).then(function (snapshot) {
      // Aliases and model UUIDs resolve to the existing canonical key before any mirror write.
      payload.libraryKey = snapshot.libraryKey || payload.libraryKey;
      payload.libraryId = snapshot.libraryId || payload.libraryId;
      state.dbInitializing = false;
      state.dbReady = true;
      state.syncIssues = [];
      if (filePayloadDiffersFromSnapshot(payload, snapshot)) {
        return syncSavedFileSnapshot(
          db,
          payload,
          "Loaded shared keynote file.",
          "Supabase mirror recovered from the shared keynote file."
        ).then(function () {
          refreshOtherModelUsage();
          collectAnalyticsOnOpen();
        });
      }
      applySnapshotMetadata(snapshot);
      subscribeToLibrary(snapshot);
      subscribeToEntries(snapshot);
      subscribeToAnalytics(snapshot);
      subscribeToEditClaims(snapshot);
      refreshEditClaims();
      syncLocalEditClaims();
      refreshOtherModelUsage();
      if (!state.dirty && reason === "load") {
        setStatus({ status: "ready", message: "Loaded shared keynote file and attached Supabase row metadata." });
      }
      collectAnalyticsOnOpen();
    }).catch(function (error) {
      state.dbInitializing = false;
      state.dbReady = false;
      state.syncIssues = [makeIssue("warning", error.message, "", "supabaseMirrorError")];
      renderValidation();
      renderSaveState();
    });
  }

  function makeSupabaseSyncIssue(message, code) {
    return makeIssue("warning", message || "Supabase delta sync failed.", "", code || "supabaseDeltaSyncFailed");
  }

  function makeSupabaseConflictIssues(result) {
    var conflicts = (result && result.conflicts) || [];
    if (!conflicts.length) {
      return [makeSupabaseSyncIssue(
        (result && result.message) || "Some keynotes changed in Supabase before the delta save completed.",
        "supabaseConflict"
      )];
    }

    return conflicts.map(function (conflict) {
      return makeIssue(
        "warning",
        conflict.message || "This keynote changed in Supabase before the delta save completed.",
        conflict.key || "",
        "supabaseConflict"
      );
    });
  }

  function describeSupabaseDeltaResult(result) {
    var inserted = Number(result.insertedCount || 0);
    var updated = Number(result.updatedCount || 0);
    var deleted = Number(result.deletedCount || 0);
    var parts = [];

    if (inserted) {
      parts.push(inserted + " inserted");
    }
    if (updated) {
      parts.push(updated + " updated");
    }
    if (deleted) {
      parts.push(deleted + " deleted");
    }
    if (!parts.length) {
      return "metadata updated";
    }
    return parts.join(", ");
  }

  function isMissingSupabaseLibraryError(error) {
    return text(error && (error.message || error)).toLowerCase().indexOf("keynote library was not found") !== -1;
  }

  function isInvalidSupabaseUuidError(error) {
    return text(error && (error.message || error)).toLowerCase().indexOf("invalid input syntax for type uuid") !== -1;
  }

  function applySupabaseSnapshotResult(result, fileMessage, suffix) {
    state.pendingDbChanges = null;
    state.dbReady = true;
    state.syncIssues = [];
    clearRemoteEntryState();
    applySnapshotMetadata(result);
    subscribeToLibrary(result);
    subscribeToEntries(result);
    subscribeToAnalytics(result);
    subscribeToEditClaims(result);
    refreshEditClaims();
    syncLocalEditClaims();
    setStatus({
      status: "ready",
      message: (fileMessage || "Saved shared keynote file.") + " " + suffix
    });
  }

  function syncSavedFileSnapshot(db, filePayload, fileMessage, fallbackReason) {
    var client = currentClient();

    if (!db || typeof db.syncFileSnapshot !== "function") {
      state.pendingDbChanges = null;
      state.dbReady = false;
      state.syncIssues = [makeSupabaseSyncIssue(
        "Saved the shared keynote file, but the Supabase full snapshot sync API was not available.",
        "supabaseClientMissing"
      )];
      renderValidation();
      renderSaveState();
      setStatus({
        status: "warning",
        message: (fileMessage || "Saved shared keynote file.") + " Supabase snapshot sync failed."
      });
      return Promise.resolve(null);
    }

    setStatus({
      status: "syncing",
      message: "Saved shared keynote file. Mirroring the full keynote file to Supabase..."
    });

    return db.syncFileSnapshot({
      libraryKey: filePayload.libraryKey,
      displayPath: filePayload.displayPath || filePayload.keynotePath || "",
      keynotePath: filePayload.keynotePath || "",
      encoding: filePayload.encoding || "utf-8",
      lineEnding: filePayload.lineEnding || "\r\n",
      fileHash: filePayload.fileHash || "",
      lastWriteUtc: filePayload.lastWriteUtc || null,
      entries: filePayload.entries || [],
      clientId: client.clientId,
      clientName: client.clientName
    }).then(function (result) {
      applySupabaseSnapshotResult(
        result,
        fileMessage,
        fallbackReason || "Supabase snapshot sync complete."
      );
      return result;
    }).catch(function (error) {
      state.pendingDbChanges = null;
      state.dbReady = false;
      state.syncIssues = [makeSupabaseSyncIssue(
        "Saved the shared keynote file, but Supabase snapshot sync failed: " + (error.message || error),
        "supabaseSnapshotSyncFailed"
      )];
      renderValidation();
      renderSaveState();
      setStatus({
        status: "warning",
        message: (fileMessage || "Saved shared keynote file.") + " Supabase snapshot sync failed."
      });
      return null;
    });
  }

  function savePendingDbChanges(filePayload, pendingChanges, fileMessage) {
    var db = dbManager();
    var settings = (state.payload && state.payload.supabase) || {};
    var client = currentClient();
    var baseDatasetVersion = (state.dbSnapshot && state.dbSnapshot.datasetVersion) ||
      (state.payload && state.payload.datasetVersion) ||
      0;

    filePayload = filePayload || {};
    pendingChanges = addFileMetadataToChanges(pendingChanges || { upserts: [], deletes: [] }, filePayload);

    if (!filePayload.libraryKey) {
      state.pendingDbChanges = null;
      return;
    }

    if (!settings.configured) {
      state.pendingDbChanges = null;
      state.dbReady = false;
      state.syncIssues = [makeSupabaseSyncIssue(
        "Saved the shared keynote file, but Supabase is not configured for delta sync.",
        "supabaseConfigMissing"
      )];
      renderValidation();
      renderSaveState();
      return;
    }

    if (!db || typeof db.saveChanges !== "function") {
      state.pendingDbChanges = null;
      state.dbReady = false;
      state.syncIssues = [makeSupabaseSyncIssue(
        "Saved the shared keynote file, but the Supabase delta save API was not available.",
        "supabaseClientMissing"
      )];
      renderValidation();
      renderSaveState();
      return;
    }

    if (!state.dbReady || !state.dbSnapshot || !state.dbSnapshot.libraryId) {
      syncSavedFileSnapshot(
        db,
        filePayload,
        fileMessage,
        "Supabase library was reattached from the saved file."
      );
      return;
    }

    setStatus({
      status: "syncing",
      message: "Saved shared keynote file. Updating changed Supabase rows..."
    });

    db.saveChanges({
      libraryKey: filePayload.libraryKey,
      clientId: client.clientId,
      clientName: client.clientName,
      baseDatasetVersion: baseDatasetVersion,
      changes: pendingChanges
    }).then(function (result) {
      state.pendingDbChanges = null;

      if ((result.status || "") === "conflict") {
        state.dbReady = false;
        state.syncIssues = makeSupabaseConflictIssues(result);
        if (result.snapshot) {
          applySnapshotMetadata(result.snapshot);
        }
        setStatus({
          status: "conflict",
          message: (fileMessage || "Saved shared keynote file.") + " Supabase delta sync has conflicts."
        });
        renderValidation();
        renderSaveState();
        return;
      }

      state.dbReady = true;
      state.syncIssues = [];
      applySupabaseSnapshotResult(
        result,
        fileMessage,
        "Supabase delta sync complete: " + describeSupabaseDeltaResult(result) + "."
      );
    }).catch(function (error) {
      if (isMissingSupabaseLibraryError(error)) {
        syncSavedFileSnapshot(
          db,
          filePayload,
          fileMessage,
          "Supabase library was recreated from the saved file."
        );
        return;
      }
      if (isInvalidSupabaseUuidError(error)) {
        syncSavedFileSnapshot(
          db,
          filePayload,
          fileMessage,
          "Supabase rejected a missing row ID, so the mirror was recovered from the saved file."
        );
        return;
      }

      state.pendingDbChanges = null;
      state.dbReady = false;
      state.syncIssues = [makeSupabaseSyncIssue(
        "Saved the shared keynote file, but Supabase delta sync failed: " + (error.message || error),
        "supabaseDeltaSyncFailed"
      )];
      renderValidation();
      renderSaveState();
      setStatus({
        status: "warning",
        message: (fileMessage || "Saved shared keynote file.") + " Supabase delta sync failed."
      });
    });
  }

  function setStatusFromPayload(payload) {
    var status = payload.status || "idle";
    var message = payload.message || "";
    if (status === "invalidFormat") {
      message = message || "Validation errors must be fixed before saving.";
    }
    setStatus({ status: status, message: message });
  }

  function applyData(payload) {
    var previousSelection = selectedEntry();
    var previousKey = previousSelection ? previousSelection.key : "";
    var selected = null;
    var preferences;

    state.loadGeneration += 1;
    state.payload = payload || {};
    state.pendingStorageMode = null;
    if (state.setupDocumentKey !== state.payload.documentKey) {
      state.setupMode = null;
      state.manualSetup = false;
      state.setupDocumentKey = state.payload.documentKey;
    }
    if (state.payload.status === "ready") { state.manualSetup = false; }
    state.setupFeedback = null;
    preferences = state.payload.preferences || {};
    setPlacementMode(preferences.placementMode || state.payload.placementMode || state.placementMode);
    state.entries = (state.payload.entries || []).map(normalizeEntry);
    state.modelHealth = normalizeModelHealth(state.payload.modelHealth || {});
    state.modelIssueResolutions = {};
    state.placedKeynotesOpen = false;
    state.placedKeynoteFocusKey = "";
    state.sheetVisibleKeynotes = Object.keys(state.modelHealth.placedKeyMap || {}).length
      ? state.modelHealth.placedKeyMap
      : normalizeSheetVisibleKeynotes(state.payload.sheetVisibleKeynotes || {});
    state.otherModelKeynotes = {};
    state.sourceIssues = (state.payload.issues || []).filter(sourceIssueBlocksSave);
    state.operationIssues = [];
    state.collapsedEntryIds = {};
    state.saving = false;
    clearRemoteEntryState();

    if (previousKey) {
      selected = state.entries.filter(function (entry) {
        return entry.key === previousKey;
      })[0] || null;
    }

    if (selected) {
      setSelectionForEntry(selected);
    } else {
      state.selectedDivisionId = null;
      state.selectedNoteId = null;
      state.selectedId = null;
      ensureSelection();
    }

    setDirty(false);
    rememberBaseline();
    resetHistory();
    setStatusFromPayload(state.payload);
    maybeAutoOpenSafeMode();
    renderAll();
  }

  function loadData(payload) {
    if (state.dirty) {
      if (state.allowNextLoad) {
        state.allowNextLoad = false;
      } else if (!confirmDiscardChanges("Reloading keynote data will discard unsaved edits. Continue?")) {
        setStatus({ status: "warning", message: "Reload canceled; unsaved changes were kept." });
        return;
      }
    } else {
      state.allowNextLoad = false;
    }

    clearLocalEditClaims();
    if (dbManager()) { dbManager().unsubscribe(); }
    state.dbReady = false;
    state.dbSnapshot = null;
    state.dbInitializing = false;
    state.familySyncing = false;
    if (!payload || !state.pendingFamilySync || state.pendingFamilySync.libraryKey !== payload.libraryKey) { state.pendingFamilySync = null; }
    state.analyticsRequestedOnOpen = false;
    state.lastAnalyticsResult = null;
    state.syncIssues = [];
    state.operationIssues = [];
    state.remotePending = false;
    state.remoteEntrySnapshot = null;
    state.remoteEntriesPending = false;
    state.remoteEditClaims = {};
    applyData(payload);
    rememberBaseline();
    attachSupabaseLibrary(state.payload, "load");
  }

  function updateEntryField(entryId, fieldName, value, shouldRender, trackFieldHistory) {
    var entry = findEntryById(entryId);
    var oldKey;
    var nextValue;

    if (!entry) {
      return false;
    }
    if (blockForSafeMode("Editing")) {
      return false;
    }
    if (isEntryRemotelyClaimed(entry)) {
      setStatus({ status: "warning", message: editClaimTitle(entry) || "This keynote is being edited by another user." });
      renderAll();
      return false;
    }

    nextValue = fieldName === "text" ? text(value) : trim(value);
    if (text(entry[fieldName]) === nextValue) {
      return false;
    }

    if (trackFieldHistory !== false) {
      noteFieldEditMutation(entryId, fieldName);
    }

    if (fieldName === "key") {
      oldKey = entry.key;
      entry.key = nextValue;
      if (oldKey && oldKey !== nextValue) {
        state.entries.forEach(function (candidate) {
          if (candidate.parentKey === oldKey) {
            candidate.parentKey = nextValue;
          }
        });
      }
    } else if (fieldName === "text") {
      entry.text = nextValue;
    } else if (fieldName === "parentKey") {
      entry.parentKey = nextValue;
    }

    updateDirtyFromEditorState();
    if (fieldName === "key" || fieldName === "text") {
      syncLocalEditClaims();
    }

    if (shouldRender) {
      renderAll();
      return true;
    }

    renderMeta();
    renderValidation();
    renderSaveState();
    syncSelectionClasses();
    return true;
  }

  function addRemoteReservedKeys(map) {
    var remoteSnapshot = currentRemoteEntrySnapshot();

    Object.keys(state.remoteEditClaims || {}).forEach(function (claimKey) {
      var key;
      if (claimKey.indexOf("key:") !== 0) {
        return;
      }
      key = trim(claimKey.slice(4));
      if (key) {
        map[key] = true;
      }
    });

    ((remoteSnapshot && remoteSnapshot.entries) || []).forEach(function (entry) {
      var key = trim(entry.key);
      if (key) {
        map[key] = true;
      }
    });
  }

  function makeUniqueKey(baseKey) {
    var base = trim(baseKey) || "NEW";
    var existing = {};
    var candidate = base;
    var index = 1;

    state.entries.forEach(function (entry) {
      existing[entry.key] = true;
    });
    addRemoteReservedKeys(existing);

    while (existing[candidate]) {
      candidate = base + "-" + index;
      index += 1;
    }

    return candidate;
  }

  function makeRootKey() {
    var max = 0;
    rootEntries().forEach(function (entry) {
      var match = trim(entry.key).match(/^\d+$/);
      var number;
      if (match) {
        number = Number(entry.key);
        if (number > max) {
          max = number;
        }
      }
    });
    return makeUniqueKey(("0" + (max + 1)).slice(-2));
  }

  function normalizeChildKeyPrefix(parentKey) {
    var value = trim(parentKey);
    var division = value.match(/^DIVISION\s+(\d+)$/i);

    return division ? divisionCode(division[1]) : (value || "NEW");
  }

  function padNumber(value, width) {
    var result = String(value);

    while (result.length < width) {
      result = "0" + result;
    }

    return result;
  }

  function makeChildKey(parentKey) {
    var normalizedParentKey = trim(parentKey);
    var prefix = normalizeChildKeyPrefix(parentKey);
    var existing = {};
    var max = 0;
    var width = 2;
    var bestPrefix = prefix;
    var nextNumber;
    var candidate;
    var match;

    state.entries.forEach(function (entry) {
      var key = trim(entry.key);
      var suffixNumber;
      existing[key] = true;

      if (trim(entry.parentKey) !== normalizedParentKey) {
        return;
      }

      match = key.match(/^(.+)\.(\d+)$/);
      if (!match) {
        return;
      }

      suffixNumber = Number(match[2]);
      if (isNaN(suffixNumber)) {
        return;
      }

      if (suffixNumber > max) {
        max = suffixNumber;
        bestPrefix = match[1];
        width = match[2].length;
      }
    });
    addRemoteReservedKeys(existing);

    nextNumber = max + 1;
    while (nextNumber < 10000) {
      candidate = bestPrefix + "." + padNumber(nextNumber, width);
      if (!existing[candidate]) {
        return candidate;
      }
      nextNumber += 1;
    }

    return makeUniqueKey(bestPrefix + ".NEW");
  }

  function addRoot() {
    var historyState;

    if (blockForSafeMode("Adding keynotes")) {
      return;
    }

    historyState = beginHistoryMutation();
    var entry = {
      id: makeLocalId(),
      key: makeRootKey(),
      text: "New division",
      parentKey: "",
      lineNumber: null,
      originalIndex: state.entries.length
    };
    state.entries.push(entry);
    state.selectedDivisionId = entry.id;
    state.selectedNoteId = null;
    state.selectedId = entry.id;
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Add parent", historyState);
    renderAll();
  }

  function selectedSequenceParentEntry() {
    var selectedNote = selectedNoteEntry();
    var parentKey;

    if (!selectedNote) {
      return selectedDivisionEntry();
    }

    parentKey = trim(selectedNote.parentKey);
    return parentKey ? entriesByKey()[parentKey] || null : null;
  }

  function addNoteUnderParent(parent, missingParentMessage) {
    var entry;
    var historyState;

    if (blockForSafeMode("Adding keynotes")) {
      return;
    }

    if (!parent) {
      setStatus({
        status: "error",
        message: missingParentMessage || "Select a division or keynote parent before adding a note."
      });
      return;
    }
    if (isEntryRemotelyClaimed(parent)) {
      setStatus({ status: "warning", message: editClaimTitle(parent) || "This keynote parent is being edited by another user." });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();
    entry = {
      id: makeLocalId(),
      key: makeChildKey(parent.key),
      text: "New keynote",
      parentKey: parent.key,
      lineNumber: null,
      originalIndex: state.entries.length
    };
    state.entries.push(entry);
    setSelectionForEntry(entry);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Add keynote", historyState);
    renderAll();
  }

  function addNoteInSequence() {
    var selectedNote = selectedNoteEntry();
    var missingParentMessage = "Select a division or keynote row before adding a note in sequence.";

    if (!selectedNote) {
      addNoteUnderParent(selectedDivisionEntry(), missingParentMessage);
      return;
    }

    addNoteInSequenceForEntry(selectedNote);
  }

  function addNoteInSequenceForEntry(entry) {
    var parentKey = trim(entry && entry.parentKey);
    var parent = parentKey ? entriesByKey()[parentKey] || null : null;
    var missingParentMessage = "Select a keynote with a parent before adding a note in sequence.";

    if (entry) {
      parentKey = trim(entry.parentKey);
      missingParentMessage = parentKey
        ? "Parent key '" + parentKey + "' was not found. Fix the parent before adding a note in sequence."
        : "Select a keynote with a parent before adding a note in sequence.";
    }

    addNoteUnderParent(parent, missingParentMessage);
  }

  function addSubNote() {
    addNoteUnderParent(
      selectedNoteEntry(),
      "Select a keynote row before adding a sub-note."
    );
  }

  function actionTargetEntry() {
    return selectedNoteEntry() || selectedDivisionEntry();
  }

  function duplicateSelected() {
    var entry = actionTargetEntry();
    var copy;
    var historyState;

    if (!entry) {
      return;
    }
    if (blockForSafeMode("Duplicating keynotes")) {
      return;
    }
    if (isEntryRemotelyClaimed(entry)) {
      setStatus({ status: "warning", message: editClaimTitle(entry) || "This keynote is being edited by another user." });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();
    copy = {
      id: makeLocalId(),
      key: makeUniqueKey(entry.key + "-COPY"),
      text: entry.text,
      parentKey: entry.parentKey,
      lineNumber: null,
      originalIndex: state.entries.length
    };
    state.entries.push(copy);
    setSelectionForEntry(copy);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Duplicate keynote", historyState);
    renderAll();
  }

  function deleteEntry(entry) {
    var historyState;

    if (!entry) {
      return;
    }
    if (blockForSafeMode("Deleting keynotes")) {
      return;
    }
    if (isEntryRemotelyClaimed(entry)) {
      setStatus({ status: "warning", message: editClaimTitle(entry) || "This keynote is being edited by another user." });
      renderAll();
      return;
    }

    if (childCount(entry.key)) {
      setStatus({
        status: "error",
        message: "Delete child keynotes before deleting parent key '" + entry.key + "'."
      });
      return;
    }

    historyState = beginHistoryMutation();
    state.entries = state.entries.filter(function (candidate) {
      return candidate.id !== entry.id;
    });
    delete state.collapsedEntryIds[entry.id];

    if (state.selectedNoteId === entry.id) {
      state.selectedNoteId = null;
    }
    if (state.selectedDivisionId === entry.id) {
      state.selectedDivisionId = null;
    }
    state.selectedId = null;
    ensureSelection();
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Delete keynote", historyState);
    renderAll();
  }

  function deleteSelected() {
    var entry = actionTargetEntry();
    var deleteButton = byId("delete-row");

    if (entry && !trim(entry.parentKey) && deleteButton) {
      openParentActionMenu(entry, deleteButton, true);
      return;
    }
    deleteEntry(entry);
  }

  function moveNoteToDivision(entry, division) {
    var historyState;

    if (!entry || !division || trim(division.parentKey)) {
      setStatus({ status: "error", message: "Select a valid division before moving this keynote." });
      return;
    }
    if (blockForSafeMode("Moving keynotes")) {
      return;
    }
    if (isEntryRemotelyClaimed(entry)) {
      setStatus({ status: "warning", message: editClaimTitle(entry) || "This keynote is being edited by another user." });
      renderAll();
      return;
    }
    if (trim(entry.parentKey) === trim(division.key)) {
      setStatus({
        status: "ready",
        message: "Keynote '" + (entry.key || "new keynote") + "' is already in division " + divisionTitle(division) + "."
      });
      return;
    }

    historyState = beginHistoryMutation();
    entry.parentKey = division.key;
    setSelectionForEntry(entry);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Move keynote", historyState);
    renderAll();
    setStatus({
      status: "ready",
      message: "Moved keynote '" + (entry.key || "new keynote") + "' to division " + divisionTitle(division) + "."
    });
  }

  function promoteNoteToParent(entry) {
    var historyState;

    if (!entry || !trim(entry.parentKey)) {
      setStatus({ status: "warning", message: "This keynote is already a parent." });
      return;
    }
    if (blockForSafeMode("Promoting keynotes")) {
      return;
    }
    if (isEntryRemotelyClaimed(entry)) {
      setStatus({ status: "warning", message: editClaimTitle(entry) || "This keynote is being edited by another user." });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();
    entry.parentKey = "";
    setSelectionForEntry(entry);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Promote keynote", historyState);
    renderAll();
    setStatus({
      status: "ready",
      message: "Promoted keynote '" + (entry.key || "new keynote") + "' to a parent."
    });
  }

  function demoteParentToNote(entry, destination) {
    var historyState;

    if (!entry || trim(entry.parentKey) || !destination || trim(destination.parentKey) || entry.id === destination.id) {
      setStatus({ status: "error", message: "Select another valid parent before demoting this parent." });
      return;
    }
    if (blockForSafeMode("Demoting parents")) {
      return;
    }
    if (isEntryRemotelyClaimed(entry)) {
      setStatus({ status: "warning", message: editClaimTitle(entry) || "This parent is being edited by another user." });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();
    entry.parentKey = destination.key;
    setSelectionForEntry(entry);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Demote parent", historyState);
    renderAll();
    setStatus({
      status: "ready",
      message: "Demoted parent '" + (entry.key || "new parent") + "' to a note under parent " + divisionTitle(destination) + "."
    });
  }

  function deleteParentAndSubnotes(entry) {
    var entriesToDelete;
    var claimedEntry;
    var deleteIds = {};
    var historyState;

    if (!entry || trim(entry.parentKey)) {
      return;
    }
    if (blockForSafeMode("Deleting parents")) {
      return;
    }

    entriesToDelete = [entry].concat(descendantEntriesFor(entry));
    claimedEntry = firstRemotelyClaimedEntry(entriesToDelete);
    if (claimedEntry) {
      setStatus({
        status: "warning",
        message: editClaimTitle(claimedEntry) || "A keynote in this parent is being edited by another user."
      });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();
    entriesToDelete.forEach(function (candidate) {
      deleteIds[candidate.id] = true;
      delete state.collapsedEntryIds[candidate.id];
    });
    state.entries = state.entries.filter(function (candidate) {
      return !deleteIds[candidate.id];
    });
    if (deleteIds[state.selectedDivisionId]) {
      state.selectedDivisionId = null;
    }
    if (deleteIds[state.selectedNoteId]) {
      state.selectedNoteId = null;
    }
    state.selectedId = state.selectedNoteId || state.selectedDivisionId;
    ensureSelection();
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Delete parent and subnotes", historyState);
    renderAll();
    setStatus({
      status: "ready",
      message: "Deleted parent '" + (entry.key || "new parent") + "' and " +
        formatNumber(entriesToDelete.length - 1) + " subnote(s)."
    });
  }

  function deleteParentAndMoveSubnotes(entry, destination) {
    var directChildren;
    var claimedEntry;
    var historyState;

    if (
      !entry ||
      trim(entry.parentKey) ||
      !destination ||
      trim(destination.parentKey) ||
      entry.id === destination.id
    ) {
      setStatus({ status: "error", message: "Select another valid parent before moving these subnotes." });
      return;
    }
    if (blockForSafeMode("Deleting parents")) {
      return;
    }

    directChildren = directChildEntriesFor(entry);
    claimedEntry = firstRemotelyClaimedEntry([entry].concat(directChildren));
    if (claimedEntry) {
      setStatus({
        status: "warning",
        message: editClaimTitle(claimedEntry) || "A keynote being moved is currently edited by another user."
      });
      renderAll();
      return;
    }

    historyState = beginHistoryMutation();
    directChildren.forEach(function (child) {
      child.parentKey = destination.key;
    });
    state.entries = state.entries.filter(function (candidate) {
      return candidate.id !== entry.id;
    });
    delete state.collapsedEntryIds[entry.id];
    setSelectionForEntry(destination);
    markDirty();
    syncLocalEditClaims();
    completeHistoryMutation("Delete parent and move subnotes", historyState);
    renderAll();
    setStatus({
      status: "ready",
      message: "Deleted parent '" + (entry.key || "new parent") + "' and moved its " +
        formatNumber(directChildren.length) + " direct subnote(s) to parent " + divisionTitle(destination) + "."
    });
  }

  function uppercaseNoteText(entry) {
    var upperText;
    var historyState;

    if (!entry) {
      return;
    }
    upperText = text(entry.text).toUpperCase();
    if (upperText === entry.text) {
      setStatus({
        status: "ready",
        message: "Text for keynote '" + (entry.key || "new keynote") + "' is already uppercase."
      });
      return;
    }

    historyState = beginHistoryMutation();
    if (!updateEntryField(entry.id, "text", upperText, true, false)) {
      return;
    }
    completeHistoryMutation("Convert keynote text to uppercase", historyState);
    setStatus({
      status: "ready",
      message: "Converted text for keynote '" + (entry.key || "new keynote") + "' to uppercase."
    });
  }

  function refreshData() {
    if (state.saving || state.storageBusy || state.familySyncing || state.analyticsCollecting) { return; }
    var shouldAllowLoad = state.dirty;

    if (!confirmDiscardChanges("Refresh will discard unsaved keynote edits in this window. Continue?")) {
      return;
    }

    setStatus({ status: "warning", message: "Refreshing keynote file..." });
    clearLocalEditClaims().then(function () {
      if (postWebViewMessage({ type: "refreshData" })) {
        state.allowNextLoad = shouldAllowLoad;
      } else {
        state.allowNextLoad = false;
      }
    });
  }

  function requestRefresh() {
    refreshData();
  }

  function collectAnalytics() {
    var settings = (state.payload && state.payload.supabase) || {};
    var db = dbManager();

    if (projectSetupActive() || state.analyticsCollecting || state.saving || state.storageBusy) {
      return;
    }

    if (!state.payload || !state.payload.libraryKey) {
      setStatus({ status: "error", message: "No keynote library is available for analytics." });
      return;
    }

    if (!settings.configured) {
      setStatus({ status: "warning", message: "Supabase is not configured, so analytics cannot be collected." });
      return;
    }

    if (state.dbInitializing) {
      setStatus({ status: "warning", message: "Supabase is still attaching. Try collecting analytics again in a moment." });
      return;
    }

    if (!state.dbReady) {
      setStatus({ status: "warning", message: "Supabase is not ready. Refresh or configure Supabase before collecting analytics." });
      return;
    }

    if (!db || typeof db.syncAnalytics !== "function") {
      setStatus({ status: "warning", message: "The Supabase analytics API did not load." });
      return;
    }

    state.analyticsCollecting = true;
    renderSaveState();
    setStatus({ status: "warning", message: "Collecting keynote analytics from Revit..." });

    if (!postWebViewMessage({ type: "collectAnalytics" })) {
      state.analyticsCollecting = false;
      renderSaveState();
    }
  }

  function collectAnalyticsOnOpen() {
    if (state.analyticsRequestedOnOpen || !state.dbReady) {
      return;
    }

    state.analyticsRequestedOnOpen = true;
    collectAnalytics();
  }

  function handleAnalyticsResult(result) {
    var analytics;

    result = result || {};
    analytics = result.analytics || null;

    if ((result.status || "") !== "ready" || !analytics) {
      state.analyticsCollecting = false;
      state.operationIssues = (result.issues || []).map(function (issue) {
        return makeIssue(
          "warning",
          issue.message || result.message || "Could not collect keynote analytics.",
          issue.key || "",
          issue.code || "analyticsCollectionFailed"
        );
      });
      renderValidation();
      renderSaveState();
      setStatus({
        status: result.status || "error",
        message: result.message || "Could not collect keynote analytics."
      });
      return;
    }

    applyAnalyticsResultToUi(analytics, result.modelHealth || (analytics && analytics.modelHealth));
    if (isAnnotationOnly(analytics) && (!state.dbReady || state.familySyncing)) {
      state.analyticsCollecting = false;
      renderSaveState();
      setStatus({ status: "warning", message: (result.message || "Collected local analytics.") + " Supabase analytics sync is unavailable. Refresh and retry." });
      return;
    }
    setStatus({ status: "syncing", message: "Syncing keynote analytics to Supabase..." });

    syncAnalyticsResult(analytics).then(function (syncResult) {
      state.analyticsCollecting = false;
      state.operationIssues = result.issues || [];
      applyOtherModelUsageResult(syncResult, true);
      renderValidation();
      renderSaveState();
      setStatus({
        status: "ready",
        message: (result.message || "Collected keynote analytics.") + " Supabase sync complete."
      });
      return syncResult;
    }).catch(function (error) {
      state.analyticsCollecting = false;
      state.operationIssues = [makeIssue(
        "warning",
        "Collected keynote analytics, but Supabase sync failed: " + (error.message || error),
        "",
        "analyticsSyncFailed"
      )];
      renderValidation();
      renderSaveState();
      setStatus({
        status: "warning",
        message: "Collected keynote analytics, but Supabase sync failed."
      });
    });
  }

  function saveData() {
    if (state.saving || state.storageBusy || state.familySyncing) { return; }
    if (isAnnotationOnly()) { saveAnnotationLibrary(); }
    else { saveDataToSource(); }
  }

  function saveDataToSource() {
    var issues = validateAll();
    var payload;

    renderValidation();

    if (blockForSafeMode("Save")) {
      return;
    }

    if (hasErrorIssues(issues)) {
      setStatus({ status: "error", message: "Fix validation errors before saving." });
      return;
    }

    if (hasBlockingSourceIssue()) {
      setStatus({ status: "error", message: "The shared keynote file is not available for saving. Check the warning details and refresh." });
      return;
    }

    if (!sourceAvailable()) {
      setStatus({ status: "error", message: "No keynote library is available to save." });
      return;
    }

    state.pendingDbChanges = isAnnotationOnly() ? null : buildPendingDbChanges();

    payload = {
      storageMode: state.payload.storageMode || "file",
      keynotePath: state.payload.keynotePath,
      encoding: state.payload.encoding || "utf-8",
      lineEnding: state.payload.lineEnding || "\r\n",
      lastWriteUtc: state.payload.lastWriteUtc,
      fileHash: state.payload.fileHash,
      sourceHasMalformed: hasSourceIssueCode("malformedLine"),
      modelIssueResolutions: Object.keys(state.modelIssueResolutions).map(function (resolutionId) {
        return state.modelIssueResolutions[resolutionId];
      }),
      baselineEntries: state.baselineEntries.map(function (entry) {
        return {
          id: entry.id,
          key: trim(entry.key),
          text: trim(entry.text),
          parentKey: trim(entry.parentKey),
          lineNumber: entry.lineNumber || null
        };
      }),
      entries: state.entries.map(function (entry) {
        return {
          id: entry.id,
          key: trim(entry.key),
          text: trim(entry.text),
          parentKey: trim(entry.parentKey),
          lineNumber: entry.lineNumber
        };
      })
    };

    state.saving = true;
    state.syncIssues = [];
    state.operationIssues = [];
    renderSaveState();
    setStatus({ status: "syncing", message: "Merging edits into the shared keynote file..." });

    if (!postWebViewMessage({ type: "saveKeynotes", payload: payload })) {
      state.saving = false;
      state.pendingDbChanges = null;
      renderSaveState();
    }
  }

  function handleSaveResult(result) {
    var pendingChanges = state.pendingDbChanges;
    var fileMessage;

    result = result || {};
    state.saving = false;

    if ((result.status || "") === "conflict") {
      state.pendingDbChanges = null;
      state.syncIssues = result.issues || [makeIssue(
        "error",
        result.message || "Some keynote rows changed in the shared file before your save.",
        "",
        "rowConflict"
      )];
      setStatus({
        status: "conflict",
        message: result.message || "Some keynote rows changed in the shared file before your save."
      });
      renderValidation();
      renderSaveState();
      return;
    }

    if ((result.status || "") === "ready" && result.payload) {
      applyData(result.payload);
      state.operationIssues = (result.issues || []).filter(function (issue) {
        return !sourceIssueBlocksSave(issue);
      });
      rememberBaseline();
      fileMessage = result.backupPath
        ? (result.message || "") + " Backup: " + result.backupPath
        : (result.message || "");
      setStatus({
        status: "ready",
        message: fileMessage
      });
      clearLocalEditClaims();
      renderValidation();
      savePendingDbChanges(result.payload, pendingChanges, fileMessage);
      return;
    } else if ((result.status || "") !== "ready") {
      state.pendingDbChanges = null;
      state.syncIssues = result.issues || [];
    }

    setStatus({
      status: result.status || "idle",
      message: result.backupPath
        ? (result.message || "") + " Backup: " + result.backupPath
        : (result.message || "")
    });

    if ((result.status || "") !== "ready") {
      renderValidation();
      renderSaveState();
    }
  }

  function closeWindow() {
    if (state.saving || state.storageBusy || state.familySyncing) {
      setStatus({ status: "warning", message: "Wait for the current keynote operation to finish before closing." });
      return;
    }
    var discardConfirmed = state.dirty;

    if (!confirmDiscardChanges("Close the manager and discard unsaved keynote edits in this window?")) {
      return;
    }

    clearLocalEditClaims().then(function () {
      if (postWebViewMessage({ type: "closeWindow", discardConfirmed: discardConfirmed })) {
        return;
      }

      try {
        globalScope.close();
      } catch (ignore) {
        // Browser fallback only.
      }
    });
  }

  function setSupabaseSettingsMessage(message, isError) {
    var element = byId("supabase-settings-message");
    if (element) {
      element.textContent = message;
      element.setAttribute("data-error", isError ? "true" : "false");
    }
  }

  function handleSupabaseSettingsResult(result) {
    state.storageBusy = false;
    result = result || {};
    if (result.status === "ready" && result.payload) {
      state.allowNextLoad = true;
      setSettingsOpen(false);
      loadData(result.payload);
    } else {
      setSupabaseSettingsMessage(result.message || "Could not save the Supabase connection. Try again.", true);
      syncLocalEditClaims({ force: true });
      renderMeta();
    }
  }

  function configureSupabase() {
    if (state.saving || state.storageBusy || state.familySyncing || state.dbInitializing || state.analyticsCollecting) { return; }
    var form = byId("supabase-settings-form");
    var url = trim(byId("supabase-project-url").value).replace(/\/+$/, "");
    var key = trim(byId("supabase-publishable-key").value);
    if (!form.reportValidity()) { return; }
    try {
      var parsed = new URL(url);
      if (!/^https?:$/.test(parsed.protocol) || !parsed.hostname || parsed.username || parsed.password ||
          parsed.search || parsed.hash || /\s/.test(url)) { throw new Error(); }
    } catch (error) {
      setSupabaseSettingsMessage("Enter a valid Supabase project URL beginning with https:// or http://.", true);
      return;
    }
    if (!key || /\s/.test(key)) {
      setSupabaseSettingsMessage("Enter a publishable key or legacy anon key without spaces.", true);
      return;
    }
    if (state.dirty && !confirmDiscardChanges("Changing Supabase settings will reload keynote data and discard unsaved edits. Continue?")) {
      return;
    }

    state.storageBusy = true;
    renderMeta();
    setSupabaseSettingsMessage("Saving connection and reloading the library...");
    clearLocalEditClaims().then(function () {
      if (!postWebViewMessage({ type: "configureSupabase", payload: { url: url, anonKey: key } })) {
        handleSupabaseSettingsResult({ status: "error", message: "Could not send settings to Revit. Try again." });
      }
    }).catch(function () {
      handleSupabaseSettingsResult({ status: "error", message: "Could not prepare the connection change. Try again." });
    });
  }

  function bindDivisionInput(id, fieldName) {
    var input = byId(id);
    if (!input) {
      return;
    }

    input.addEventListener("focus", function () {
      var entry = selectedDivisionEntry();
      if (entry) {
        beginFieldEdit(entry.id, fieldName);
      }
    });

    if (fieldName === "key") {
      input.addEventListener("dblclick", function (event) {
        event.preventDefault();
        unlockKeyInput(input);
      });
    }

    input.addEventListener("input", function () {
      var entry = selectedDivisionEntry();
      if (entry) {
        updateEntryField(entry.id, fieldName, input.value, false);
      }
    });
    input.addEventListener("blur", function () {
      if (fieldName === "key") {
        lockKeyInput(input);
      }
      finishActiveFieldEdit();
      deferRenderAllWhenEditingSettles();
    });
  }

  function bindClick(id, handler) {
    var button = byId(id);
    if (button) {
      button.addEventListener("click", handler);
    }
  }

  function noteKeyColumnMaxWidth() {
    var shell = byId("notes-section-body");
    var availableWidth = shell ? shell.clientWidth : 0;

    if (!availableWidth) {
      return NOTE_KEY_COLUMN_DEFAULT_WIDTH;
    }

    return Math.max(
      NOTE_KEY_COLUMN_MIN_WIDTH,
      availableWidth - NOTE_ACTION_COLUMN_WIDTH - NOTE_DESCRIPTION_COLUMN_MIN_WIDTH
    );
  }

  function setNoteKeyColumnWidth(width) {
    var table = document.querySelector(".note-table");
    var handle = byId("note-key-resize-handle");
    var maxWidth = noteKeyColumnMaxWidth();
    var nextWidth = Math.max(
      NOTE_KEY_COLUMN_MIN_WIDTH,
      Math.min(maxWidth, Math.round(Number(width) || NOTE_KEY_COLUMN_DEFAULT_WIDTH))
    );

    state.noteKeyColumnWidth = nextWidth;
    if (table) {
      table.style.setProperty("--note-key-column-width", nextWidth + "px");
    }
    if (handle) {
      handle.setAttribute("aria-valuemax", String(maxWidth));
      handle.setAttribute("aria-valuenow", String(nextWidth));
    }
  }

  function bindNoteKeyColumnResize() {
    var handle = byId("note-key-resize-handle");
    var resizeState = null;

    if (!handle) {
      return;
    }

    function finishResize(event) {
      if (!resizeState) {
        return;
      }
      if (event && event.pointerId !== undefined && handle.hasPointerCapture(event.pointerId)) {
        handle.releasePointerCapture(event.pointerId);
      }
      resizeState = null;
      handle.classList.remove("is-active");
      document.body.classList.remove("is-resizing-note-column");
    }

    handle.addEventListener("pointerdown", function (event) {
      if (event.button !== 0) {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      resizeState = {
        pointerId: event.pointerId,
        startX: event.clientX,
        startWidth: state.noteKeyColumnWidth
      };
      handle.setPointerCapture(event.pointerId);
      handle.classList.add("is-active");
      document.body.classList.add("is-resizing-note-column");
    });

    handle.addEventListener("pointermove", function (event) {
      if (!resizeState || event.pointerId !== resizeState.pointerId) {
        return;
      }
      setNoteKeyColumnWidth(resizeState.startWidth + event.clientX - resizeState.startX);
    });

    handle.addEventListener("pointerup", finishResize);
    handle.addEventListener("pointercancel", finishResize);
    handle.addEventListener("lostpointercapture", finishResize);

    handle.addEventListener("dblclick", function (event) {
      event.preventDefault();
      event.stopPropagation();
      setNoteKeyColumnWidth(NOTE_KEY_COLUMN_DEFAULT_WIDTH);
    });

    handle.addEventListener("keydown", function (event) {
      var step = event.shiftKey ? 25 : 10;
      var nextWidth;

      if (event.key === "ArrowLeft") {
        nextWidth = state.noteKeyColumnWidth - step;
      } else if (event.key === "ArrowRight") {
        nextWidth = state.noteKeyColumnWidth + step;
      } else if (event.key === "Home") {
        nextWidth = NOTE_KEY_COLUMN_MIN_WIDTH;
      } else if (event.key === "End") {
        nextWidth = noteKeyColumnMaxWidth();
      } else {
        return;
      }

      event.preventDefault();
      event.stopPropagation();
      setNoteKeyColumnWidth(nextWidth);
    });

    setNoteKeyColumnWidth(state.noteKeyColumnWidth);
  }

  function init() {
    bindClick("open-project-setup", openProjectSetup);
    bindClick("reconnect-keynote-file", requestReconnectFile);
    bindClick("project-setup-back", closeProjectSetup);
    var setupForm = byId("project-setup-form");
    if (setupForm) {
      setupForm.addEventListener("submit", function (event) {
        event.preventDefault();
        requestProjectSetup();
      });
    }
    ["setup-revit-keynotes", "setup-annotation-keynotes"].forEach(function (id) {
      var input = byId(id);
      if (input) {
        input.addEventListener("change", function () {
          state.setupMode = input.value;
          renderProjectSetup();
        });
      }
    });
    bindClick("open-settings", function () { setSettingsOpen(true); });
    bindClick("close-settings", function () { setSettingsOpen(false); });
    bindClick("open-about", function () { setAboutOpen(true); });
    bindClick("close-about", function () { setAboutOpen(false); });
    var settingsForm = byId("supabase-settings-form");
    if (settingsForm) {
      settingsForm.addEventListener("submit", function (event) {
        event.preventDefault();
        configureSupabase();
      });
    }
    bindStorageModeControls();
    bindClick("sync-annotation-family", function () { requestFamilySync(); });
    bindClick("create-keynote-file", function () { requestStorage("file", true); });
    bindClick("change-keynote-library", function () { requestLibraryAssociation("choose"); });
    bindClick("fork-keynote-library", function () { requestLibraryAssociation("fork"); });
    var searchInput = byId("search-input");
    var divisionSelectMenu = byId("division-select-menu");
    var placementFilterSelect = byId("placement-filter-select");
    var placementModeMenu = byId("placement-mode-menu");

    if (searchInput) {
      searchInput.addEventListener("input", function () {
        renderAll();
      });
    }

    if (divisionSelectMenu) {
      divisionSelectMenu.addEventListener("click", function (event) {
        var target = event.target.closest
          ? event.target.closest(".dropdown-item[data-division-id]")
          : null;
        if (!target) {
          return;
        }
        event.preventDefault();
        selectDivision(target.getAttribute("data-division-id"));
      });
    }

    if (placementModeMenu) {
      syncPlacementModeControl();
      placementModeMenu.addEventListener("click", function (event) {
        var option = event.target.closest
          ? event.target.closest("[data-placement-mode]")
          : null;
        if (!option) {
          return;
        }
        event.preventDefault();
        setPlacementMode(option.getAttribute("data-placement-mode"));
        postWebViewMessage({
          type: "placementModeChanged",
          placementMode: state.placementMode
        });
        renderNotes();
      });
    }

    if (placementFilterSelect) {
      syncPlacementFilterSelect();
      placementFilterSelect.addEventListener("change", function () {
        setPlacementFilter(placementFilterSelect.value);
        renderAll();
      });
    }

    document.addEventListener("click", function () {
      closeRowActionMenu(false);
    });
    document.addEventListener("keydown", function (event) {
      // Native dialogs handle Escape and keep keyboard focus inside the dialog.
      if ((byId("settings-dialog") && byId("settings-dialog").open) ||
          (byId("about-dialog") && byId("about-dialog").open)) { return; }
      if (event.key !== "Escape") {
        return;
      }
      if (state.placedKeynotesOpen) {
        event.preventDefault();
        setPlacedKeynotesOpen(false);
      } else if (state.modelIssuesOpen) {
        event.preventDefault();
        setModelIssuesOpen(false);
      } else if (activeRowActionMenu) {
        event.preventDefault();
        closeRowActionMenu(true);
      }
    });
    globalScope.addEventListener("resize", function () {
      closeRowActionMenu(false);
      setNoteKeyColumnWidth(state.noteKeyColumnWidth);
    });
    if (byId("notes-section-body")) {
      byId("notes-section-body").addEventListener("scroll", function () {
        closeRowActionMenu(false);
      });
    }
    if (document.querySelector(".division-list-wrap")) {
      document.querySelector(".division-list-wrap").addEventListener("scroll", function () {
        closeRowActionMenu(false);
      });
    }

    bindDivisionInput("division-key-input", "key");
    bindDivisionInput("division-text-input", "text");
    bindNoteKeyColumnResize();

    bindClick("division-more-button", function (event) {
      var entry = selectedDivisionEntry();
      if (entry) {
        event.preventDefault();
        event.stopPropagation();
        openParentActionMenu(entry, byId("division-more-button"), false);
      }
    });

    bindClick("review-pending", reviewPendingKeynotes);
    bindClick("close-pending", function () { byId("pending-dialog").close(); });
    bindClick("add-root", addRoot);
    bindClick("add-sequence", addNoteInSequence);
    bindClick("add-sub-note", addSubNote);
    bindClick("duplicate-row", duplicateSelected);
    bindClick("delete-row", deleteSelected);
    bindClick("toggle-divisions", toggleDivisionsSidebar);
    bindClick("warning-pill", toggleWarningSidebar);
    bindClick("model-health-pill", function () {
      setModelIssuesOpen(!state.modelIssuesOpen);
    });
    bindClick("review-model-issues", function () {
      queueScrollToNextUnresolvedModelIssue();
      setModelIssuesOpen(true);
    });
    bindClick("resolve-all-family-types", function () {
      resolveAllMissingKeysFromFamilyType();
    });
    bindClick("next-unresolved-issue", showNextUnresolvedModelIssue);
    bindClick("close-model-issues", function () {
      setModelIssuesOpen(false);
    });
    bindClick("model-issues-scrim", function () {
      setModelIssuesOpen(false);
    });
    bindClick("close-placed-keynotes", function () {
      setPlacedKeynotesOpen(false);
    });
    bindClick("placed-keynotes-scrim", function () {
      setPlacedKeynotesOpen(false);
    });
    bindClick("acknowledge-model-health", acknowledgeModelHealthReview);
    bindClick("safe-mode-unlock", acknowledgeModelHealthReview);
    bindClick("close-validation-sidebar", function () {
      setWarningSidebarOpen(false);
    });
    bindClick("refresh-data", refreshData);
    bindClick("collect-analytics", collectAnalytics);
    bindClick("undo-change", undoEditorChange);
    bindClick("redo-change", redoEditorChange);
    bindClick("save-data", saveData);
    bindClick("close-window", closeWindow);

    resetHistory();
    renderAll();
    postWebViewMessage({ type: "appReady" });
  }

  globalScope.ffeKeynotes = {
    loadData: loadData,
    setStatus: setStatus,
    handleSaveResult: handleSaveResult,
    handleAnalyticsResult: handleAnalyticsResult,
    handleStorageResult: handleStorageResult,
    handleFamilySyncResult: handleFamilySyncResult,
    handleModelIssueRepairResult: handleModelIssueRepairResult,
    handleSupabaseSettingsResult: handleSupabaseSettingsResult,
    requestRefresh: requestRefresh
  };

  if (typeof document !== "undefined") {
    document.addEventListener("DOMContentLoaded", init);
  }
}(typeof window !== "undefined" ? window : this));
