(function attachKeynoteDb(globalScope) {
  "use strict";

  var supabaseClient = null;
  var activeChannel = null;
  var currentLibraryId = "";
  var currentLibraryDatasetVersion = null;
  var activeEntriesChannel = null;
  var currentEntriesLibraryId = "";
  var activeClaimsChannel = null;
  var currentClaimsLibraryId = "";
  var activeAnalyticsChannel = null;
  var currentAnalyticsLibraryId = "";

  function text(value) {
    if (value === null || value === undefined) {
      return "";
    }
    return String(value);
  }

  function trim(value) {
    return text(value).replace(/^\s+|\s+$/g, "");
  }

  function getSupabaseGlobal() {
    return globalScope.supabase || null;
  }

  function makeError(error, fallbackMessage) {
    var message = fallbackMessage || "Supabase request failed.";
    if (error) {
      message = error.message || error.error_description || error.details || message;
    }
    return new Error(message);
  }

  function normalizeSnapshot(snapshot) {
    snapshot = snapshot || {};
    snapshot.entries = snapshot.entries || [];
    snapshot.datasetVersion = Number(snapshot.datasetVersion || snapshot.dataset_version || 0);
    snapshot.entryCount = Number(snapshot.entryCount || snapshot.entries.length || 0);
    snapshot.libraryId = text(snapshot.libraryId || snapshot.library_id);
    snapshot.libraryKey = text(snapshot.libraryKey || snapshot.library_key);
    snapshot.displayPath = text(snapshot.displayPath || snapshot.display_path);
    snapshot.documentTitle = text(snapshot.documentTitle || snapshot.document_title);
    snapshot.documentPath = text(snapshot.documentPath || snapshot.document_path);
    snapshot.sourceType = text(snapshot.sourceType || snapshot.source_type || "file");
    snapshot.encoding = text(snapshot.encoding || "utf-8");
    snapshot.lineEnding = snapshot.lineEnding || snapshot.line_ending || "\r\n";
    return snapshot;
  }

  function normalizeClaims(data) {
    data = data || {};
    data.libraryId = text(data.libraryId || data.library_id);
    data.libraryKey = text(data.libraryKey || data.library_key);
    data.claims = (data.claims || []).map(function (claim) {
      return {
        claimKey: text(claim.claimKey || claim.claim_key),
        dbId: text(claim.dbId || claim.db_id),
        key: text(claim.key || claim.keynote_key),
        clientId: text(claim.clientId || claim.client_id),
        clientName: text(claim.clientName || claim.client_name),
        updatedAt: text(claim.updatedAt || claim.updated_at)
      };
    });
    return data;
  }

  function rpc(functionName, args, options) {
    options = options || {};

    if (!supabaseClient) {
      return Promise.reject(new Error("Supabase is not configured."));
    }

    return supabaseClient.rpc(functionName, args || {}).then(function (response) {
      var data = response.data || {};
      if (response.error) {
        throw makeError(response.error);
      }
      if (data.status === "error") {
        throw new Error(data.message || "Supabase request failed.");
      }
      if (options.raw) {
        return data;
      }
      return normalizeSnapshot(data);
    });
  }

  function configure(settings) {
    var supabaseApi = getSupabaseGlobal();
    var url = trim(settings && settings.url);
    var anonKey = trim(settings && (settings.anonKey || settings.publishableKey));

    if (!supabaseApi || typeof supabaseApi.createClient !== "function") {
      throw new Error("The Supabase JavaScript client did not load.");
    }
    if (!url || !anonKey) {
      throw new Error("Supabase URL and publishable key are required.");
    }

    unsubscribe();
    supabaseClient = supabaseApi.createClient(url, anonKey, {
      auth: {
        persistSession: false,
        autoRefreshToken: false,
        detectSessionInUrl: false
      }
    });
    return supabaseClient;
  }

  function ensureLibrary(payload) {
    payload = payload || {};
    return rpc("ensure_keynote_library_association", {
      p_library_id: payload.libraryId || null,
      p_library_key: payload.libraryKey,
      p_file_key: payload.fileLibraryKey || payload.libraryKey,
      p_display_path: payload.displayPath || payload.keynotePath || "",
      p_encoding: payload.encoding || "utf-8",
      p_line_ending: payload.lineEnding || "\r\n",
      p_seed_entries: payload.entries || [],
      p_client_id: payload.clientId || "",
      p_client_name: payload.clientName || ""
    });
  }

  function getSnapshot(libraryKey) {
    return rpc("get_keynote_snapshot", {
      p_library_key: libraryKey
    });
  }

  function syncFileSnapshot(payload) {
    payload = payload || {};
    return rpc("sync_keynote_file_snapshot", {
      p_library_key: payload.libraryKey,
      p_display_path: payload.displayPath || payload.keynotePath || "",
      p_encoding: payload.encoding || "utf-8",
      p_line_ending: payload.lineEnding || "\r\n",
      p_file_hash: payload.fileHash || "",
      p_last_write_utc: payload.lastWriteUtc || null,
      p_entries: payload.entries || [],
      p_client_id: payload.clientId || "",
      p_client_name: payload.clientName || ""
    });
  }

  function saveChanges(payload) {
    payload = payload || {};
    return rpc("save_keynote_changes", {
      p_library_key: payload.libraryKey,
      p_client_id: payload.clientId || "",
      p_client_name: payload.clientName || "",
      p_base_dataset_version: payload.baseDatasetVersion || 0,
      p_changes: payload.changes || {}
    }, { raw: true }).then(function (data) {
      if (data && data.snapshot) {
        data.snapshot = normalizeSnapshot(data.snapshot);
      }
      if (data && data.status === "ready") {
        return normalizeSnapshot(data);
      }
      return data || {};
    });
  }

  function syncAnalytics(payload) {
    payload = payload || {};
    return rpc("sync_keynote_analytics", {
      p_library_key: payload.libraryKey,
      p_document_key: payload.documentKey,
      p_document_title: payload.documentTitle || "",
      p_document_path: payload.documentPath || "",
      p_central_path: payload.centralPath || "",
      p_document_key_source: payload.documentKeySource || "",
      p_summary: payload.summary || {},
      p_entries: payload.entries || [],
      p_client_id: payload.clientId || "",
      p_client_name: payload.clientName || ""
    }, { raw: true });
  }

  function getTemplate() {
    return rpc("get_keynote_template", { p_template_key: "ffe-divisions" }, { raw: true });
  }

  function saveAnnotationChanges(payload) {
    return rpc("save_annotation_keynote_changes", {
      p_library_key: payload.libraryKey,
      p_client_id: payload.clientId || "",
      p_client_name: payload.clientName || "",
      p_base_dataset_version: payload.baseDatasetVersion || 0,
      p_changes: payload.changes || {}
    });
  }

  function getOtherModelUsage(libraryKey, documentKey) {
    return rpc("get_keynote_other_model_usage", {
      p_library_key: libraryKey,
      p_document_key: documentKey || ""
    }, { raw: true });
  }

  function getEditClaims(libraryKey) {
    return rpc("get_keynote_edit_claims", {
      p_library_key: libraryKey
    }, { raw: true }).then(normalizeClaims);
  }

  function setEditClaims(payload) {
    payload = payload || {};
    return rpc("replace_keynote_edit_claims", {
      p_library_key: payload.libraryKey,
      p_client_id: payload.clientId || "",
      p_client_name: payload.clientName || "",
      p_claims: payload.claims || []
    }, { raw: true }).then(normalizeClaims);
  }

  function removeChannel(channel) {
    if (channel && supabaseClient && typeof supabaseClient.removeChannel === "function") {
      supabaseClient.removeChannel(channel);
    }
  }

  function unsubscribe() {
    var channel = activeChannel;
    var entriesChannel = activeEntriesChannel;
    var claimsChannel = activeClaimsChannel;
    var analyticsChannel = activeAnalyticsChannel;
    activeChannel = null;
    activeEntriesChannel = null;
    activeClaimsChannel = null;
    activeAnalyticsChannel = null;
    currentLibraryId = "";
    currentLibraryDatasetVersion = null;
    currentEntriesLibraryId = "";
    currentClaimsLibraryId = "";
    currentAnalyticsLibraryId = "";

    removeChannel(channel);
    removeChannel(entriesChannel);
    removeChannel(claimsChannel);
    removeChannel(analyticsChannel);
  }

  function subscribeLibrary(libraryId, clientId, handlers) {
    handlers = handlers || {};
    libraryId = text(libraryId);
    clientId = text(clientId);

    if (!supabaseClient || !libraryId) {
      return null;
    }
    if (currentLibraryId !== libraryId) { currentLibraryDatasetVersion = null; }
    if (handlers.datasetVersion !== undefined && handlers.datasetVersion !== null) {
      currentLibraryDatasetVersion = currentLibraryDatasetVersion === null ? Number(handlers.datasetVersion) :
        Math.max(currentLibraryDatasetVersion, Number(handlers.datasetVersion));
    }
    if (currentLibraryId === libraryId && activeChannel) {
      return activeChannel;
    }

    removeChannel(activeChannel);
    activeChannel = null;
    currentLibraryId = libraryId;
    activeChannel = supabaseClient.channel("keynote-library-" + libraryId)
      .on(
        "postgres_changes",
        {
          event: "UPDATE",
          schema: "public",
          table: "keynote_libraries",
          filter: "id=eq." + libraryId
        },
        function (payload) {
          var row = (payload && payload.new) || {};
          var nextClientId = text(row.last_saved_by_client_id);
          if (row.dataset_version !== undefined && row.dataset_version !== null) {
            var nextVersion = Number(row.dataset_version);
            // Analytics changes library metadata without changing keynote data.
            // Track the snapshot revision because Realtime's old row may only
            // contain the ID. Self notifications also advance this baseline.
            if (currentLibraryDatasetVersion !== null && nextVersion <= currentLibraryDatasetVersion) {
              return;
            }
            currentLibraryDatasetVersion = nextVersion;
          }
          if (clientId && nextClientId === clientId) {
            return;
          }
          if (typeof handlers.onRemoteChange === "function") {
            handlers.onRemoteChange(payload || {});
          }
        }
      )
      .subscribe(function (status) {
        if (typeof handlers.onStatus === "function") {
          handlers.onStatus(status);
        }
      });

    return activeChannel;
  }

  function subscribeEntries(libraryId, clientId, handlers) {
    var handleEntryChange;

    handlers = handlers || {};
    libraryId = text(libraryId);
    clientId = text(clientId);

    if (!supabaseClient || !libraryId) {
      return null;
    }
    if (currentEntriesLibraryId === libraryId && activeEntriesChannel) {
      return activeEntriesChannel;
    }

    handleEntryChange = function (payload) {
      var row = (payload && (payload.new || payload.old)) || {};
      var nextClientId = text(row.updated_by_client_id);

      if (clientId && nextClientId === clientId) {
        return;
      }
      if (typeof handlers.onEntriesChanged === "function") {
        handlers.onEntriesChanged(payload || {});
      }
    };

    removeChannel(activeEntriesChannel);
    activeEntriesChannel = null;
    currentEntriesLibraryId = libraryId;
    activeEntriesChannel = supabaseClient.channel("keynote-entries-" + libraryId)
      .on(
        "postgres_changes",
        {
          event: "INSERT",
          schema: "public",
          table: "keynote_entries",
          filter: "library_id=eq." + libraryId
        },
        handleEntryChange
      )
      .on(
        "postgres_changes",
        {
          event: "DELETE",
          schema: "public",
          table: "keynote_entries",
          filter: "library_id=eq." + libraryId
        },
        handleEntryChange
      )
      .subscribe(function (status) {
        if (typeof handlers.onStatus === "function") {
          handlers.onStatus(status);
        }
      });

    return activeEntriesChannel;
  }

  function subscribeEditClaims(libraryId, clientId, handlers) {
    handlers = handlers || {};
    libraryId = text(libraryId);

    if (!supabaseClient || !libraryId) {
      return null;
    }
    if (currentClaimsLibraryId === libraryId && activeClaimsChannel) {
      return activeClaimsChannel;
    }

    removeChannel(activeClaimsChannel);
    activeClaimsChannel = null;
    currentClaimsLibraryId = libraryId;
    activeClaimsChannel = supabaseClient.channel("keynote-edit-claims-" + libraryId)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "keynote_edit_claims",
          filter: "library_id=eq." + libraryId
        },
        function (payload) {
          if (typeof handlers.onClaimsChanged === "function") {
            handlers.onClaimsChanged(payload || {});
          }
        }
      )
      .subscribe(function (status) {
        if (typeof handlers.onStatus === "function") {
          handlers.onStatus(status);
        }
      });

    return activeClaimsChannel;
  }

  function subscribeAnalyticsDocuments(libraryId, clientId, handlers) {
    handlers = handlers || {};
    libraryId = text(libraryId);

    if (!supabaseClient || !libraryId) {
      return null;
    }
    if (currentAnalyticsLibraryId === libraryId && activeAnalyticsChannel) {
      return activeAnalyticsChannel;
    }

    removeChannel(activeAnalyticsChannel);
    activeAnalyticsChannel = null;
    currentAnalyticsLibraryId = libraryId;
    activeAnalyticsChannel = supabaseClient.channel("keynote-analytics-" + libraryId)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "keynote_analytics_documents",
          filter: "library_id=eq." + libraryId
        },
        function (payload) {
          if (typeof handlers.onAnalyticsChanged === "function") {
            handlers.onAnalyticsChanged(payload || {});
          }
        }
      )
      .subscribe();

    return activeAnalyticsChannel;
  }

  globalScope.ffeKeynoteDb = {
    configure: configure,
    ensureLibrary: ensureLibrary,
    getPendingKeynotes: function (libraryId) {
      return rpc("get_pending_keynotes", { p_library_id: libraryId }, { raw: true });
    },
    getSnapshot: getSnapshot,
    getTemplate: getTemplate,
    saveAnnotationChanges: saveAnnotationChanges,
    syncFileSnapshot: syncFileSnapshot,
    saveChanges: saveChanges,
    syncAnalytics: syncAnalytics,
    getOtherModelUsage: getOtherModelUsage,
    getEditClaims: getEditClaims,
    setEditClaims: setEditClaims,
    subscribeLibrary: subscribeLibrary,
    subscribeEntries: subscribeEntries,
    subscribeEditClaims: subscribeEditClaims,
    subscribeAnalyticsDocuments: subscribeAnalyticsDocuments,
    unsubscribe: unsubscribe
  };
}(typeof window !== "undefined" ? window : this));
