/* Loadwise v3 sync uses the host bridge; preview stays local until confirmed. */
(function () {
  "use strict";
  const byId = id => document.getElementById(id);
  const pageSize = 50;
  const actionStatus = {
    publishCatalog: "Loading Loadwise projects…",
    publishReview: "Collecting current Spaces…",
    publishCommit: "Syncing Spaces to Loadwise…",
    publishDisconnect: "Disconnecting this model from its Loadwise project…",
  };

  const collectionStages = {
    spaces: "Scanning host-model Spaces…",
    definitions: "Finding instance and type parameters across the model…",
    values: "Reading parameter values for selected Spaces…",
    preview: "Preparing the sync preview…",
  };

  class CloudPublishControls {
    constructor(options) {
      this.options = options;
      this.pending = null;
      this.catalog = null;
      this.serial = 0;
      this.selectedGroupIds = new Set();
      this.parameterRequests = new Map();
      this.resetReview();
      byId("publish").addEventListener("click", () => this.open());
      byId("publish-reload").addEventListener("click", () => this.reload());
      byId("publish-disconnect").addEventListener("click", () => this.send("publishDisconnect"));
      byId("publish-replace-model").addEventListener("change", () => this.update());
      byId("publish-cancel").addEventListener("click", () => byId("publish-dialog").close());
      byId("publish-dialog").addEventListener("cancel", event => { if (this.pending) event.preventDefault(); });
      byId("publish-project").addEventListener("change", () => this.update());
      byId("publish-all-spaces").addEventListener("change", () => this.update());
      byId("publish-previous").addEventListener("click", () => { this.page--; this.renderPage(); });
      byId("publish-next").addEventListener("click", () => { this.page++; this.renderPage(); });
      byId("publish-form").addEventListener("submit", event => {
        event.preventDefault();
        if (byId("publish-confirm").disabled) return;
        this.send(this.review ? "publishCommit" : "publishReview", this.review
          ? { reviewId: this.review.reviewId, replaceModel: Boolean(this.review.modelConflict && byId("publish-replace-model").checked) }
          : { projectId: byId("publish-project").value,
              ...(byId("publish-all-spaces").checked ? {} : { groupIds: [...this.selectedGroupIds] }) });
      });
    }

    ready() {
      return Boolean(this.options.bridge && this.options.getSnapshot()) && this.options.isActive() &&
        !this.options.isLoading() && !this.options.isBusy() && !this.pending;
    }

    resetReview() {
      this.review = null;
      this.retry = false;
      this.page = 0;
      this.parameterRequests.clear();
      byId("publish-review").hidden = true;
      byId("publish-changes").replaceChildren();
      byId("publish-warnings").textContent = "";
      byId("publish-model").hidden = true;
      byId("publish-replace-model").checked = false;
    }

    update() {
      const ready = this.ready();
      byId("publish").disabled = !ready;
      byId("publish-cancel").disabled = Boolean(this.pending);
      byId("publish-reload").disabled = !ready;
      // Offered whenever the model has a saved project, even when loading projects failed because of it.
      byId("publish-disconnect").hidden = !this.options.getConnection?.();
      byId("publish-disconnect").disabled = !ready || Boolean(this.review);
      byId("publish-project").disabled = !ready || Boolean(this.catalog?.projectId || this.review);
      byId("publish-previous").disabled = !ready || this.page === 0;
      byId("publish-next").disabled = !ready || !this.review ||
        (this.page + 1) * pageSize >= this.review.spaces.length;
      byId("publish-confirm").textContent = this.retry ? "Retry sync" : this.review ? "Sync Spaces" : "Collect Spaces";
      byId("publish-confirm").disabled = !ready || !this.catalog || !byId("publish-project").value ||
        (!this.review && !byId("publish-all-spaces").checked && !this.selectedGroupIds.size) ||
        Boolean(this.review?.modelConflict && !byId("publish-replace-model").checked);
      byId("publish-all-spaces").disabled = !ready || Boolean(this.review);
      byId("publish-group-scope").hidden = Boolean(this.review);
      byId("publish-groups").querySelectorAll("input").forEach(input => {
        input.disabled = !ready || Boolean(this.review) || byId("publish-all-spaces").checked;
      });
    }

    renderGroupChoices() {
      const snapshot = this.options.getSnapshot();
      const groups = snapshot.spaceGroups || [];
      this.selectedGroupIds = new Set([...this.selectedGroupIds].filter(id => groups.some(group => group.id === id)));
      const known = new Set(snapshot.rows.map(row => row.uniqueId));
      const names = new Map();
      for (const group of groups) names.set(group.name, (names.get(group.name) || 0) + 1);
      const labels = groups.map(group => {
        const label = document.createElement("label");
        label.className = "space-check";
        const checkbox = document.createElement("input");
        checkbox.type = "checkbox";
        checkbox.value = group.id;
        checkbox.checked = this.selectedGroupIds.has(group.id);
        checkbox.addEventListener("change", () => {
          if (checkbox.checked) this.selectedGroupIds.add(group.id);
          else this.selectedGroupIds.delete(group.id);
          this.update();
        });
        const text = document.createElement("span");
        const available = group.members.filter(member => known.has(member)).length;
        text.textContent = group.name + (names.get(group.name) > 1 ? " (" + group.id.slice(0, 8) + ")" : "") +
          " - " + available + " available Space(s)";
        label.append(checkbox, text);
        return label;
      });
      if (!labels.length) {
        const note = document.createElement("p");
        note.textContent = "No saved groups. Close this dialog and use Space groups to create one.";
        labels.push(note);
      }
      for (const issue of snapshot.groupIssues || []) {
        const note = document.createElement("p");
        note.textContent = issue;
        labels.push(note);
      }
      byId("publish-groups").replaceChildren(...labels);
    }

    renderPage() {
      const spaces = this.review.spaces;
      const rows = spaces.slice(this.page * pageSize, (this.page + 1) * pageSize).map(space => {
        const row = document.createElement("tr");
        for (const key of ["number", "name", "level", "area", "ceilingHeight"]) {
          row.insertCell().textContent = space[key] ?? "Unavailable";
        }
        const details = document.createElement("details");
        const summary = document.createElement("summary");
        summary.textContent = space.parameterCount + " parameters";
        const content = document.createElement("div");
        details.append(summary, content);
        let requested = false;
        details.addEventListener("toggle", () => {
          if (!details.open || requested) return;
          requested = true;
          this.loadParameters(space.uniqueId, content, () => { requested = false; });
        });
        row.insertCell().append(details);
        return row;
      });
      byId("publish-changes").replaceChildren(...rows);
      byId("publish-page").textContent = spaces.length
        ? "Page " + (this.page + 1) + " of " + Math.ceil(spaces.length / pageSize) : "";
      const scope = this.review.scope;
      const selection = scope && !scope.allSpaces
        ? "Groups: " + scope.groups.map(group => group.name).join(", ") + ". " + scope.excludedCount + " other Space(s) excluded. "
        : "All Spaces. ";
      byId("publish-summary").textContent = selection + spaces.length + " Space(s) ready to sync. " +
        this.review.skippedCount + " Space(s) skipped during collection. " + (this.review.parameterCount || 0) +
        " parameter value(s), including instance/type parameters and hidden columns. Rooms outside this selection are retained.";
      byId("publish-warnings").textContent = this.review.warnings.join("\n");
      this.renderModel();
      this.update();
    }

    // Loadwise takes Spaces from one Revit model per project; a different model must be replaced on purpose.
    renderModel() {
      const review = this.review;
      const name = model => model?.modelName || "an unnamed model";
      let text = "";
      if (review.modelConflict) {
        const connected = review.connectedModel;
        const when = connected.connectedAt ? " on " + String(connected.connectedAt).slice(0, 10) : "";
        text = "This Loadwise project takes Spaces from another Revit model: " + name(connected) +
          (connected.connectedBy ? ", connected by " + connected.connectedBy : "") + when + ". This model is " +
          name(review.model) + ". Replacing it keeps that model's Spaces, but the next sync of all Spaces from this " +
          "model marks the ones it does not have as missing. If this model was copied from another job, close this " +
          "dialog and use Disconnect model instead.";
      } else if (review.unrecordedSpaceCount) {
        text = "Loadwise has " + review.unrecordedSpaceCount + " Space(s) from a Revit model it did not record. " +
          "Syncing makes this model (" + name(review.model) + ") the project's connected model.";
      }
      byId("publish-model-text").textContent = text;
      byId("publish-model").hidden = !text;
      byId("publish-replace-choice").hidden = !review.modelConflict;
      byId("publish-replace-model").checked = false;
    }

    handleDisconnect(message) {
      if (!message.success) {
        const error = message.message || "Could not disconnect this model.";
        // The host clears the model's saved project before asking Loadwise to release it.
        const text = this.options.getConnection?.()
          ? "Could not disconnect this model: " + error
          : "This model is disconnected, but Loadwise could not confirm releasing the project: " + error +
            " Another model may need to replace it when it syncs.";
        byId("publish-error").textContent = text;
        this.options.status(text, "error");
        return;
      }
      if (message.data.canceled) {
        this.options.status("Disconnect canceled. Nothing changed.");
        return;
      }
      const text = message.data.released
        ? "Disconnected this model. Loadwise released the project, so another model can connect."
        : "Disconnected this model from its saved project. Loadwise still lists a different model for that project, so it was left as it is.";
      this.catalog = null;
      this.resetReview();
      byId("publish-project").replaceChildren();
      byId("publish-destination").textContent = text + " In a workshared model, Synchronize with Central to share the change. " +
        "Reload projects to choose where this model syncs.";
      this.options.status(text, "success");
    }

    loadParameters(uniqueId, content, retry) {
      const requestId = "publish-" + (++this.serial);
      this.parameterRequests.set(requestId, { content, retry });
      content.textContent = "Loading parameters…";
      try {
        this.options.bridge.postMessage({ action: "publishParameters", requestId, uniqueId,
          reviewId: this.review.reviewId, documentKey: this.options.getSnapshot().documentKey });
      } catch (error) {
        this.handleParameters({ requestId, success: false, message: error.message });
      }
    }

    handleParameters(message) {
      const request = this.parameterRequests.get(message.requestId);
      if (!request) return;
      this.parameterRequests.delete(message.requestId);
      if (!message.success) {
        request.content.textContent = (message.message || "Could not load parameters.") + " Reopen this row to retry.";
        request.retry();
        return;
      }
      const list = document.createElement("dl");
      for (const [name, value] of Object.entries(message.data)) {
        const label = document.createElement("dt");
        const text = document.createElement("dd");
        label.textContent = name;
        text.textContent = value.s || (value.v === null ? "Unset" : String(value.v));
        list.append(label, text);
      }
      request.content.replaceChildren(list);
    }

    open() {
      if (!this.ready()) return;
      byId("publish-all-spaces").checked = true;
      this.selectedGroupIds.clear();
      this.renderGroupChoices();
      byId("publish-scope").textContent = "Collect host-model Spaces across every phase and level, then sync all Spaces or your chosen groups. " +
        "Upload every instance and type parameter for the selected Spaces, including hidden table columns, unplaced and zero-area Spaces. " +
        "Table filters and selections do not limit sync. Review the collected values before confirming.";
      byId("publish-dialog").showModal();
      this.reload();
    }

    reload() {
      if (!this.ready()) return;
      this.catalog = null;
      this.resetReview();
      byId("publish-project").replaceChildren();
      byId("publish-destination").textContent = actionStatus.publishCatalog;
      this.send("publishCatalog");
    }

    send(action, payload = {}) {
      if (!this.ready()) return;
      this.pending = { requestId: "publish-" + (++this.serial), action };
      byId("publish-error").textContent = "";
      if (action === "publishReview") {
        byId("publish-collection").hidden = false;
        byId("publish-collection-stage").textContent = "Waiting for Revit to start collecting…";
        byId("publish-collection-bar").removeAttribute("value");
        byId("publish-collection-detail").textContent = "";
      }
      this.options.setBusy(true);
      this.options.status(actionStatus[action]);
      this.update();
      try {
        this.options.bridge.postMessage({ ...payload, ...this.pending, documentKey: this.options.getSnapshot().documentKey });
      } catch (error) {
        this.handleResult({ requestId: this.pending.requestId, success: false, message: "Could not contact Revit: " + error.message });
      }
    }

    handleProgress(message) {
      if (this.pending?.action !== "publishReview" || this.pending.requestId !== message.requestId) return;
      const stageIndex = Object.keys(collectionStages).indexOf(message.stage);
      if (stageIndex < 0) return;
      const stage = byId("publish-collection-stage");
      const label = collectionStages[message.stage];
      if (stage.textContent !== label) stage.textContent = label;
      const bar = byId("publish-collection-bar");
      if (message.total > 0) bar.value = stageIndex + (message.position - 1) / message.total;
      else bar.removeAttribute("value");
      const space = message.space;
      byId("publish-collection-detail").textContent = message.total > 0
        ? ["Space " + message.position + " of " + message.total, space?.number, space?.name, space?.level]
          .filter(Boolean).join(" · ")
        : "";
    }

    handleResult(message) {
      if (message.action === "publishParameters") {
        this.handleParameters(message);
        return;
      }
      if (!this.pending || this.pending.requestId !== message.requestId) return;
      const action = this.pending.action;
      this.pending = null;
      if (action === "publishReview") byId("publish-collection").hidden = true;
      if (message.canceled && (action !== "publishDisconnect" || this.options.getConnection?.())) {
        this.options.status(message.message);
        this.options.setBusy(false);
        this.update();
        return;
      }
      if (action === "publishDisconnect") {
        this.handleDisconnect(message);
        this.options.setBusy(false);
        this.update();
        return;
      }
      if (!message.success) {
        const error = message.message || "Space sync failed.";
        this.retry = Boolean(message.retry);
        if (!this.retry) { this.catalog = null; this.resetReview(); }
        byId("publish-error").textContent = error + (this.retry
          ? " The result is unconfirmed. Retry sync to resend the same collected values."
          : " Reload projects and collect Spaces again.");
        this.options.status(error, "error");
      } else if (action === "publishCatalog") {
        this.catalog = message.data;
        this.renderGroupChoices();
        const choices = this.catalog.projects.map(project => {
          const option = document.createElement("option");
          option.value = project.id;
          option.textContent = project.name;
          return option;
        });
        byId("publish-project").replaceChildren(...choices);
        if (this.catalog.projectId) byId("publish-project").value = this.catalog.projectId;
        byId("publish-destination").textContent = this.catalog.projectId
          ? "Connected to this model's Loadwise project. If this model was copied from another job, use Disconnect model."
          : "Choose a project. The first sync saves this model's project connection; Save/Sync Revit to share it.";
        if (!choices.length) byId("publish-error").textContent = "No projects are available. Create one in Loadwise, then reload.";
        this.options.status(choices.length ? "Choose a project and collect Spaces." : "No Loadwise projects are available.");
      } else if (action === "publishReview") {
        try {
          this.review = message.data;
          this.renderPage();
          byId("publish-review").hidden = false;
          byId("publish-destination").textContent = "Collected locally. Confirm Sync Spaces to send these values to Loadwise.";
          this.options.status("Review the collected Spaces, then confirm sync.");
        } catch (error) {
          this.resetReview();
          byId("publish-error").textContent = "Could not display the sync preview. Collect Spaces again.";
          this.options.status("Could not display the sync preview: " + error.message, "error");
        }
      } else {
        const result = message.data;
        const missing = result.newlyMissing?.length || 0;
        const unavailable = this.review.unavailableParameterCount || 0;
        const report = "Synced Revit data to Loadwise: " + result.created + " created, " + result.updated + " updated, " +
          result.unchanged + " unchanged. " + result.parameterCount + " parameter value(s) in " + result.chunks + " batch(es). " +
          this.review.skippedCount + " Space(s) skipped. " + unavailable + " parameter value(s) unavailable." +
          (result.complete ? " " + missing + " missing Space(s) flagged and retained." : " Spaces outside this selection were not marked missing.");
        byId("publish-dialog").close();
        const kind = missing || unavailable || this.review.skippedCount || this.review.warnings.length ? "warning" : "success";
        this.catalog = null;
        this.resetReview();
        this.options.status(report, kind);
      }
      this.options.setBusy(false);
      this.update();
    }
  }
  window.CloudPublishControls = CloudPublishControls;
})();
