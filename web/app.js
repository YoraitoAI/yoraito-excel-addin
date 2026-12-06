/* Yoraito Model Diff — task pane */
(function () {
  "use strict";

  var XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  var state = {
    mode: "detecting",
    currentFile: null,
    currentName: null,
    manualCurrent: false,
    fileA: null,
    fileB: null,
    lastReport: null,
    lastFiles: null,
    busy: false
  };

  var el = {};
  var progressTimer = null;

  document.addEventListener("DOMContentLoaded", function () {
    cacheElements();
    bindEvents();
    checkService();
    detectHost();
  });

  function cacheElements() {
    [
      "setup", "current-card", "current-label", "current-name", "current-hint", "file-a",
      "other-label", "file-b", "file-b-name", "orientation", "compare", "sample", "error",
      "progress", "progress-title", "progress-detail", "results", "result-title", "file-pair",
      "stat-cells", "stat-added", "stat-impact", "stat-checks", "checks-good", "checks-notice",
      "checks-title", "checks-list", "structure", "changes-count", "changes", "download-html",
      "download-xlsx", "download-json", "again", "comparison-ref"
    ].forEach(function (id) {
      el[id] = document.getElementById(id);
    });
  }

  function bindEvents() {
    el["file-b"].addEventListener("change", function () {
      state.fileB = this.files && this.files[0] ? this.files[0] : null;
      el["file-b-name"].textContent = state.fileB
        ? state.fileB.name
        : (state.mode === "browser" ? "Choose the newer workbook" : "Choose a workbook");
      hideError();
    });

    el["file-a"].addEventListener("change", function () {
      state.fileA = this.files && this.files[0] ? this.files[0] : null;
      if (state.fileA) {
        el["current-name"].textContent = state.fileA.name;
        el["current-name"].title = state.fileA.name;
      }
      hideError();
    });

    el.compare.addEventListener("click", onCompare);
    el.sample.addEventListener("click", onSample);
    el.again.addEventListener("click", resetToSetup);

    el["download-html"].addEventListener("click", function () { downloadExport("html", "yoraito-comparison.html"); });
    el["download-xlsx"].addEventListener("click", function () { downloadExport("xlsx", "yoraito-changes.xlsx"); });
    el["download-json"].addEventListener("click", function () { downloadExport("json", "yoraito-comparison.json"); });
  }

  /* ---------------------------------------------------------------- */
  /* Host detection                                                    */
  /* ---------------------------------------------------------------- */

  function detectHost() {
    var done = false;
    var timer = setTimeout(function () {
      if (!done) { done = true; useBrowserMode(); }
    }, 2500);

    if (window.Office && typeof window.Office.onReady === "function") {
      window.Office.onReady(function (info) {
        if (done) { return; }
        done = true;
        clearTimeout(timer);
        if (info && info.host) {
          state.mode = "excel";
          setExcelMode();
        } else {
          useBrowserMode();
        }
      }).catch(function () {
        if (done) { return; }
        done = true;
        clearTimeout(timer);
        useBrowserMode();
      });
    } else {
      clearTimeout(timer);
      done = true;
      useBrowserMode();
    }
  }

  function setExcelMode() {
    state.mode = "excel";
    state.currentName = workbookName();
    el["current-label"].textContent = "This workbook";
    el["current-name"].textContent = state.currentName;
    el["current-name"].title = state.currentName;
    el["current-hint"].hidden = false;
    el.orientation.hidden = false;
    el["other-label"].textContent = "Other version";
    el["file-b-name"].textContent = "Choose a workbook";
    el["file-b"].value = "";
  }

  function useBrowserMode() {
    state.mode = "browser";
    el["current-label"].textContent = "Before version";
    el["current-name"].textContent = "Choose the older workbook";
    el["current-hint"].hidden = true;
    el["file-a"].hidden = false;
    el.orientation.hidden = true;
    el["other-label"].textContent = "After version";
    el["file-b-name"].textContent = "Choose the newer workbook";
    el["file-b"].value = "";
  }

  function useManualCurrent(message) {
    state.manualCurrent = true;
    el["current-label"].textContent = "This workbook (saved file)";
    el["current-name"].textContent = "Choose the saved copy of this workbook";
    el["current-hint"].hidden = true;
    el["file-a"].hidden = false;
    el["file-a"].value = "";
    showError(message);
  }

  function workbookName() {
    var url = "";
    try {
      url = (window.Office && Office.context && Office.context.document && Office.context.document.url) || "";
    } catch (e) { /* not in an Office host */ }
    var name = String(url).split(/[\\/]/).pop() || "Current workbook";
    name = name.split("?")[0].split("#")[0];
    try { name = decodeURIComponent(name); } catch (e) { /* keep the raw name */ }
    if (!/\.(xlsx|xlsm|csv)$/i.test(name)) { name += ".xlsx"; }
    return name;
  }

  /* ---------------------------------------------------------------- */
  /* Compare                                                           */
  /* ---------------------------------------------------------------- */

  async function onCompare() {
    if (state.busy) { return; }
    hideError();

    if (state.mode === "browser") {
      if (!state.fileA || !state.fileB) {
        showError("Choose the older workbook and the newer workbook first.");
        return;
      }
      await runCompare(state.fileA, state.fileB);
      return;
    }

    if (!state.fileB && !state.manualCurrent) {
      showError("Choose the other version first.");
      return;
    }

    if (state.manualCurrent) {
      if (!state.fileA || !state.fileB) {
        showError("Choose the saved copy of this workbook and the other version.");
        return;
      }
      var manualCurrentIsNewer = document.querySelector('input[name="orientation"]:checked').value === "newer";
      if (manualCurrentIsNewer) {
        await runCompare(state.fileB, state.fileA);
      } else {
        await runCompare(state.fileA, state.fileB);
      }
      return;
    }

    setBusy(true);
    showProgress("Reading this workbook…", "Excel is handing over the saved version.");
    try {
      var current = await readCurrentWorkbook(state.currentName);
      state.currentFile = current;
      await runCompareInOrientation(state.fileB, current);
    } catch (err) {
      setBusy(false);
      hideProgress();
      useManualCurrent(
        "Excel could not hand over the open workbook. Choose the saved copy below, then compare again. " +
        (err && err.message ? "(" + err.message + ")" : "")
      );
    }
  }

  async function runCompareInOrientation(picked, current) {
    var currentIsNewer = document.querySelector('input[name="orientation"]:checked').value === "newer";
    if (currentIsNewer) {
      await runCompare(picked, current);
    } else {
      await runCompare(current, picked);
    }
  }

  async function runCompare(fileA, fileB) {
    if (!fileA || !fileB) {
      showError("Two workbooks are needed for a comparison.");
      return;
    }
    setBusy(true);
    hideError();
    hideResults();
    showProgress("Comparing the two versions…", "Uploading, reading formulas and checking what depends on what. Large models can take a minute.");

    var fd = new FormData();
    fd.append("file_a", fileA, fileA.name || "before.xlsx");
    fd.append("file_b", fileB, fileB.name || "after.xlsx");
    fd.append("max_changes", "200");

    try {
      var data = await postForm("/api/diff", fd, 180000);
      state.lastReport = data;
      state.lastFiles = { a: fileA, b: fileB };
      hideProgress();
      renderReport(data);
      setBusy(false);
      window.scrollTo({ top: 0, behavior: "smooth" });
    } catch (err) {
      setBusy(false);
      hideProgress();
      showError(errorMessage(err));
    }
  }

  async function onSample() {
    if (state.busy) { return; }
    setBusy(true);
    hideError();
    hideResults();
    showProgress("Loading the sample workbooks…", "A small budget model, two versions apart.");
    try {
      var responses = await Promise.all([
        fetchWithTimeout("/samples/before.xlsx", {}, 30000),
        fetchWithTimeout("/samples/after.xlsx", {}, 30000)
      ]);
      if (!responses[0].ok || !responses[1].ok) {
        throw new ApiError("The sample workbooks could not be loaded.", 0);
      }
      var beforeBlob = await responses[0].blob();
      var afterBlob = await responses[1].blob();
      var before = new File([beforeBlob], "Northwind FY2026 Plan v3.xlsx", { type: XLSX_TYPE });
      var after = new File([afterBlob], "Northwind FY2026 Plan v4.xlsx", { type: XLSX_TYPE });
      await runCompare(before, after);
    } catch (err) {
      setBusy(false);
      hideProgress();
      showError(errorMessage(err));
    }
  }

  function readCurrentWorkbook(name) {
    return new Promise(function (resolve, reject) {
      if (!window.Office || !Office.context || !Office.context.document ||
          typeof Office.context.document.getFileAsync !== "function") {
        reject(new Error("Excel is not available"));
        return;
      }
      var sliceSize = 4 * 1024 * 1024;
      Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: sliceSize }, function (result) {
        var succeeded = (window.Office.AsyncResultStatus && Office.AsyncResultStatus.Succeeded) || "succeeded";
        if (result.status !== succeeded) {
          reject(new Error(result.error && result.error.message ? result.error.message : "the workbook could not be read"));
          return;
        }
        var file = result.value;
        var parts = [];
        var index = 0;
        function next() {
          if (index >= file.sliceCount) {
            file.closeAsync(function () { /* nothing to do */ });
            resolve(new File(parts, name, { type: XLSX_TYPE }));
            return;
          }
          file.getSliceAsync(index, function (slice) {
            if (slice.status !== succeeded) {
              file.closeAsync(function () { /* nothing to do */ });
              reject(new Error(slice.error && slice.error.message ? slice.error.message : "a slice could not be read"));
              return;
            }
            parts.push(new Uint8Array(slice.value.data));
            index += 1;
            next();
          });
        }
        next();
      });
    });
  }

  /* ---------------------------------------------------------------- */
  /* Rendering                                                         */
  /* ---------------------------------------------------------------- */

  function renderReport(data) {
    var summary = data.summary || {};
    var total = Number(summary.total_changes || data.change_total || 0);
    el["result-title"].textContent = total === 0 ? "No changes"
      : (total === 1 ? "1 change" : formatNumber(total) + " changes");
    el["file-pair"].textContent = (data.files && data.files.a ? data.files.a.name : "Before") +
      "  →  " + (data.files && data.files.b ? data.files.b.name : "After");
    renderStructure(data);

    el["stat-cells"].textContent = formatNumber(summary.cells_changed || 0);
    el["stat-added"].textContent = formatNumber(summary.cells_added || 0);
    el["stat-impact"].textContent = formatNumber(summary.high_impact || 0);
    el["stat-checks"].textContent = formatNumber(summary.checks_failed || 0);

    renderChecks(data.checks || [], summary.checks_failed || 0);
    renderChanges(data);

    el["comparison-ref"].textContent = data.comparison_id
      ? "Reference " + data.comparison_id + " · " + (data.duration_ms || 0) + " ms"
      : "";

    el.setup.hidden = true;
    el.results.hidden = false;
  }

  function renderChecks(checks, failedCount) {
    el["checks-good"].hidden = true;
    el["checks-notice"].hidden = true;
    if (!checks.length && !failedCount) {
      el["checks-good"].hidden = false;
      return;
    }
    var high = checks.some(function (check) { return check.severity === "high"; });
    el["checks-notice"].className = "notice " + (high ? "bad" : "warn");
    el["checks-title"].textContent = high
      ? "Some formulas need attention"
      : "Some items need a look";
    el["checks-list"].replaceChildren();
    checks.slice(0, 6).forEach(function (check) {
      var li = document.createElement("li");
      li.textContent = check.message;
      el["checks-list"].appendChild(li);
    });
    if (checks.length > 6) {
      var more = document.createElement("li");
      more.textContent = "And " + (checks.length - 6) + " more in the full report.";
      el["checks-list"].appendChild(more);
    }
    el["checks-notice"].hidden = false;
  }

  function renderStructure(data) {
    var parts = [];
    (data.structure || []).slice(0, 4).forEach(function (item) {
      parts.push(structureLabel(item));
    });
    var sheets = data.sheets || {};
    (sheets.added || []).forEach(function (name) { parts.push("Sheet added: " + name); });
    (sheets.removed || []).forEach(function (name) { parts.push("Sheet removed: " + name); });
    (sheets.renamed || []).forEach(function (pair) { parts.push("Sheet renamed: " + pair.old + " → " + pair.new); });
    if (!parts.length) {
      el.structure.hidden = true;
      el.structure.textContent = "";
      return;
    }
    el.structure.textContent = parts.join(" · ");
    el.structure.hidden = false;
  }

  function structureLabel(item) {
    var noun = item.kind.indexOf("column") === 0 ? "Column" : "Row";
    var verb = item.kind.replace(noun.toLowerCase() + "_", "");
    if (verb === "moved") {
      return noun + " " + item.from_index + " moved to " + item.index + " on " + item.sheet;
    }
    var range = item.index;
    if (item.count > 1) {
      range = noun === "Column"
        ? item.index + " (" + item.count + " columns)"
        : item.index + "–" + (parseInt(item.index, 10) + item.count - 1);
    }
    var past = verb === "inserted" ? "inserted" : (verb === "deleted" ? "deleted" : verb);
    return noun + (item.count > 1 && noun === "Row" ? "s " : " ") + range + " " + past + " on " + item.sheet;
  }

  function renderChanges(data) {
    var changes = data.changes || [];
    var total = Number(data.change_total || changes.length);
    el.changes.replaceChildren();

    if (!changes.length) {
      var empty = document.createElement("div");
      empty.className = "change";
      empty.textContent = total
        ? "The changes are listed in the full report."
        : "No cell changes were found. Sheets or structure may still have changed — download the full report.";
      el.changes.appendChild(empty);
      el["changes-count"].textContent = "";
      return;
    }

    changes.slice(0, 12).forEach(function (change) {
      el.changes.appendChild(changeRow(change));
    });
    el["changes-count"].textContent = total > changes.length
      ? "First " + changes.length + " of " + formatNumber(total) + " cell changes"
      : formatNumber(total) + (total === 1 ? " cell change" : " cell changes");
  }

  function changeRow(change) {
    var row = document.createElement("div");
    row.className = "change";

    var top = document.createElement("div");
    top.className = "change-top";

    var loc = document.createElement("div");
    loc.className = "change-loc";
    loc.textContent = change.sheet + "!" + change.cell;
    loc.title = change.reason || change.type || "";
    top.appendChild(loc);

    var badge = document.createElement("span");
    badge.className = "badge " + (change.severity || "low");
    badge.textContent = change.severity || "low";
    top.appendChild(badge);
    row.appendChild(top);

    var values = document.createElement("div");
    values.className = "change-values";
    var before = document.createElement("code");
    var after = document.createElement("code");
    var arrow = document.createElement("span");
    arrow.className = "change-arrow";
    arrow.textContent = "→";

    if (change.type === "added") {
      before.textContent = "—";
      after.textContent = formulaOrValue(change.new_formula, change.new_value);
    } else if (change.type === "removed") {
      before.textContent = formulaOrValue(change.old_formula, change.old_value);
      after.textContent = "—";
    } else if (change.old_formula || change.new_formula) {
      before.textContent = formulaOrValue(change.old_formula, change.old_value);
      after.textContent = formulaOrValue(change.new_formula, change.new_value);
    } else {
      before.textContent = formatValue(change.old_value);
      after.textContent = formatValue(change.new_value);
    }
    before.title = before.textContent;
    after.title = after.textContent;
    values.appendChild(before);
    values.appendChild(arrow);
    values.appendChild(after);
    row.appendChild(values);

    return row;
  }

  function formulaOrValue(formula, value) {
    if (formula) { return formula; }
    return formatValue(value);
  }

  function formatValue(value) {
    if (value === null || value === undefined) { return "—"; }
    if (typeof value === "number") {
      return new Intl.NumberFormat(undefined, { maximumFractionDigits: 4 }).format(value);
    }
    if (typeof value === "boolean") { return value ? "TRUE" : "FALSE"; }
    var text = String(value);
    return text.length > 90 ? text.slice(0, 87) + "…" : text;
  }

  function formatNumber(value) {
    return new Intl.NumberFormat().format(Number(value) || 0);
  }

  /* ---------------------------------------------------------------- */
  /* Exports                                                           */
  /* ---------------------------------------------------------------- */

  async function requestExport(fmt) {
    if (!state.lastFiles) { throw new ApiError("Compare two workbooks first.", 0); }
    var fd = new FormData();
    fd.append("file_a", state.lastFiles.a, state.lastFiles.a.name || "before.xlsx");
    fd.append("file_b", state.lastFiles.b, state.lastFiles.b.name || "after.xlsx");
    var response = await fetchWithTimeout("/api/export/" + fmt, { method: "POST", body: fd }, 180000);
    if (!response.ok) {
      var payload = await safeJson(response);
      throw new ApiError(payload.detail || "The report could not be prepared.", response.status, payload);
    }
    return response.blob();
  }

  async function downloadExport(fmt, filename) {
    if (!state.lastFiles || state.busy) { return; }
    var button = fmt === "html" ? el["download-html"] : (fmt === "xlsx" ? el["download-xlsx"] : el["download-json"]);
    var label = button.textContent;
    button.disabled = true;
    button.textContent = "Preparing…";
    hideError();
    try {
      saveBlob(await requestExport(fmt), filename);
    } catch (err) {
      showError(errorMessage(err));
    } finally {
      button.disabled = false;
      button.textContent = label;
    }
  }

  function saveBlob(blob, filename) {
    var url = URL.createObjectURL(blob);
    var link = document.createElement("a");
    link.href = url;
    link.download = filename;
    link.style.display = "none";
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(function () { URL.revokeObjectURL(url); }, 30000);
  }

  /* ---------------------------------------------------------------- */
  /* UI helpers                                                        */
  /* ---------------------------------------------------------------- */

  function setBusy(busy) {
    state.busy = busy;
    el.compare.disabled = busy;
    el.sample.disabled = busy;
    el["file-a"].disabled = busy;
    el["file-b"].disabled = busy;
    Array.prototype.forEach.call(document.querySelectorAll('input[name="orientation"]'), function (input) {
      input.disabled = busy;
    });
  }

  function showProgress(title, detail) {
    el["progress-title"].textContent = title;
    el["progress-detail"].textContent = detail;
    el.progress.hidden = false;
    el.setup.hidden = true;
    el.results.hidden = true;
    if (progressTimer) { clearInterval(progressTimer); }
    var messages = [
      "Reading values and formulas…",
      "Following the dependency chain…",
      "Checking for broken references…",
      "Almost there — large models take longer."
    ];
    var index = 0;
    progressTimer = setInterval(function () {
      el["progress-detail"].textContent = messages[index % messages.length];
      index += 1;
    }, 6000);
  }

  function hideProgress() {
    if (progressTimer) { clearInterval(progressTimer); progressTimer = null; }
    el.progress.hidden = true;
  }

  function hideResults() {
    el.results.hidden = true;
  }

  function resetToSetup() {
    hideError();
    hideResults();
    hideProgress();
    el.setup.hidden = false;
    el["file-a"].value = "";
    el["file-b"].value = "";
    state.fileA = null;
    state.fileB = null;
    state.lastFiles = null;
    state.lastReport = null;
    state.manualCurrent = false;
    if (state.mode === "excel") {
      state.currentName = workbookName();
      el["current-label"].textContent = "This workbook";
      el["current-name"].textContent = state.currentName;
      el["current-name"].title = state.currentName;
      el["current-hint"].hidden = false;
      el["file-a"].hidden = true;
      el.orientation.hidden = false;
      el["other-label"].textContent = "Other version";
      el["file-b-name"].textContent = "Choose a workbook";
    } else {
      useBrowserMode();
    }
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function showError(message) {
    el.error.textContent = message;
    el.error.hidden = false;
  }

  function hideError() {
    el.error.hidden = true;
    el.error.textContent = "";
  }

  function errorMessage(err) {
    if (!err) { return "Something went wrong. Try again."; }
    if (err.name === "AbortError") {
      return "The comparison took too long. Try again with smaller workbooks.";
    }
    if (err instanceof ApiError) {
      if (err.status === 429) { return err.message || "Too many comparisons. Wait a few minutes and try again."; }
      if (err.status === 413) { return err.message || "The workbooks are too large."; }
      if (err.status === 503) { return err.message || "The service is busy. Try again in a minute."; }
      return err.message || "The comparison could not be completed.";
    }
    if (err.message && /fetch|network|load/i.test(err.message)) {
      return "Could not reach the comparison service. Check your connection and try again.";
    }
    return err.message || "Something went wrong. Try again.";
  }

  function ApiError(message, status, payload) {
    this.name = "ApiError";
    this.message = message;
    this.status = status || 0;
    this.payload = payload || null;
  }
  ApiError.prototype = Object.create(Error.prototype);

  async function safeJson(response) {
    try { return await response.json(); } catch (e) { return {}; }
  }

  async function postForm(url, form, timeoutMs) {
    var response = await fetchWithTimeout(url, { method: "POST", body: form }, timeoutMs);
    var payload = await safeJson(response);
    if (!response.ok) {
      throw new ApiError(payload.detail || "The comparison could not be completed.", response.status, payload);
    }
    return payload;
  }

  function fetchWithTimeout(url, options, timeoutMs) {
    var controller = new AbortController();
    var timer = setTimeout(function () { controller.abort(); }, timeoutMs);
    var opts = Object.assign({}, options, { signal: controller.signal });
    return fetch(url, opts).finally(function () { clearTimeout(timer); });
  }

  async function checkService() {
    try {
      var response = await fetchWithTimeout("/api/health", {}, 8000);
      if (!response.ok) { throw new Error("offline"); }
    } catch (err) {
      if (!el.error.textContent) {
        showError("The comparison service is not responding. Try again in a moment.");
      }
    }
  }
})();
