/* =========================================================
   Collection Center Summary - Frontend
   Drag-drop upload -> auto-process -> auto-download
   ========================================================= */

(() => {
  "use strict";

  // DOM refs
  const dropzone     = document.getElementById("dropzone");
  const fileInput    = document.getElementById("fileInput");
  const sampleBtn    = document.getElementById("sampleBtn");
  const statusCard   = document.getElementById("statusCard");
  const statusBusy   = document.getElementById("statusBusy");
  const statusOk     = document.getElementById("statusSuccess");
  const statusErr    = document.getElementById("statusError");
  const busyFileName = document.getElementById("busyFileName");
  const errorMsg     = document.getElementById("errorMsg");
  const resetBtn     = document.getElementById("resetBtn");
  const retryBtn     = document.getElementById("retryBtn");

  const ALLOWED = /\.(xlsx|xlsm)$/i;

  // ---- UI helpers ----
  function showCard(el) {
    statusCard.classList.remove("hidden");
    [statusBusy, statusOk, statusErr].forEach(function (n) {
      n.classList.toggle("hidden", n !== el);
    });
  }
  function hideStatus() { statusCard.classList.add("hidden"); }
  function showBusy(name) { busyFileName.textContent = name; showCard(statusBusy); }
  function showSuccess()  { showCard(statusOk); }
  function showError(msg) { errorMsg.textContent = msg || "Unknown error."; showCard(statusErr); }

  // ---- Upload + auto-download ----
  async function process(file) {
    if (!file) return;
    if (!ALLOWED.test(file.name)) {
      showError("Unsupported file type. Please upload .xlsx or .xlsm.");
      return;
    }

    showBusy(file.name);

    var form = new FormData();
    form.append("file", file);

    var res;
    try {
      res = await fetch("/api/generate", { method: "POST", body: form });
    } catch (err) {
      showError("Could not reach the server. Is it running?");
      return;
    }

    if (!res.ok) {
      var msg = "Request failed (" + res.status + ").";
      try {
        var j = await res.json();
        if (j && j.error) msg = j.error;
      } catch (_) { /* ignore */ }
      showError(msg);
      return;
    }

    // Trigger browser download
    var blob = await res.blob();
    var url  = URL.createObjectURL(blob);
    var a    = document.createElement("a");
    a.href     = url;
    a.download = "Collection_Center_Summary.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);

    showSuccess();
  }

  // ---- Click to browse ----
  dropzone.addEventListener("click", function () { fileInput.click(); });
  dropzone.addEventListener("keydown", function (e) {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); }
  });

  // ---- Drag-and-drop ----
  ["dragenter", "dragover"].forEach(function (ev) {
    dropzone.addEventListener(ev, function (e) {
      e.preventDefault(); e.stopPropagation();
      dropzone.classList.add("dragging");
    });
  });
  ["dragleave", "drop"].forEach(function (ev) {
    dropzone.addEventListener(ev, function (e) {
      e.preventDefault(); e.stopPropagation();
      dropzone.classList.remove("dragging");
    });
  });
  dropzone.addEventListener("drop", function (e) {
    var f = e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) process(f);
  });

  // ---- File input change ----
  fileInput.addEventListener("change", function () {
    var f = fileInput.files && fileInput.files[0];
    if (f) { process(f); fileInput.value = ""; }
  });

  // ---- Sample download ----
  sampleBtn.addEventListener("click", function () {
    window.location.href = "/api/sample";
  });

  // ---- Reset / retry ----
  resetBtn.addEventListener("click", hideStatus);
  retryBtn.addEventListener("click", hideStatus);
})();
