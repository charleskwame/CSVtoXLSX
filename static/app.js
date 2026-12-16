(() => {
  "use strict";

  const form = document.getElementById("convert-form");
  if (!form) {
    return;
  }

  const body = document.body;
  const dropZone = document.getElementById("drop-zone");
  const fileInput = document.getElementById("file-input");
  const fileCard = document.getElementById("file-card");
  const fileNameEl = document.getElementById("file-name");
  const fileSizeEl = document.getElementById("file-size");
  const removeButton = document.getElementById("remove-file");
  const headerCheckbox = document.getElementById("first-row-header");
  const convertButton = document.getElementById("convert-button");
  const buttonLabel = convertButton.querySelector(".button-label");
  const progressPanel = document.getElementById("progress-panel");
  const progressLabel = document.getElementById("progress-label");
  const progressPercent = document.getElementById("progress-percent");
  const progressBar = document.getElementById("progress-bar");
  const progressFill = document.getElementById("progress-fill");
  const messageEl = document.getElementById("message");

  const maxUploadBytes = Number(body.dataset.maxUploadBytes) || 50 * 1024 * 1024;
  const maxUploadMb = body.dataset.maxUploadMb || String(Math.round(maxUploadBytes / 1048576));

  let selectedFile = null;
  let busy = false;

  function formatBytes(bytes) {
    if (!Number.isFinite(bytes) || bytes < 0) {
      return "";
    }

    const units = ["B", "KB", "MB", "GB"];
    let value = bytes;
    let unitIndex = 0;

    while (value >= 1024 && unitIndex < units.length - 1) {
      value /= 1024;
      unitIndex += 1;
    }

    const digits = unitIndex === 0 ? 0 : value >= 10 ? 1 : 2;
    return `${Number(value.toFixed(digits))} ${units[unitIndex]}`;
  }

  function plural(count, singular, pluralForm) {
    const value = Number(count).toLocaleString();
    return `${value} ${Number(count) === 1 ? singular : pluralForm || `${singular}s`}`;
  }

  function showMessage(kind, text) {
    messageEl.textContent = text;
    messageEl.classList.remove("is-error", "is-success");
    messageEl.classList.add(kind === "success" ? "is-success" : "is-error");
    messageEl.hidden = false;
  }

  function hideMessage() {
    messageEl.hidden = true;
    messageEl.textContent = "";
    messageEl.classList.remove("is-error", "is-success");
  }

  function clearSelection() {
    selectedFile = null;
    fileInput.value = "";
    fileNameEl.textContent = "";
    fileSizeEl.textContent = "";
    dropZone.hidden = false;
    fileCard.hidden = true;
    convertButton.disabled = true;
  }

  function selectFile(file) {
    if (!file) {
      clearSelection();
      return;
    }

    if (!file.name.toLowerCase().endsWith(".csv")) {
      clearSelection();
      showMessage("error", "Please choose a file with a .csv extension.");
      return;
    }

    if (file.size === 0) {
      clearSelection();
      showMessage("error", "The selected CSV file is empty.");
      return;
    }

    if (file.size > maxUploadBytes) {
      clearSelection();
      showMessage("error", `That file is ${formatBytes(file.size)}. The maximum upload size is ${maxUploadMb} MB.`);
      return;
    }

    selectedFile = file;
    fileNameEl.textContent = file.name;
    fileSizeEl.textContent = formatBytes(file.size);
    dropZone.hidden = true;
    fileCard.hidden = false;
    convertButton.disabled = false;
    hideMessage();
  }

  function setBusy(isBusy) {
    busy = isBusy;
    convertButton.classList.toggle("is-busy", isBusy);
    convertButton.disabled = isBusy || !selectedFile;
    buttonLabel.textContent = isBusy ? "Converting…" : "Convert to XLSX";
    removeButton.disabled = isBusy;
    headerCheckbox.disabled = isBusy;
    dropZone.classList.toggle("is-disabled", isBusy);
  }

  function resetProgress() {
    progressPanel.hidden = true;
    progressPanel.classList.remove("is-converting");
    progressFill.style.width = "0%";
    progressLabel.textContent = "Uploading CSV…";
    progressPercent.textContent = "0%";
    progressBar.setAttribute("aria-valuenow", "0");
    progressBar.removeAttribute("aria-valuetext");
  }

  function showUploadProgress(fraction) {
    const percent = Math.max(0, Math.min(100, Math.round(fraction * 100)));
    progressPanel.hidden = false;
    progressPanel.classList.remove("is-converting");
    progressFill.style.width = `${percent}%`;
    progressLabel.textContent = percent >= 100 ? "Preparing conversion…" : "Uploading CSV…";
    progressPercent.textContent = `${percent}%`;
    progressBar.setAttribute("aria-valuenow", String(percent));
    progressBar.removeAttribute("aria-valuetext");
  }

  function showConverting() {
    progressPanel.hidden = false;
    progressPanel.classList.add("is-converting");
    progressLabel.textContent = "Converting to XLSX…";
    progressPercent.textContent = "";
    progressBar.removeAttribute("aria-valuenow");
    progressBar.setAttribute("aria-valuetext", "Converting");
  }

  function defaultOutputName(inputName) {
    const stem = inputName.replace(/\.csv$/i, "") || "converted";
    return `${stem}.xlsx`;
  }

  function filenameFromDisposition(disposition) {
    if (!disposition) {
      return null;
    }

    const utf8Match = /filename\*=UTF-8''([^;]+)/i.exec(disposition);
    if (utf8Match) {
      try {
        return decodeURIComponent(utf8Match[1]);
      } catch (_error) {
        // Fall through to the ASCII filename.
      }
    }

    const asciiMatch = /filename="?([^";]+)"?/i.exec(disposition);
    return asciiMatch ? asciiMatch[1] : null;
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    link.rel = "noopener";
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
  }

  function readBlobText(blob) {
    if (!blob) {
      return Promise.resolve("");
    }
    if (typeof blob.text === "function") {
      return blob.text();
    }
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ""));
      reader.onerror = () => reject(reader.error);
      reader.readAsText(blob);
    });
  }

  function finishSuccess(xhr) {
    resetProgress();
    setBusy(false);

    const rows = Number.parseInt(xhr.getResponseHeader("X-Conversion-Rows") || "", 10);
    const sheets = Number.parseInt(xhr.getResponseHeader("X-Conversion-Sheets") || "", 10);
    const longNumbers = Number.parseInt(xhr.getResponseHeader("X-Long-Numbers-Text") || "", 10);

    let text = "Conversion complete. Your download has started.";
    if (Number.isFinite(rows) && rows > 0 && Number.isFinite(sheets) && sheets > 0) {
      text = `Converted ${plural(rows, "data row")} into ${plural(sheets, "sheet")}. Your download has started.`;
    }
    if (Number.isFinite(longNumbers) && longNumbers > 0) {
      text += ` ${plural(longNumbers, "long number")} kept as text.`;
    }

    showMessage("success", text);
  }

  function finishError(text) {
    resetProgress();
    setBusy(false);
    showMessage("error", text);
  }

  function startConversion() {
    setBusy(true);
    hideMessage();
    showUploadProgress(0);

    const xhr = new XMLHttpRequest();
    xhr.open("POST", form.action, true);
    xhr.responseType = "blob";

    const formData = new FormData();
    formData.append("file", selectedFile, selectedFile.name);
    formData.append("first_row_as_header", headerCheckbox.checked ? "1" : "0");

    xhr.upload.addEventListener("progress", (event) => {
      if (event.lengthComputable) {
        showUploadProgress(event.loaded / event.total);
      }
    });

    xhr.upload.addEventListener("load", () => {
      showConverting();
    });

    xhr.addEventListener("load", () => {
      if (xhr.status >= 200 && xhr.status < 300) {
        const filename = filenameFromDisposition(xhr.getResponseHeader("Content-Disposition")) || defaultOutputName(selectedFile.name);
        triggerDownload(xhr.response, filename);
        finishSuccess(xhr);
        return;
      }

      readBlobText(xhr.response)
        .then((text) => {
          let serverMessage = "";
          try {
            const parsed = JSON.parse(text);
            if (parsed && typeof parsed.error === "string") {
              serverMessage = parsed.error;
            }
          } catch (_error) {
            // The response was not JSON, use the status fallback.
          }
          finishError(serverMessage || `Conversion failed (HTTP ${xhr.status}). Please try again.`);
        })
        .catch(() => {
          finishError(`Conversion failed (HTTP ${xhr.status}). Please try again.`);
        });
    });

    xhr.addEventListener("error", () => {
      finishError("The upload could not reach the server. Check your connection and try again.");
    });

    xhr.addEventListener("abort", () => {
      finishError("The upload was cancelled.");
    });

    xhr.send(formData);
  }

  dropZone.addEventListener("click", () => {
    if (!busy) {
      fileInput.click();
    }
  });

  dropZone.addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      if (!busy) {
        fileInput.click();
      }
    }
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files[0]) {
      selectFile(fileInput.files[0]);
    }
  });

  removeButton.addEventListener("click", () => {
    if (busy) {
      return;
    }
    clearSelection();
    hideMessage();
    dropZone.focus();
  });

  dropZone.addEventListener("dragenter", (event) => {
    event.preventDefault();
    if (!busy) {
      dropZone.classList.add("is-dragover");
    }
  });

  dropZone.addEventListener("dragover", (event) => {
    event.preventDefault();
    if (!busy) {
      dropZone.classList.add("is-dragover");
    }
  });

  dropZone.addEventListener("dragleave", (event) => {
    if (!busy && !dropZone.contains(event.relatedTarget)) {
      dropZone.classList.remove("is-dragover");
    }
  });

  dropZone.addEventListener("drop", (event) => {
    event.preventDefault();
    dropZone.classList.remove("is-dragover");
    if (busy) {
      return;
    }
    const file = event.dataTransfer && event.dataTransfer.files[0];
    if (file) {
      selectFile(file);
    }
  });

  // Allow dropping a replacement CSV anywhere on the page without letting the
  // browser navigate to the dropped file.
  window.addEventListener("dragover", (event) => {
    event.preventDefault();
  });

  window.addEventListener("drop", (event) => {
    const handledByDropZone = event.defaultPrevented;
    event.preventDefault();
    if (busy || handledByDropZone) {
      return;
    }
    const file = event.dataTransfer && event.dataTransfer.files[0];
    if (file) {
      selectFile(file);
    }
  });

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    if (busy) {
      return;
    }
    if (!selectedFile) {
      showMessage("error", "Choose a CSV file before converting.");
      return;
    }
    startConversion();
  });

  window.addEventListener("beforeunload", (event) => {
    if (busy) {
      event.preventDefault();
      event.returnValue = "";
    }
  });
})();
