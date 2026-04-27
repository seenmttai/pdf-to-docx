const PYMUPDF_VERSION = "0.11.16";
const GS_WASM_VERSION = "0.1.1";
const MODULE_URL =
  `https://cdn.jsdelivr.net/npm/@bentopdf/pymupdf-wasm@${PYMUPDF_VERSION}/dist/index.js`;
const ASSET_PATH =
  `https://cdn.jsdelivr.net/npm/@bentopdf/pymupdf-wasm@${PYMUPDF_VERSION}/assets/`;
const GS_ASSET_PATH =
  `https://cdn.jsdelivr.net/npm/@bentopdf/gs-wasm@${GS_WASM_VERSION}/`;

const fileInput = document.getElementById("pdf-upload");
const convertButton = document.getElementById("convert-button");
const statusMessage = document.getElementById("status-message");
const fileMeta = document.getElementById("file-meta");
const dropzone = document.getElementById("dropzone");
const queueList = document.getElementById("queue-list");

let queuedFiles = [];
let pyMuPdfPromise = null;
let isConverting = false;

fileInput.addEventListener("change", (event) => {
  const files = Array.from(event.target.files ?? []);
  addFilesToQueue(files);
  fileInput.value = "";
});

convertButton.addEventListener("click", async () => {
  if (!queuedFiles.length || isConverting) {
    updateStatus("Choose one or more PDFs before starting the conversion.");
    return;
  }

  isConverting = true;
  syncControls();

  try {
    updateStatus("Loading the WebAssembly converter and warming up the runtime...");
    const pyMuPdf = await loadPyMuPdf();

    for (let index = 0; index < queuedFiles.length; index += 1) {
      const item = queuedFiles[index];

      if (item.status === "done") {
        continue;
      }

      item.status = "converting";
      renderQueue();
      updateStatus(`Converting ${index + 1} of ${queuedFiles.length}: ${item.file.name}`);

      try {
        const arrayBuffer = await item.file.arrayBuffer();
        const pdfBlob = new Blob([arrayBuffer], { type: "application/pdf" });
        const docxBlob = await pyMuPdf.pdfToDocx(pdfBlob, undefined, {
          gsUrl: GS_ASSET_PATH,
          ghostscriptUrl: GS_ASSET_PATH,
        });

        if (!(docxBlob instanceof Blob) || docxBlob.size === 0) {
          throw new Error("The converter returned an empty DOCX payload.");
        }

        downloadDocx(docxBlob, item.file.name);
        item.status = "done";
      } catch (error) {
        console.error(error);
        item.status = "failed";
        item.error = error.message;
      }

      renderQueue();
    }

    const failedCount = queuedFiles.filter((item) => item.status === "failed").length;
    if (failedCount > 0) {
      updateStatus(
        `Batch finished with ${failedCount} failed conversion${failedCount === 1 ? "" : "s"}.`
      );
    } else {
      updateStatus(`Batch complete. ${queuedFiles.length} DOCX download${queuedFiles.length === 1 ? "" : "s"} should begin automatically.`);
    }
  } catch (error) {
    console.error(error);
    updateStatus(`Conversion failed before the batch started: ${error.message}`);
  } finally {
    isConverting = false;
    syncControls();
  }
});

["dragenter", "dragover"].forEach((eventName) => {
  dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropzone.classList.add("is-dragging");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropzone.classList.remove("is-dragging");
  });
});

dropzone.addEventListener("drop", (event) => {
  const files = Array.from(event.dataTransfer?.files ?? []);
  addFilesToQueue(files);
});

async function loadPyMuPdf() {
  if (!pyMuPdfPromise) {
    pyMuPdfPromise = import(MODULE_URL)
      .then(async (module) => {
        const PyMuPDF = resolvePyMuPdfClass(module);
        if (typeof PyMuPDF !== "function") {
          throw new Error(
            "Could not find the PyMuPDF class in @bentopdf/pymupdf-wasm."
          );
        }

        const instance = new PyMuPDF({
          assetPath: ASSET_PATH,
          gsUrl: GS_ASSET_PATH,
          ghostscriptUrl: GS_ASSET_PATH,
        });
        await instance.load();
        return instance;
      })
      .catch((error) => {
        pyMuPdfPromise = null;
        throw error;
      });
  }

  return pyMuPdfPromise;
}

function resolvePyMuPdfClass(module) {
  if (typeof module.PyMuPDF === "function") {
    return module.PyMuPDF;
  }

  if (typeof module.default?.PyMuPDF === "function") {
    return module.default.PyMuPDF;
  }

  const nestedClass = Object.values(module).find(
    (value) => value && typeof value.PyMuPDF === "function"
  );

  return nestedClass?.PyMuPDF ?? null;
}

function addFilesToQueue(files) {
  const validFiles = files.filter(isPdfFile);
  const invalidCount = files.length - validFiles.length;

  if (!validFiles.length && invalidCount > 0) {
    updateStatus("Only PDF files can be added to the queue.");
    return;
  }

  const freshItems = validFiles.map((file) => ({
    id: createQueueId(file),
    file,
    status: "queued",
    error: "",
  }));

  queuedFiles = [...queuedFiles, ...freshItems];
  syncControls();
  renderQueue();

  if (invalidCount > 0) {
    updateStatus(`Added ${freshItems.length} PDF${freshItems.length === 1 ? "" : "s"}. Ignored ${invalidCount} non-PDF file${invalidCount === 1 ? "" : "s"}.`);
    return;
  }

  if (freshItems.length > 0) {
    updateStatus(`Queued ${queuedFiles.length} PDF${queuedFiles.length === 1 ? "" : "s"} for sequential conversion.`);
  }
}

function createQueueId(file) {
  return `${file.name}-${file.size}-${file.lastModified}-${crypto.randomUUID()}`;
}

function renderQueue() {
  if (!queuedFiles.length) {
    queueList.innerHTML = '<li class="queue-empty">No files queued yet.</li>';
    fileMeta.textContent = "No files selected";
    return;
  }

  const markup = queuedFiles
    .map((item) => {
      const sizeInMb = (item.file.size / (1024 * 1024)).toFixed(2);
      const statusText = getQueueStatusText(item);

      return `
        <li class="queue-item" data-id="${escapeHtml(item.id)}">
          <span class="queue-name">${escapeHtml(item.file.name)} - ${sizeInMb} MB</span>
          <span class="queue-status">${escapeHtml(statusText)}</span>
        </li>
      `;
    })
    .join("");

  queueList.innerHTML = markup;
  fileMeta.textContent = `${queuedFiles.length} PDF${queuedFiles.length === 1 ? "" : "s"} selected`;
}

function getQueueStatusText(item) {
  if (item.status === "failed") {
    return `Failed: ${item.error}`;
  }

  if (item.status === "done") {
    return "Done";
  }

  if (item.status === "converting") {
    return "Converting...";
  }

  return "Queued";
}

function syncControls() {
  convertButton.disabled = isConverting || queuedFiles.length === 0;
}

function downloadDocx(docxBlob, sourceFilename) {
  const url = URL.createObjectURL(docxBlob);
  const anchor = document.createElement("a");
  const docxName = `${stripExtension(sourceFilename)}.docx`;

  anchor.href = url;
  anchor.download = docxName;
  anchor.click();

  setTimeout(() => URL.revokeObjectURL(url), 1_000);
}

function stripExtension(filename) {
  return filename.replace(/\.[^.]+$/, "");
}

function isPdfFile(file) {
  return file.type === "application/pdf" || /\.pdf$/i.test(file.name);
}

function updateStatus(message) {
  statusMessage.textContent = message;
}

function escapeHtml(value) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}
