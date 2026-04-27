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
const progressCard = document.getElementById("progress-card");
const progressTitle = document.getElementById("progress-title");
const progressDetail = document.getElementById("progress-detail");

let queuedFiles = [];
let pyMuPdfPromise = null;
let isConverting = false;
let progressTapInstalled = false;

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
  setProgressState(
    true,
    "Starting batch",
    "Getting the browser-based converter ready for your files."
  );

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
      setProgressState(
        true,
        `Working on ${item.file.name}`,
        `Starting file ${index + 1} of ${queuedFiles.length}.`
      );

      try {
        setProgressState(
          true,
          `Reading ${item.file.name}`,
          "Pulling the PDF into browser memory so the converter can inspect it."
        );
        const arrayBuffer = await item.file.arrayBuffer();
        const pdfBlob = new Blob([arrayBuffer], { type: "application/pdf" });
        setProgressState(
          true,
          `Analyzing ${item.file.name}`,
          "Checking the PDF's text, layout, colors, and tables before rebuilding it as Word."
        );
        const docxBlob = await pyMuPdf.pdfToDocx(pdfBlob, undefined, {
          gsUrl: GS_ASSET_PATH,
          ghostscriptUrl: GS_ASSET_PATH,
        });

        if (!(docxBlob instanceof Blob) || docxBlob.size === 0) {
          throw new Error("The converter returned an empty DOCX payload.");
        }

        setProgressState(
          true,
          `Finishing ${item.file.name}`,
          "Packaging the new Word document and preparing the download."
        );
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
      setProgressState(
        false,
        "Batch finished",
        `Converted what it could. ${failedCount} file${failedCount === 1 ? "" : "s"} still failed.`
      );
    } else {
      updateStatus(`Batch complete. ${queuedFiles.length} DOCX download${queuedFiles.length === 1 ? "" : "s"} should begin automatically.`);
      setProgressState(
        false,
        "All done",
        `Finished converting ${queuedFiles.length} PDF${queuedFiles.length === 1 ? "" : "s"} and sent the Word downloads to your browser.`
      );
    }
  } catch (error) {
    console.error(error);
    updateStatus(`Conversion failed before the batch started: ${error.message}`);
    setProgressState(
      false,
      "Could not start conversion",
      error.message
    );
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
  installProgressTap();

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
        setProgressState(
          true,
          "Loading the converter",
          "Downloading the Python and WebAssembly tools needed to open PDFs."
        );
        await instance.load();
        setProgressState(
          true,
          "Converter ready",
          "The conversion engine is loaded and ready to work through your queue."
        );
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

function setProgressState(active, title, detail) {
  progressCard.classList.toggle("is-active", active);
  progressTitle.textContent = title;
  progressDetail.textContent = detail;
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

function installProgressTap() {
  if (progressTapInstalled) {
    return;
  }

  progressTapInstalled = true;
  const originalInfo = console.info.bind(console);
  const originalLog = console.log.bind(console);

  console.info = (...args) => {
    reflectConsoleProgress(args);
    originalInfo(...args);
  };

  console.log = (...args) => {
    reflectConsoleProgress(args);
    originalLog(...args);
  };
}

function reflectConsoleProgress(args) {
  const message = args
    .map((value) => (typeof value === "string" ? value : ""))
    .join(" ")
    .trim();

  if (!message) {
    return;
  }

  if (message.includes("Loading pymupdf")) {
    setProgressState(true, "Loading PDF engine", "Downloading the core PDF reader.");
    return;
  }

  if (message.includes("Loaded pymupdf")) {
    setProgressState(true, "PDF engine loaded", "The core PDF reader is ready.");
    return;
  }

  if (message.includes("Loading pdf2docx")) {
    setProgressState(true, "Loading Word converter", "Fetching the package that rebuilds the PDF as a DOCX file.");
    return;
  }

  if (message.includes("Loaded pdf2docx")) {
    setProgressState(true, "Word converter loaded", "The Word conversion toolkit is ready.");
    return;
  }

  if (message.includes("Converting PDF to RGB colorspace")) {
    setProgressState(true, "Improving color accuracy", "Preparing the PDF colors so they transfer more faithfully into Word.");
    return;
  }

  if (message.includes("[1/4] Opening document")) {
    setProgressState(true, "Opening the PDF", "Making sure the file can be read correctly.");
    return;
  }

  if (message.includes("[2/4] Analyzing document")) {
    setProgressState(true, "Reading the page structure", "Finding text, tables, and visual blocks in the PDF.");
    return;
  }

  if (message.includes("[3/4] Parsing pages")) {
    setProgressState(true, "Mapping the layout", "Working out where each section belongs on the Word page.");
    return;
  }

  if (message.includes("[4/4] Creating pages")) {
    setProgressState(true, "Building the Word file", "Writing the final DOCX page by page.");
    return;
  }

  if (message.includes("Words count: 0")) {
    setProgressState(true, "This PDF looks image-based", "The converter is not seeing real text, so edit quality may be limited.");
    return;
  }

  if (message.includes("Terminated in")) {
    setProgressState(true, "File finished", "That PDF has been converted. Moving to the next one if more are queued.");
  }
}

function escapeHtml(value) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}
