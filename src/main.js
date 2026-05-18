import "./style.css";
import { applyTableGrid, previewFromDocx, safeOutputName } from "./docxTableGrid.js";

document.querySelector("#app").innerHTML = `
  <div class="shell">
    <section class="hero">
      <p class="eyebrow">Browser-Only DOCX Utility</p>
      <h1>Preview a DOCX, then force every table to Word's plain grid.</h1>
      <p class="hero-copy">
        This version runs entirely in the browser. Upload a <code>.docx</code>,
        inspect its paragraphs and tables, then download a converted copy with a
        simplified Word-style table grid.
      </p>
    </section>

    <section class="grid">
      <aside class="panel controls">
        <h2>Upload</h2>
        <p class="small">
          Choose a <code>.docx</code> file, preview the structure, and convert it
          without sending the document to a server.
        </p>

        <label class="picker" for="fileInput" id="dropZone">
          <span class="picker-title">Drop a DOCX here or click to browse</span>
          <span class="picker-subtitle">Everything stays in your browser.</span>
          <input
            id="fileInput"
            type="file"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
          />
        </label>

        <div class="actions">
          <button id="previewButton" class="secondary" disabled>Preview document</button>
          <button id="convertButton" class="primary" disabled>Convert all tables to Table Grid</button>
        </div>

        <div id="status" class="status">Choose a file to begin.</div>

        <div class="stats">
          <div class="stat">
            <span class="stat-label">File</span>
            <span id="fileName" class="stat-value stat-text">None</span>
          </div>
          <div class="stat">
            <span class="stat-label">Tables</span>
            <span id="tableCount" class="stat-value">0</span>
          </div>
          <div class="stat">
            <span class="stat-label">XML Parts</span>
            <span id="partsCount" class="stat-value">0</span>
          </div>
          <div class="stat">
            <span class="stat-label">Style Reset</span>
            <span id="styleReset" class="stat-value">No</span>
          </div>
        </div>

        <p class="meta small">
          The preview is structural rather than a pixel-perfect Word renderer.
          The conversion rewrites DOCX XML in the browser and downloads a new file.
        </p>
      </aside>

      <main class="panel preview">
        <div class="preview-head">
          <div>
            <h2>Preview</h2>
            <p class="preview-note small">Paragraphs and tables appear here in document order.</p>
          </div>
          <div class="preview-badge">Client-side only</div>
        </div>

        <div id="previewRoot" class="placeholder">
          <div>
            <strong>No file loaded yet.</strong>
            <p class="small">After previewing, tables will appear here in a plain Word-like grid.</p>
          </div>
        </div>
      </main>
    </section>
  </div>
`;

const fileInput = document.getElementById("fileInput");
const dropZone = document.getElementById("dropZone");
const previewButton = document.getElementById("previewButton");
const convertButton = document.getElementById("convertButton");
const statusBox = document.getElementById("status");
const previewRoot = document.getElementById("previewRoot");
const fileNameNode = document.getElementById("fileName");
const tableCountNode = document.getElementById("tableCount");
const partsCountNode = document.getElementById("partsCount");
const styleResetNode = document.getElementById("styleReset");

let currentFile = null;

function setStatus(message, isError = false) {
  statusBox.textContent = message;
  statusBox.classList.toggle("error", isError);
}

function setBusy(isBusy) {
  previewButton.disabled = !currentFile || isBusy;
  convertButton.disabled = !currentFile || isBusy;
  dropZone.classList.toggle("busy", isBusy);
}

function resetConversionStats() {
  partsCountNode.textContent = "0";
  styleResetNode.textContent = "No";
}

function escapeHtml(text) {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

function renderPlaceholder(title, message) {
  previewRoot.className = "placeholder";
  previewRoot.innerHTML = `
    <div>
      <strong>${escapeHtml(title)}</strong>
      <p class="small">${escapeHtml(message)}</p>
    </div>
  `;
}

function renderPreview(payload) {
  const blocks = payload.blocks || [];
  if (blocks.length === 0) {
    renderPlaceholder(
      "No previewable body content found.",
      "The file may be empty or contain only unsupported structures."
    );
    return;
  }

  const html = blocks
    .map((block) => {
      if (block.type === "paragraph") {
        return `<p>${escapeHtml(block.text || "")}</p>`;
      }
      if (block.type === "table") {
        const rows = (block.rows || [])
          .map((row) => {
            const cells = row.map((cell) => `<td>${escapeHtml(cell || "")}</td>`).join("");
            return `<tr>${cells}</tr>`;
          })
          .join("");
        return `<table class="doc-table"><tbody>${rows}</tbody></table>`;
      }
      return "";
    })
    .join("");

  previewRoot.className = "doc-page";
  previewRoot.innerHTML = html;
}

function setSelectedFile(file) {
  currentFile = file ?? null;
  fileNameNode.textContent = currentFile ? currentFile.name : "None";
  tableCountNode.textContent = "0";
  resetConversionStats();

  if (currentFile) {
    renderPlaceholder("Ready to preview.", "Use Preview document to inspect the body content.");
    setStatus("File selected.");
  } else {
    renderPlaceholder(
      "No file loaded yet.",
      "After previewing, tables will appear here in a plain Word-like grid."
    );
    setStatus("Choose a file to begin.");
  }

  setBusy(false);
}

function ensureDocxFile(file) {
  if (!file) {
    throw new Error("Choose a .docx file first.");
  }
  if (!file.name.toLowerCase().endsWith(".docx")) {
    throw new Error("Please choose a .docx file.");
  }
}

async function readCurrentFileBytes() {
  ensureDocxFile(currentFile);
  return new Uint8Array(await currentFile.arrayBuffer());
}

async function previewDocument() {
  setBusy(true);
  setStatus("Reading document and building preview...");

  try {
    const bytes = await readCurrentFileBytes();
    const payload = previewFromDocx(bytes);
    tableCountNode.textContent = String(payload.tableCount || 0);
    renderPreview(payload);

    if (payload.truncated) {
      setStatus("Preview loaded. Very large content was trimmed for speed.");
    } else {
      setStatus("Preview loaded.");
    }
  } catch (error) {
    setStatus(error instanceof Error ? error.message : "Preview failed.", true);
  } finally {
    setBusy(false);
  }
}

function downloadBytes(bytes, filename) {
  const blob = new Blob(
    [bytes],
    { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }
  );
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

async function convertDocument() {
  setBusy(true);
  setStatus("Converting tables to Table Grid...");

  try {
    const bytes = await readCurrentFileBytes();
    const result = applyTableGrid(bytes);
    const outputName = safeOutputName(currentFile?.name);

    tableCountNode.textContent = String(result.stats.tables);
    partsCountNode.textContent = String(result.stats.parts);
    styleResetNode.textContent = result.stats.styleNormalized ? "Yes" : "No";

    downloadBytes(result.bytes, outputName);
    setStatus(`Converted successfully. ${result.stats.tables} table(s) updated.`);
  } catch (error) {
    setStatus(error instanceof Error ? error.message : "Conversion failed.", true);
  } finally {
    setBusy(false);
  }
}

fileInput.addEventListener("change", () => {
  setSelectedFile(fileInput.files?.[0] ?? null);
});

for (const eventName of ["dragenter", "dragover"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add("dragover");
  });
}

for (const eventName of ["dragleave", "dragend", "drop"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove("dragover");
  });
}

dropZone.addEventListener("drop", (event) => {
  const file = event.dataTransfer?.files?.[0] ?? null;
  if (file && event.dataTransfer?.files) {
    try {
      fileInput.files = event.dataTransfer.files;
    } catch {
      // Some browsers expose FileList as read-only. The app state already tracks the file.
    }
  }
  setSelectedFile(file);
});

previewButton.addEventListener("click", previewDocument);
convertButton.addEventListener("click", convertDocument);
