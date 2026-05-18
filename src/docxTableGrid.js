import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const MAX_PREVIEW_BLOCKS = 400;
const MAX_TABLE_ROWS = 60;
const MAX_TABLE_COLS = 20;
const MAX_CELL_CHARS = 600;

function asUint8(input) {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function isWordElement(node, localName = null) {
  return (
    node?.nodeType === 1 &&
    node.namespaceURI === W_NS &&
    (localName === null || node.localName === localName)
  );
}

function getDirectWordChildren(parent, localName = null) {
  return Array.from(parent.childNodes).filter((node) => isWordElement(node, localName));
}

function getFirstWordChild(parent, localName) {
  return getDirectWordChildren(parent, localName)[0] ?? null;
}

function getWordAttr(element, localName) {
  return element.getAttributeNS(W_NS, localName) ?? element.getAttribute(`w:${localName}`);
}

function setWordAttr(element, localName, value) {
  element.setAttributeNS(W_NS, `w:${localName}`, value);
}

function createWordElement(doc, localName, attrs = {}) {
  const element = doc.createElementNS(W_NS, `w:${localName}`);
  for (const [attrName, attrValue] of Object.entries(attrs)) {
    setWordAttr(element, attrName, attrValue);
  }
  return element;
}

function appendWordElement(parent, localName, attrs = {}) {
  const element = createWordElement(parent.ownerDocument, localName, attrs);
  parent.appendChild(element);
  return element;
}

function removeWordChildren(parent, localNames) {
  if (!parent) {
    return;
  }

  for (const child of Array.from(parent.childNodes)) {
    if (isWordElement(child) && localNames.has(child.localName)) {
      parent.removeChild(child);
    }
  }
}

function insertWordChild(parent, child, afterLocalNames = []) {
  if (afterLocalNames.length === 0) {
    parent.insertBefore(child, parent.firstChild);
    return;
  }

  const afterSet = new Set(afterLocalNames);
  let anchor = null;
  for (const node of Array.from(parent.childNodes)) {
    if (isWordElement(node) && afterSet.has(node.localName)) {
      anchor = node;
    }
  }

  parent.insertBefore(child, anchor ? anchor.nextSibling : parent.firstChild);
}

function parseXml(rawText, entryName) {
  const doc = new DOMParser().parseFromString(rawText, "application/xml");
  const parseError = doc.getElementsByTagName("parsererror")[0];
  if (parseError) {
    throw new Error(`Could not parse ${entryName}.`);
  }
  return doc;
}

function serializeXml(doc) {
  let text = new XMLSerializer().serializeToString(doc);
  if (!text.startsWith("<?xml")) {
    text = `${XML_DECLARATION}\n${text}`;
  }
  return strToU8(text);
}

function openDocxArchive(docxBytes) {
  try {
    return unzipSync(asUint8(docxBytes));
  } catch {
    throw new Error("That file is not a valid .docx package.");
  }
}

function buildTableGridStyle(doc) {
  const style = createWordElement(doc, "style", {
    type: "table",
    styleId: "TableGrid"
  });
  appendWordElement(style, "name", { val: "Table Grid" });
  appendWordElement(style, "basedOn", { val: "TableNormal" });
  appendWordElement(style, "uiPriority", { val: "59" });

  const pPr = appendWordElement(style, "pPr");
  appendWordElement(pPr, "spacing", {
    after: "0",
    line: "240",
    lineRule: "auto"
  });

  const tblPr = appendWordElement(style, "tblPr");
  appendWordElement(tblPr, "tblInd", { w: "0", type: "dxa" });

  const tblBorders = appendWordElement(tblPr, "tblBorders");
  const borderAttrs = { val: "single", sz: "4", space: "0", color: "auto" };
  for (const edge of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    appendWordElement(tblBorders, edge, borderAttrs);
  }

  const tblCellMar = appendWordElement(tblPr, "tblCellMar");
  appendWordElement(tblCellMar, "top", { w: "0", type: "dxa" });
  appendWordElement(tblCellMar, "left", { w: "108", type: "dxa" });
  appendWordElement(tblCellMar, "bottom", { w: "0", type: "dxa" });
  appendWordElement(tblCellMar, "right", { w: "108", type: "dxa" });

  return style;
}

function buildTblBorders(doc) {
  const tblBorders = createWordElement(doc, "tblBorders");
  const borderAttrs = { val: "single", sz: "4", space: "0", color: "auto" };
  for (const edge of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    appendWordElement(tblBorders, edge, borderAttrs);
  }
  return tblBorders;
}

function buildTblStyle(doc) {
  return createWordElement(doc, "tblStyle", { val: "TableGrid" });
}

function buildTblLook(doc) {
  return createWordElement(doc, "tblLook", {
    firstColumn: "0",
    firstRow: "0",
    lastColumn: "0",
    lastRow: "0",
    noHBand: "1",
    noVBand: "1"
  });
}

function normalizeTableGridStyle(stylesRoot) {
  const replacement = buildTableGridStyle(stylesRoot.ownerDocument);
  for (const child of getDirectWordChildren(stylesRoot, "style")) {
    if (getWordAttr(child, "type") === "table" && getWordAttr(child, "styleId") === "TableGrid") {
      stylesRoot.replaceChild(replacement, child);
      return true;
    }
  }
  stylesRoot.appendChild(replacement);
  return true;
}

function getOrCreateTblPr(tbl) {
  const existing = getFirstWordChild(tbl, "tblPr");
  if (existing) {
    return existing;
  }

  const tblPr = createWordElement(tbl.ownerDocument, "tblPr");
  tbl.insertBefore(tblPr, tbl.firstChild);
  return tblPr;
}

function normalizeTable(tbl) {
  const tblPr = getOrCreateTblPr(tbl);
  removeWordChildren(tblPr, new Set(["tblStyle", "tblBorders", "tblLook", "shd", "tblCellSpacing"]));

  insertWordChild(tblPr, buildTblStyle(tbl.ownerDocument));
  insertWordChild(
    tblPr,
    buildTblBorders(tbl.ownerDocument),
    ["tblStyle", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd"]
  );
  insertWordChild(tblPr, buildTblLook(tbl.ownerDocument), ["tblCellMar", "tblBorders"]);

  for (const tr of Array.from(tbl.getElementsByTagNameNS(W_NS, "tr"))) {
    const trPr = getFirstWordChild(tr, "trPr");
    removeWordChildren(trPr, new Set(["tblPrEx", "tblCellSpacing"]));
  }

  for (const tc of Array.from(tbl.getElementsByTagNameNS(W_NS, "tc"))) {
    const tcPr = getFirstWordChild(tc, "tcPr");
    removeWordChildren(tcPr, new Set(["tcBorders", "shd"]));
  }
}

function extractInlineText(element) {
  const parts = [];
  const stack = [element];

  while (stack.length > 0) {
    const current = stack.pop();
    if (!isWordElement(current)) {
      continue;
    }

    if (current.localName === "t") {
      parts.push(current.textContent ?? "");
      continue;
    }
    if (current.localName === "tab") {
      parts.push("\t");
    } else if (current.localName === "br" || current.localName === "cr") {
      parts.push("\n");
    }

    const children = Array.from(current.childNodes);
    for (let index = children.length - 1; index >= 0; index -= 1) {
      if (children[index].nodeType === 1) {
        stack.push(children[index]);
      }
    }
  }

  return parts.join("").replace(/\n{3,}/g, "\n\n").trim();
}

function extractText(element) {
  if (element.localName === "p") {
    return extractInlineText(element);
  }

  const paragraphs = Array.from(element.getElementsByTagNameNS(W_NS, "p"))
    .map((paragraph) => extractInlineText(paragraph))
    .filter(Boolean);

  if (paragraphs.length > 0) {
    return paragraphs.join("\n");
  }

  return extractInlineText(element);
}

function readArchiveEntry(archive, entryName) {
  const entry = archive[entryName];
  if (!entry) {
    throw new Error(`The DOCX file is missing ${entryName}.`);
  }
  return entry;
}

export function previewFromDocx(docxBytes) {
  const archive = openDocxArchive(docxBytes);
  const documentXml = readArchiveEntry(archive, "word/document.xml");
  const documentDoc = parseXml(strFromU8(documentXml), "word/document.xml");
  const body = documentDoc.getElementsByTagNameNS(W_NS, "body")[0];

  if (!body) {
    return { blocks: [], tableCount: 0, truncated: false };
  }

  const blocks = [];
  let tableCount = 0;
  let truncated = false;

  for (const child of getDirectWordChildren(body)) {
    if (blocks.length >= MAX_PREVIEW_BLOCKS) {
      truncated = true;
      break;
    }

    if (child.localName === "p") {
      const text = extractText(child);
      if (text) {
        blocks.push({ type: "paragraph", text });
      }
      continue;
    }

    if (child.localName === "tbl") {
      tableCount += 1;
      const rows = [];

      for (const [rowIndex, tr] of getDirectWordChildren(child, "tr").entries()) {
        if (rowIndex >= MAX_TABLE_ROWS) {
          rows.push(["... table preview truncated ..."]);
          truncated = true;
          break;
        }

        const row = [];
        for (const [cellIndex, tc] of getDirectWordChildren(tr, "tc").entries()) {
          if (cellIndex >= MAX_TABLE_COLS) {
            row.push("...");
            truncated = true;
            break;
          }

          let cellText = extractText(tc);
          if (cellText.length > MAX_CELL_CHARS) {
            cellText = `${cellText.slice(0, MAX_CELL_CHARS - 3)}...`;
            truncated = true;
          }
          row.push(cellText);
        }
        rows.push(row);
      }

      blocks.push({ type: "table", rows });
    }
  }

  return { blocks, tableCount, truncated };
}

export function applyTableGrid(docxBytes) {
  const archive = openDocxArchive(docxBytes);
  const outputEntries = { ...archive };
  const stats = { tables: 0, parts: 0, styleNormalized: 0 };

  for (const entryName of Object.keys(outputEntries)) {
    if (!entryName.startsWith("word/") || !entryName.endsWith(".xml")) {
      continue;
    }

    const rawEntry = outputEntries[entryName];
    let doc;
    try {
      doc = parseXml(strFromU8(rawEntry), entryName);
    } catch {
      continue;
    }

    let changed = false;

    if (entryName === "word/styles.xml") {
      if (normalizeTableGridStyle(doc.documentElement)) {
        stats.styleNormalized = 1;
        changed = true;
      }
    } else {
      const tables = Array.from(doc.getElementsByTagNameNS(W_NS, "tbl"));
      if (tables.length > 0) {
        for (const tbl of tables) {
          normalizeTable(tbl);
        }
        stats.tables += tables.length;
        stats.parts += 1;
        changed = true;
      }
    }

    if (changed) {
      outputEntries[entryName] = serializeXml(doc);
    }
  }

  return {
    bytes: zipSync(outputEntries, { level: 9 }),
    stats
  };
}

export function safeOutputName(filename = "document.docx") {
  const basename = filename.split(/[/\\]/).pop() || "document.docx";
  const stem = basename.toLowerCase().endsWith(".docx") ? basename.slice(0, -5) : basename;
  return `${stem || "document"}.table-grid.docx`;
}
