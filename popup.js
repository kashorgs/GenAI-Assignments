const form = document.getElementById("search-form");
const workbookInput = document.getElementById("workbook");
const termsInput = document.getElementById("terms");
const searchButton = document.getElementById("search-button");
const statusMessage = document.getElementById("status");
const resultsSection = document.getElementById("results");

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  resultsSection.replaceChildren();
  setStatus("", false);

  const file = workbookInput.files[0];
  const terms = termsInput.value
    .split(/[,\r\n]+/)
    .map((term) => term.trim().toLocaleLowerCase())
    .filter(Boolean);

  if (!file || terms.length === 0) {
    setStatus("Choose a workbook and enter at least one word.", true);
    return;
  }

  searchButton.disabled = true;
  setStatus("Reading workbook…", false);

  try {
    const sheets = await readWorkbook(await file.arrayBuffer());
    const matches = [];
    for (const sheet of sheets) {
      for (const row of sheet.rows) {
        const searchableText = row.values.join(" ").toLocaleLowerCase();
        if (terms.some((term) => searchableText.includes(term))) {
          matches.push({ sheetName: sheet.name, ...row });
        }
      }
    }

    renderMatches(matches);
    setStatus(
      matches.length
        ? `Found ${matches.length} matching ${matches.length === 1 ? "row" : "rows"}.`
        : "No rows matched those words.",
      false
    );
  } catch (error) {
    setStatus(error.message || "Could not read this workbook.", true);
  } finally {
    searchButton.disabled = false;
  }
});

function setStatus(message, isError) {
  statusMessage.textContent = message;
  statusMessage.classList.toggle("error", isError);
}

function renderMatches(matches) {
  const fragment = document.createDocumentFragment();
  for (const match of matches) {
    const card = document.createElement("article");
    card.className = "result-card";

    const meta = document.createElement("div");
    meta.className = "result-meta";
    meta.textContent = `${match.sheetName} · Excel row ${match.rowNumber}`;

    const row = document.createElement("div");
    row.className = "result-row";
    row.textContent = match.values.join(" | ");

    card.append(meta, row);
    fragment.append(card);
  }
  resultsSection.replaceChildren(fragment);
}

async function readWorkbook(buffer) {
  const entries = readZipEntries(buffer);
  const workbookXml = await readXmlEntry(entries, "xl/workbook.xml");
  const relationshipsXml = await readXmlEntry(entries, "xl/_rels/workbook.xml.rels");
  const relationships = new Map();
  for (const relationship of relationshipsXml.getElementsByTagNameNS("*", "Relationship")) {
    relationships.set(
      relationship.getAttribute("Id"),
      relationship.getAttribute("Target")
    );
  }

  const sharedStrings = entries.has("xl/sharedStrings.xml")
    ? parseSharedStrings(await readXmlEntry(entries, "xl/sharedStrings.xml"))
    : [];
  const workbookSheets = workbookXml.getElementsByTagNameNS("*", "sheet");
  const sheets = [];

  for (const workbookSheet of workbookSheets) {
    const relationshipId = workbookSheet.getAttributeNS(
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "id"
    );
    const target = relationships.get(relationshipId);
    if (!target) {
      throw new Error(`Could not locate worksheet "${workbookSheet.getAttribute("name")}".`);
    }
    const path = resolveWorkbookPath(target);
    const sheetXml = await readXmlEntry(entries, path);
    sheets.push({
      name: workbookSheet.getAttribute("name") || path,
      rows: parseWorksheet(sheetXml, sharedStrings)
    });
  }

  if (sheets.length === 0) {
    throw new Error("No worksheets were found in this workbook.");
  }
  return sheets;
}

function readZipEntries(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const endSignature = 0x06054b50;
  let endOffset = -1;
  for (let offset = bytes.length - 22; offset >= Math.max(0, bytes.length - 65557); offset--) {
    if (view.getUint32(offset, true) === endSignature) {
      endOffset = offset;
      break;
    }
  }
  if (endOffset < 0) {
    throw new Error("This file is not a valid .xlsx workbook.");
  }

  const entryCount = view.getUint16(endOffset + 10, true);
  const directoryOffset = view.getUint32(endOffset + 16, true);
  const decoder = new TextDecoder();
  const entries = new Map();
  let offset = directoryOffset;

  for (let index = 0; index < entryCount; index++) {
    if (view.getUint32(offset, true) !== 0x02014b50) {
      throw new Error("The workbook archive is damaged or unsupported.");
    }
    const method = view.getUint16(offset + 10, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const localOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLength));
    const localNameLength = view.getUint16(localOffset + 26, true);
    const localExtraLength = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + localNameLength + localExtraLength;
    entries.set(name, {
      method,
      data: bytes.slice(dataStart, dataStart + compressedSize)
    });
    offset += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

async function readXmlEntry(entries, path) {
  const entry = entries.get(path);
  if (!entry) {
    throw new Error(`The workbook is missing ${path}.`);
  }
  let bytes = entry.data;
  if (entry.method === 8) {
    if (typeof DecompressionStream === "undefined") {
      throw new Error("This browser does not support opening compressed Excel files.");
    }
    try {
      const stream = new Blob([bytes]).stream().pipeThrough(
        new DecompressionStream("deflate-raw")
      );
      bytes = new Uint8Array(await new Response(stream).arrayBuffer());
    } catch (error) {
      throw new Error(`Could not decompress ${path}: ${error.message}`);
    }
  } else if (entry.method !== 0) {
    throw new Error(`Unsupported compression format in ${path}.`);
  }

  const xml = new DOMParser().parseFromString(new TextDecoder().decode(bytes), "application/xml");
  if (xml.querySelector("parsererror")) {
    throw new Error(`Could not read XML data in ${path}.`);
  }
  return xml;
}

function parseSharedStrings(xml) {
  return Array.from(xml.getElementsByTagNameNS("*", "si"), (item) =>
    Array.from(item.getElementsByTagNameNS("*", "t"), (text) => text.textContent).join("")
  );
}

function parseWorksheet(xml, sharedStrings) {
  const rows = [];
  for (const rowElement of xml.getElementsByTagNameNS("*", "row")) {
    const values = [];
    for (const cell of rowElement.getElementsByTagNameNS("*", "c")) {
      const reference = cell.getAttribute("r");
      const columnIndex = columnIndexFromReference(reference);
      if (columnIndex < 0) {
        continue;
      }
      values[columnIndex] = parseCellValue(cell, sharedStrings);
    }
    if (values.some((value) => value !== undefined && value !== "")) {
      rows.push({
        rowNumber: Number(rowElement.getAttribute("r")) || rows.length + 1,
        values: values.map((value) => value === undefined ? "" : value)
      });
    }
  }
  return rows;
}

function parseCellValue(cell, sharedStrings) {
  const type = cell.getAttribute("t");
  if (type === "inlineStr") {
    return Array.from(cell.getElementsByTagNameNS("*", "t"), (text) => text.textContent).join("");
  }
  const valueElement = cell.getElementsByTagNameNS("*", "v")[0];
  const value = valueElement ? valueElement.textContent : "";
  if (type === "s") {
    const sharedString = sharedStrings[Number(value)];
    return sharedString === undefined ? "" : sharedString;
  }
  if (type === "b") {
    return value === "1" ? "TRUE" : "FALSE";
  }
  return value;
}

function columnIndexFromReference(reference) {
  const letters = reference.match(/^[A-Z]+/i);
  if (!letters) {
    return -1;
  }
  let column = 0;
  for (const letter of letters[0].toUpperCase()) {
    column = column * 26 + letter.charCodeAt(0) - 64;
  }
  return column - 1;
}

function resolveWorkbookPath(target) {
  const path = target.startsWith("/") ? target.slice(1) : `xl/${target}`;
  const parts = [];
  for (const part of path.split("/")) {
    if (part === "..") {
      parts.pop();
    } else if (part !== "." && part !== "") {
      parts.push(part);
    }
  }
  return parts.join("/");
}
