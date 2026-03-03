(() => {
  const { Document, Packer, Paragraph, Table, TableRow, TableCell, TextRun, WidthType } = window.docx;

  const elements = {
    dropZone: document.getElementById("dropZone"),
    fileInput: document.getElementById("fileInput"),
    sheetSelect: document.getElementById("sheetSelect"),
    fileName: document.getElementById("fileName"),
    downloadBtn: document.getElementById("downloadBtn"),
    preview: document.getElementById("preview"),
    metaText: document.getElementById("metaText"),
    copyJsonBtn: document.getElementById("copyJsonBtn"),
    jsonPreview: document.getElementById("jsonPreview"),
    copyStatus: document.getElementById("copyStatus"),
    datePopup: document.getElementById("datePopup"),
    originDateFormat: document.getElementById("originDateFormat"),
    targetDateFormat: document.getElementById("targetDateFormat"),
    applyDateFormatBtn: document.getElementById("applyDateFormatBtn"),
    resetDateFormatBtn: document.getElementById("resetDateFormatBtn"),
    datePopupStatus: document.getElementById("datePopupStatus")
  };

  const state = {
    workbook: null,
    fileBaseName: "converted",
    activeSheetName: "",
    originalRows: [],
    activeRows: [],
    activeJsonText: "",
    invDateColumnIndex: -1,
    originFormat: "DD-MM-YYYY",
    targetFormat: "YYYY-MM-DD"
  };

  function init() {
    elements.dropZone.addEventListener("click", () => elements.fileInput.click());
    elements.dropZone.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        elements.fileInput.click();
      }
    });

    elements.dropZone.addEventListener("dragover", (event) => {
      event.preventDefault();
      elements.dropZone.classList.add("drag-active");
    });

    elements.dropZone.addEventListener("dragleave", () => {
      elements.dropZone.classList.remove("drag-active");
    });

    elements.dropZone.addEventListener("drop", (event) => {
      event.preventDefault();
      elements.dropZone.classList.remove("drag-active");
      const file = event.dataTransfer?.files?.[0];
      if (file) {
        loadFile(file);
      }
    });

    elements.fileInput.addEventListener("change", (event) => {
      const file = event.target.files?.[0];
      if (file) {
        loadFile(file);
      }
    });

    elements.sheetSelect.addEventListener("change", () => {
      state.activeSheetName = elements.sheetSelect.value;
      renderSheet(state.activeSheetName);
    });

    elements.downloadBtn.addEventListener("click", downloadWordFile);
    elements.copyJsonBtn.addEventListener("click", copyJsonToClipboard);

    elements.applyDateFormatBtn.addEventListener("click", applyInvDateFormat);
    elements.resetDateFormatBtn.addEventListener("click", resetInvDateValues);

    elements.datePopup.addEventListener("click", (event) => {
      if (event.target === elements.datePopup) {
        closeDatePopup();
      }
    });

    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && !elements.datePopup.classList.contains("hidden")) {
        closeDatePopup();
      }
    });

    elements.originDateFormat.value = state.originFormat;
    elements.targetDateFormat.value = state.targetFormat;

    resetJsonPreview();
    setDatePopupStatus("");
  }

  async function loadFile(file) {
    const isExcel = /\.(xlsx|xls|csv)$/i.test(file.name);
    if (!isExcel) {
      setPreviewMessage("Please upload a valid Excel or CSV file.");
      resetJsonPreview();
      closeDatePopup();
      return;
    }

    const arrayBuffer = await file.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    state.workbook = workbook;
    state.fileBaseName = file.name.replace(/\.[^.]+$/, "") || "converted";

    elements.fileName.value = state.fileBaseName;
    elements.fileName.disabled = false;

    populateSheetOptions(workbook.SheetNames);
    state.activeSheetName = workbook.SheetNames[0];
    elements.sheetSelect.value = state.activeSheetName;

    renderSheet(state.activeSheetName);

    elements.downloadBtn.disabled = false;
  }

  function populateSheetOptions(sheetNames) {
    elements.sheetSelect.innerHTML = "";
    sheetNames.forEach((sheetName) => {
      const option = document.createElement("option");
      option.value = sheetName;
      option.textContent = sheetName;
      elements.sheetSelect.appendChild(option);
    });
    elements.sheetSelect.disabled = sheetNames.length === 0;
  }

  function renderSheet(sheetName) {
    if (!state.workbook || !sheetName) {
      setPreviewMessage("Preview will appear here.");
      resetJsonPreview();
      closeDatePopup();
      return;
    }

    const sheet = state.workbook.Sheets[sheetName];
    const rows = extractDisplayedRows(sheet);

    state.originalRows = cloneRows(rows);
    state.activeRows = cloneRows(rows);
    state.invDateColumnIndex = findInvDateColumnIndex(state.originalRows);

    renderActiveRows();
    closeDatePopup();
  }

  function extractDisplayedRows(sheet) {
    const ref = sheet["!ref"];
    if (!ref) {
      return [];
    }

    const range = XLSX.utils.decode_range(ref);
    const rows = [];

    for (let r = range.s.r; r <= range.e.r; r += 1) {
      const row = [];
      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const address = XLSX.utils.encode_cell({ r, c });
        const cell = sheet[address];

        let value = "";
        if (cell) {
          if (typeof cell.w === "string") {
            value = cell.w;
          } else if (cell.v !== undefined && cell.v !== null) {
            value = String(cell.v);
          }
        }

        row.push(toCleanString(value));
      }
      rows.push(row);
    }

    return rows;
  }

  function renderActiveRows() {
    const rows = state.activeRows;
    elements.metaText.textContent = `${state.activeSheetName} | ${rows.length} row(s)`;

    renderJsonPreview(rows);

    if (!rows.length) {
      setPreviewMessage("This sheet is empty.", false);
      return;
    }

    const table = document.createElement("table");
    const maxColumns = rows.reduce((max, row) => Math.max(max, row.length), 0);

    rows.forEach((row, rowIndex) => {
      const tr = document.createElement("tr");

      for (let i = 0; i < maxColumns; i += 1) {
        const cellValue = toCleanString(row[i]);
        const isHeader = rowIndex === 0;
        const cell = document.createElement(isHeader ? "th" : "td");
        cell.textContent = cellValue;

        if (isHeader && i === state.invDateColumnIndex && cellValue === "INV_DATE") {
          cell.classList.add("inv-date-header");
          cell.setAttribute("role", "button");
          cell.setAttribute("tabindex", "0");
          cell.setAttribute("aria-label", "Open date format popup");
          cell.addEventListener("click", openDatePopup);
          cell.addEventListener("keydown", (event) => {
            if (event.key === "Enter" || event.key === " ") {
              event.preventDefault();
              openDatePopup();
            }
          });
        }

        tr.appendChild(cell);
      }

      table.appendChild(tr);
    });

    elements.preview.innerHTML = "";
    elements.preview.classList.remove("preview-empty");
    elements.preview.appendChild(table);
  }

  function openDatePopup() {
    if (state.invDateColumnIndex < 0) {
      return;
    }

    elements.originDateFormat.value = state.originFormat;
    elements.targetDateFormat.value = state.targetFormat;
    setDatePopupStatus("");
    elements.datePopup.classList.remove("hidden");
  }

  function closeDatePopup() {
    elements.datePopup.classList.add("hidden");
    setDatePopupStatus("");
  }

  function applyInvDateFormat() {
    if (!state.activeRows.length || state.invDateColumnIndex < 0) {
      setDatePopupStatus("INV_DATE column not found.", true);
      return;
    }

    const originFormat = toCleanString(elements.originDateFormat.value).toUpperCase();
    const targetFormat = toCleanString(elements.targetDateFormat.value).toUpperCase();
    const originSpec = parseOriginFormatSpec(originFormat);
    const targetSpec = parseTargetFormatSpec(targetFormat);

    if (!originSpec || !targetSpec) {
      setDatePopupStatus(
        "Invalid format. Current: D/DD/M/MM/YY/YYYY. Desired: tokens + fixed digits with . - /",
        true
      );
      return;
    }

    state.originFormat = originFormat;
    state.targetFormat = targetFormat;

    const targetIndex = state.invDateColumnIndex;
    let convertedCount = 0;
    state.activeRows = state.activeRows.map((row, rowIndex) => {
      const nextRow = [...row];
      if (rowIndex === 0) {
        nextRow[targetIndex] = toCleanString(nextRow[targetIndex]);
        return nextRow;
      }

      const formatted = formatInvDateValue(nextRow[targetIndex], originSpec, targetSpec);
      if (formatted !== toCleanString(nextRow[targetIndex])) {
        convertedCount += 1;
      }
      nextRow[targetIndex] = formatted;
      return nextRow;
    });

    renderActiveRows();
    if (convertedCount === 0) {
      setDatePopupStatus("No matching date values found.", true);
      return;
    }
    setDatePopupStatus(`Applied ${originFormat} -> ${targetFormat} (${convertedCount} row(s)).`);
  }

  function resetInvDateValues() {
    if (!state.activeRows.length || state.invDateColumnIndex < 0) {
      setDatePopupStatus("INV_DATE column not found.", true);
      return;
    }

    const targetIndex = state.invDateColumnIndex;
    state.activeRows = state.activeRows.map((row, rowIndex) => {
      const nextRow = [...row];
      nextRow[targetIndex] = toCleanString(state.originalRows[rowIndex]?.[targetIndex]);
      return nextRow;
    });

    renderActiveRows();
    setDatePopupStatus("Reset INV_DATE values.");
  }

  function formatInvDateValue(value, originSpec, targetSpec) {
    const text = toCleanString(value);
    if (!text) {
      return "";
    }

    const parts = parseDatePartsByFormat(text, originSpec);
    if (!parts) {
      return text;
    }

    return renderDateByFormat(parts, targetSpec);
  }

  function parseOriginFormatSpec(format) {
    const compact = toCleanString(format).toUpperCase().replace(/\s+/g, "");
    if (!compact) {
      return null;
    }

    const segments = tokenizeFormat(compact);
    const tokens = segments.filter((segment) => segment.type === "token").map((segment) => segment.token);
    const literals = segments
      .filter((segment) => segment.type === "literal")
      .map((segment) => segment.value);

    if (tokens.length !== 3) {
      return null;
    }

    const roles = tokens.map(getTokenRole);
    if (roles.some((role) => role === null)) {
      return null;
    }
    if (new Set(roles).size !== 3) {
      return null;
    }
    if (segments[0]?.type === "literal" && segments[0].value !== "") {
      return null;
    }
    if (segments[segments.length - 1]?.type === "literal" && segments[segments.length - 1].value !== "") {
      return null;
    }
    if (literals.some((part) => part && !/^[-./]+$/.test(part))) {
      return null;
    }

    const hasSeparators = literals.some((part) => part !== "");

    return { tokens, roles, hasSeparators };
  }

  function parseTargetFormatSpec(format) {
    const compact = toCleanString(format).toUpperCase().replace(/\s+/g, "");
    if (!compact) {
      return null;
    }

    const segments = tokenizeFormat(compact);
    const hasToken = segments.some((segment) => segment.type === "token");
    if (!hasToken) {
      return null;
    }

    const isLiteralValid = segments
      .filter((segment) => segment.type === "literal")
      .every((segment) => /^[0-9./-]*$/.test(segment.value));
    if (!isLiteralValid) {
      return null;
    }

    return { segments };
  }

  function tokenizeFormat(compact) {
    const tokenRegex = /(YYYY|YY|DD|D|MM|M)/g;
    const segments = [];
    let lastIndex = 0;
    let match;

    while ((match = tokenRegex.exec(compact)) !== null) {
      if (match.index > lastIndex) {
        segments.push({ type: "literal", value: compact.slice(lastIndex, match.index) });
      }
      segments.push({ type: "token", token: match[1] });
      lastIndex = match.index + match[1].length;
    }

    if (lastIndex < compact.length) {
      segments.push({ type: "literal", value: compact.slice(lastIndex) });
    }

    return segments;
  }

  function parseDatePartsByFormat(value, originSpec) {
    const normalized = toCleanString(value).replace(/[‐‑‒–—−]/g, "-");
    if (!normalized) {
      return null;
    }

    let segments = normalized.split(/[^0-9]+/).filter(Boolean);
    if (segments.length === 1 && /^\d+$/.test(segments[0])) {
      if (originSpec.hasSeparators) {
        return null;
      }
      if (originSpec.tokens.includes("D") || originSpec.tokens.includes("M")) {
        return null;
      }

      const compact = segments[0];
      const widths = originSpec.tokens.map(getTokenWidth);
      const total = widths.reduce((sum, width) => sum + width, 0);
      if (compact.length !== total) {
        return null;
      }

      segments = [];
      let cursor = 0;
      widths.forEach((width) => {
        segments.push(compact.slice(cursor, cursor + width));
        cursor += width;
      });
    }

    if (segments.length !== 3) {
      return null;
    }

    const partByToken = {};
    originSpec.tokens.forEach((token, index) => {
      partByToken[token] = segments[index];
    });

    for (let i = 0; i < originSpec.tokens.length; i += 1) {
      const token = originSpec.tokens[i];
      const segment = partByToken[token] || "";
      if (!isSegmentValidForToken(segment, token)) {
        return null;
      }
    }

    const dayToken = originSpec.tokens[originSpec.roles.indexOf("day")];
    const monthToken = originSpec.tokens[originSpec.roles.indexOf("month")];
    const yearToken = originSpec.tokens[originSpec.roles.indexOf("year")];

    const day = String(Number(partByToken[dayToken])).padStart(2, "0");
    const month = String(Number(partByToken[monthToken])).padStart(2, "0");
    const year = normalizeYear(partByToken[yearToken], yearToken);

    if (!isValidDateParts(year, month, day)) {
      return null;
    }

    return {
      DD: day,
      D: String(Number(day)),
      MM: month,
      M: String(Number(month)),
      YYYY: year,
      YY: year.slice(-2)
    };
  }

  function renderDateByFormat(parts, targetSpec) {
    return targetSpec.segments
      .map((segment) => (segment.type === "token" ? parts[segment.token] : segment.value))
      .join("");
  }

  function getTokenRole(token) {
    if (token === "D" || token === "DD") {
      return "day";
    }
    if (token === "M" || token === "MM") {
      return "month";
    }
    if (token === "YY" || token === "YYYY") {
      return "year";
    }
    return null;
  }

  function getTokenWidth(token) {
    if (token === "YYYY") {
      return 4;
    }
    if (token === "YY" || token === "DD" || token === "MM") {
      return 2;
    }
    if (token === "D" || token === "M") {
      return 1;
    }
    return 0;
  }

  function isSegmentValidForToken(segment, token) {
    if (token === "D" || token === "M") {
      return /^\d{1,2}$/.test(segment);
    }
    if (token === "DD" || token === "MM") {
      return /^\d{1,2}$/.test(segment);
    }
    if (token === "YY") {
      return /^\d{2}$/.test(segment);
    }
    if (token === "YYYY") {
      return /^\d{4}$/.test(segment);
    }
    return false;
  }

  function normalizeYear(rawYear, token) {
    if (token === "YYYY") {
      return rawYear;
    }

    const twoDigit = Number(rawYear);
    const fullYear = twoDigit >= 70 ? 1900 + twoDigit : 2000 + twoDigit;
    return String(fullYear);
  }

  function isValidDateParts(year, month, day) {
    const y = Number(year);
    const m = Number(month);
    const d = Number(day);

    if (!Number.isFinite(y) || !Number.isFinite(m) || !Number.isFinite(d)) {
      return false;
    }
    if (m < 1 || m > 12 || d < 1) {
      return false;
    }

    const maxDay = new Date(y, m, 0).getDate();
    return d <= maxDay;
  }

  async function downloadWordFile() {
    const outputName = (elements.fileName.value || state.fileBaseName || "converted").trim();

    if (!state.activeRows.length) {
      setPreviewMessage("There is no data to export.");
      return;
    }

    const maxColumns = state.activeRows.reduce((max, row) => Math.max(max, row.length), 0);

    const tableRows = state.activeRows.map((row, rowIndex) => {
      const docxCells = [];

      for (let i = 0; i < maxColumns; i += 1) {
        const value = toCleanString(row[i]);
        docxCells.push(
          new TableCell({
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: value,
                    bold: rowIndex === 0
                  })
                ]
              })
            ]
          })
        );
      }

      return new TableRow({ children: docxCells });
    });

    const doc = new Document({
      sections: [
        {
          children: [
            new Paragraph({
              children: [new TextRun({ text: state.activeSheetName || "Sheet", bold: true })]
            }),
            new Paragraph({ text: "" }),
            new Table({
              rows: tableRows,
              width: {
                size: 100,
                type: WidthType.PERCENTAGE
              }
            })
          ]
        }
      ]
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `${outputName}.docx`);
  }

  function setPreviewMessage(message, resetMeta) {
    if (resetMeta !== false) {
      elements.metaText.textContent = "No file loaded";
    }
    elements.preview.className = "preview-empty";
    elements.preview.textContent = message;
  }

  function renderJsonPreview(rows) {
    const jsonData = rowsToJson(rows);
    const jsonText = JSON.stringify(jsonData, null, 2);

    state.activeJsonText = jsonText;
    elements.jsonPreview.classList.remove("json-empty");
    elements.jsonPreview.textContent = jsonText;
    elements.copyJsonBtn.disabled = false;
    elements.copyStatus.textContent = "";
  }

  function rowsToJson(rows) {
    if (!rows.length) {
      return [];
    }

    const maxColumns = rows.reduce((max, row) => Math.max(max, row.length), 0);
    const [headerRow, ...dataRows] = rows;
    const hasHeader = headerRow.some((cell) => toCleanString(cell) !== "");

    if (!hasHeader) {
      return rows.map((row) => normalizeRow(row, maxColumns));
    }

    const keys = createColumnKeys(headerRow, maxColumns);
    return dataRows
      .filter((row) => row.some((cell) => toCleanString(cell) !== ""))
      .map((row) => {
        const normalized = normalizeRow(row, maxColumns);
        const record = {};
        keys.forEach((key, index) => {
          record[key] = normalized[index];
        });
        return record;
      });
  }

  function createColumnKeys(headerRow, maxColumns) {
    const used = new Map();
    const keys = [];

    for (let i = 0; i < maxColumns; i += 1) {
      const raw = toCleanString(headerRow[i]);
      const base = raw || `column_${i + 1}`;
      const count = used.get(base) || 0;
      used.set(base, count + 1);
      keys.push(count === 0 ? base : `${base}_${count + 1}`);
    }

    return keys;
  }

  function findInvDateColumnIndex(rows) {
    const header = rows[0] || [];
    for (let i = 0; i < header.length; i += 1) {
      if (toCleanString(header[i]) === "INV_DATE") {
        return i;
      }
    }
    return -1;
  }

  function normalizeRow(row, maxColumns) {
    return Array.from({ length: maxColumns }, (_, index) => toCleanString(row[index]));
  }

  function toCleanString(value) {
    return String(value ?? "")
      .replace(/[\s\u00A0]+/g, " ")
      .trim();
  }

  function cloneRows(rows) {
    return rows.map((row) => row.map((value) => toCleanString(value)));
  }

  function resetJsonPreview() {
    state.activeJsonText = "";
    elements.jsonPreview.className = "json-preview json-empty";
    elements.jsonPreview.textContent = "JSON preview will appear here.";
    elements.copyJsonBtn.disabled = true;
    elements.copyStatus.textContent = "";
  }

  function setDatePopupStatus(message, isError) {
    elements.datePopupStatus.textContent = message;
    elements.datePopupStatus.style.color = isError ? "#a2342a" : "var(--muted)";
  }

  async function copyJsonToClipboard() {
    if (!state.activeJsonText) {
      return;
    }

    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(state.activeJsonText);
      } else {
        fallbackCopy(state.activeJsonText);
      }
      elements.copyStatus.textContent = "Copied";
    } catch (_) {
      elements.copyStatus.textContent = "Copy failed";
    }
  }

  function fallbackCopy(text) {
    const textarea = document.createElement("textarea");
    textarea.value = text;
    textarea.setAttribute("readonly", "");
    textarea.style.position = "absolute";
    textarea.style.left = "-9999px";
    document.body.appendChild(textarea);
    textarea.select();
    document.execCommand("copy");
    document.body.removeChild(textarea);
  }

  init();
})();
