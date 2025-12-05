
// ---------------- CONFIG ----------------

// Your target schema columns
const TARGET_SCHEMA = [
  { name: "Conf?",      required: false, type: "string", aliases: ["conf","confirm","conf?"] },
  { name: "Code",       required: false, type: "string", aliases: ["code","tag","trial code"] }, // auto-filled if unmapped
  { name: "Name",       required: false, type: "string", aliases: ["name","trial name"] },
  { name: "Type",       required: false, type: "string", aliases: ["type"] },
  { name: "Workplan",   required: false, type: "string", aliases: ["workplan"] },
  { name: "Description",required: false, type: "string", aliases: ["description","notes"] },
  { name: "Group",      required: false, type: "string", aliases: ["site","group","location"] }, // auto-filled if unmapped
];

// Known group/site codes (edit to your full list)
const GROUP_CODES = {
  WHAK: "Whakarewarewa",
  HANM: "Hanmer",
  TAPA: "Tapanui",
  WASH: "Washdyke",     // <-- adjust if different
  GLEN: "Glenbervie",
  WAIT: "Waitara",      // <-- adjust if different
  HARI: "Harihari",
};

// Build regex to find any group code in text (case-insensitive)
const GROUP_REGEX = new RegExp(`\\b(${Object.keys(GROUP_CODES).join("|")})\\b`, "i");

// Tag detection:
// One optional prefix (single letter OR 1-2 digits), optional hyphen/space, then 1-5 digits
// Examples matched: "A123", "12-345", "003", "K001", "7 12345"
const TAG_FULL_REGEX = /\b((?:[A-Za-z]|\d{1,2})[-\s]?(\d{1,5}))\b/g;

// ---------------------------------------

// --- State ---
let workbookData = null;      // { sheets: {name: rows[]}, headers: {sheetName: headerRowIndex} }
let currentSheetName = null;
let sourceHeaders = [];
let rows = [];
let mapping = {};
let cleanedRows = [];
let cellErrors = {};
let lastPastedText = "";

// ---- Helpers ----
const el = (id) => document.getElementById(id);
const toSlug = (s) => String(s || "").trim().toLowerCase();
const isEmptyRow = (obj) => Object.values(obj).every(v => String(v || "").trim() === "");
const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const showStep = (id) => { document.querySelectorAll(".step").forEach(s => s.classList.remove("active")); el(id).classList.add("active"); };

function uniq(arr) {
  return Array.from(new Set(arr.filter(Boolean)));
}

// Basic fuzzy match (normalize, strip spaces/punc, compare)
function guessHeaderFor(field) {
  const aliases = [field.name, ...(field.aliases || [])].map(a => toSlug(a).replace(/[^a-z0-9]/g, ""));
  const simplified = sourceHeaders.map(h => ({ original: h, slug: toSlug(h).replace(/[^a-z0-9]/g, "") }));
  for (const sh of simplified) if (aliases.includes(sh.slug)) return sh.original;
  for (const sh of simplified) if (aliases.some(a => sh.slug.includes(a) || a.includes(sh.slug))) return sh.original;
  return null;
}

// ---- Upload handling (file) ----
function handleFile(file) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const wb = XLSX.read(data, { type: "array" });
    workbookData = { sheets: {}, headers: {} };

    const sheetSelect = el("sheetSelect");
    sheetSelect.innerHTML = "";
    wb.SheetNames.forEach(name => {
      const ws = wb.Sheets[name];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false });
      workbookData.sheets[name] = aoa;
      workbookData.headers[name] = 1;
      const opt = document.createElement("option");
      opt.value = name; opt.textContent = name;
      sheetSelect.appendChild(opt);
    });

    currentSheetName = wb.SheetNames[0];
    el("uploadOptions").classList.remove("hidden");
    renderUploadPreview();
  };
  reader.readAsArrayBuffer(file);
}

// ---- Upload handling (paste) ----
function parseTSV(text) {
  // Excel copies as TSV; handle commas as fallback
  const lines = text.split(/\r?\n/).filter(l => l.trim() !== "");
  const separator = lines[0]?.includes("\t") ? "\t" : ",";
  return lines.map(line => line.split(separator));
}

function usePastedData() {
  if (!lastPastedText.trim()) {
    alert("Please paste from Excel into the box first (Ctrl+V).");
    return;
  }
  const aoa = parseTSV(lastPastedText);
  workbookData = { sheets: { Pasted: aoa }, headers: { Pasted: 1 } };
  currentSheetName = "Pasted";

  // Populate sheet select with 'Pasted'
  const sheetSelect = el("sheetSelect");
  sheetSelect.innerHTML = "";
  const opt = document.createElement("option");
  opt.value = "Pasted"; opt.textContent = "Pasted";
  sheetSelect.appendChild(opt);

  el("uploadOptions").classList.remove("hidden");
  renderUploadPreview();
}

function renderUploadPreview() {
  const sheetName = el("sheetSelect").value;
  const headerRow = Number(el("headerRow").value);
  currentSheetName = sheetName;
  workbookData.headers[sheetName] = headerRow;

  const aoa = workbookData.sheets[sheetName] || [];
  sourceHeaders = (aoa[headerRow - 1] || []).map((h, i) => h || `Column${i+1}`);
  rows = aoa.slice(headerRow).map(rowArr => {
    const obj = {};
    sourceHeaders.forEach((h, idx) => obj[h] = (rowArr[idx] ?? ""));
    return obj;
  });

  // Update footer counts
  el("rowCount").textContent = rows.length;
  el("colCount").textContent = sourceHeaders.length;

  const preview = el("uploadPreview");
  preview.innerHTML = "";
  const table = document.createElement("table");
  const thead = document.createElement("thead");
  const tbody = document.createElement("tbody");
  const trh = document.createElement("tr");
  sourceHeaders.forEach(h => { const th = document.createElement("th"); th.textContent = h; trh.appendChild(th); });
  thead.appendChild(trh);
  rows.slice(0, 8).forEach(r => {
    const tr = document.createElement("tr");
    sourceHeaders.forEach(h => { const td = document.createElement("td"); td.textContent = r[h]; tr.appendChild(td); });
    tbody.appendChild(tr);
  });
  table.appendChild(thead); table.appendChild(tbody);
  preview.appendChild(table);
}

// ---- Mapping UI ----
function renderMappingUI() {
  const container = el("mappingContainer");
  container.innerHTML = "";
  TARGET_SCHEMA.forEach(field => {
    const row = document.createElement("div");
    row.className = "map-row";

    const label = document.createElement("label");
    label.textContent = `${field.name}${field.required ? " *" : ""}`;

    const sel = document.createElement("select");
    const emptyOpt = document.createElement("option");
    emptyOpt.value = ""; emptyOpt.textContent = "— Not mapped —";
    sel.appendChild(emptyOpt);
    sourceHeaders.forEach(h => { const opt = document.createElement("option"); opt.value = h; opt.textContent = h; sel.appendChild(opt); });

    const guess = guessHeaderFor(field);
    if (guess) sel.value = guess;

    sel.addEventListener("change", () => { mapping[field.name] = sel.value || null; });
    mapping[field.name] = sel.value || null;

    row.appendChild(label);
    row.appendChild(sel);
    container.appendChild(row);
  });
}

function autoMap() {
  TARGET_SCHEMA.forEach(f => { mapping[f.name] = guessHeaderFor(f) || null; });
  renderMappingUI();
}

// ---- Cleaning + Detection + Validation ----
function normalizeValue(field, raw) {
  let val = raw;
  if (el("trimWhitespace").checked) val = String(val ?? "").trim();
  if (field.type === "date" && el("normalizeDates").checked) {
    const d = dayjs(val);
    if (d.isValid()) return d.format("YYYY-MM-DD");
  }
  return val;
}

function detectTagsInRow(rowObj) {
  const textCells = Object.values(rowObj).map(v => String(v ?? ""));
  const found = [];
  for (const cell of textCells) {
    TAG_FULL_REGEX.lastIndex = 0;
    let m;
    while ((m = TAG_FULL_REGEX.exec(cell)) !== null) {
      const full = m[1];         // e.g., "A123" or "12-345" or "003"
      const numeric = m[2];      // e.g., "123" or "345" or "003"
      found.push({ full, numeric });
    }
  }
  // Prefer first, but ensure uniqueness by numeric
  const dedupByNumeric = {};
  for (const f of found) if (!dedupByNumeric[f.numeric]) dedupByNumeric[f.numeric] = f.full;
  const first = found[0] || null;
  return {
    firstFull: first?.full || "",
    firstNumeric: first?.numeric || "",
    allNumerics: Object.keys(dedupByNumeric),
    allFull: Object.values(dedupByNumeric),
  };
}

function detectGroupsInRow(rowObj) {
  const text = Object.values(rowObj).map(v => String(v ?? "")).join(" ");
  const matches = text.match(new RegExp(GROUP_REGEX, "gi")) || [];
  const codes = uniq(matches.map(m => m.toUpperCase()));
  return {
    codes,
    names: codes.map(c => GROUP_CODES[c] || c),
    firstCode: codes[0] || "",
  };
}

function validateRow(idx, mappedRow) {
  const errs = {};
  // Basic validations (add more as needed)
  TARGET_SCHEMA.forEach(field => {
    const v = mappedRow[field.name];
    if (field.required && (!v || String(v).trim() === "")) errs[field.name] = "Required field is empty.";
    if (field.type === "email" && v && !emailRegex.test(String(v))) errs[field.name] = "Invalid email format.";
    if (field.type === "date" && v && !dayjs(v).isValid()) errs[field.name] = "Invalid date.";
  });
  if (Object.keys(errs).length) cellErrors[idx] = errs;
}

function runCleanAndValidate() {
  cellErrors = {};
  const mapped = [];

  rows.forEach((r, idx) => {
    // Map fields
    const obj = {};
    TARGET_SCHEMA.forEach(field => {
      const src = mapping[field.name];
      const raw = src ? r[src] : "";
      const val = normalizeValue(field, raw);
      obj[field.name] = val;
    });

    // Auto-detect Code tag if not mapped or empty
    if (el("autoDetectTags").checked) {
      const existingCode = String(obj["Code"] || "").trim();
      if (!existingCode) {
        const tag = detectTagsInRow(r);
        obj["Code"] = tag.firstFull || tag.firstNumeric || "";
      }
    }

    // Auto-detect Group/site if not mapped or empty
    if (el("autoDetectGroups").checked) {
      const existingGroup = String(obj["Group"] || "").trim();
      if (!existingGroup) {
        const grp = detectGroupsInRow(r);
        // If multiple groups found, join with commas; otherwise first code
        obj["Group"] = grp.codes.length > 1 ? grp.codes.join(",") : grp.firstCode;
      }
    }

    mapped.push(obj);
  });

  // Optionally remove empty rows after mapping
  cleanedRows = el("removeEmptyRows").checked
    ? mapped.filter(r => !isEmptyRow(r))
    : mapped;

  // Sort by Group, then Code (numeric aware)
  cleanedRows.sort((a, b) => {
    const gA = (a["Group"] || "").toUpperCase();
    const gB = (b["Group"] || "").toUpperCase();
    if (gA !== gB) return gA < gB ? -1 : 1;

    // Extract numeric part for Code sorting
    const numA = (String(a["Code"] || "").match(/\d{1,5}/) || [""])[0];
    const numB = (String(b["Code"] || "").match(/\d{1,5}/) || [""])[0];
    const nA = numA ? parseInt(numA, 10) : Number.POSITIVE_INFINITY;
    const nB = numB ? parseInt(numB, 10) : Number.POSITIVE_INFINITY;
    return nA - nB;
  });

  // Validate
  cleanedRows.forEach((r, idx) => validateRow(idx, r));

  renderValidationSummary();
  renderEditableTable();
}

function renderValidationSummary() {
  const summary = el("validationSummary");
  const errorCount = Object.values(cellErrors).reduce((acc, e) => acc + Object.keys(e).length, 0);
  summary.innerHTML = `
    <strong>${cleanedRows.length}</strong> rows ready.
    <span style="color:${errorCount ? '#b91c1c' : '#10b981'}">
      ${errorCount ? errorCount + " issues found — edit highlighted cells below." : "No issues detected."}
    </span>
  `;
}

// Editable grid (with Group then Code shown first to mimic your DB)
function renderEditableTable() {
  const container = el("tableContainer");
  container.innerHTML = "";

  const order = ["Conf?","Code","Name","Type","Workplan","Description","Group"];
  const displayFields = TARGET_SCHEMA
    .slice().sort((a,b) => order.indexOf(a.name) - order.indexOf(b.name));

  const table = document.createElement("table");
  const thead = document.createElement("thead");
  const tbody = document.createElement("tbody");

  const trh = document.createElement("tr");
  displayFields.forEach(f => { const th = document.createElement("th"); th.textContent = f.name; trh.appendChild(th); });
  thead.appendChild(trh);

  cleanedRows.forEach((row, rIdx) => {
    const tr = document.createElement("tr");
    displayFields.forEach(f => {
      const td = document.createElement("td");
      const inp = document.createElement("input");
      inp.value = row[f.name] ?? "";
      inp.addEventListener("change", () => {
        cleanedRows[rIdx][f.name] = inp.value;
        runCleanAndValidate(); // re-validate on edit
      });

      const errs = cellErrors[rIdx] || {};
      if (errs[f.name]) { td.classList.add("error"); inp.title = errs[f.name]; }
      td.appendChild(inp);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.appendChild(thead); table.appendChild(tbody);
  container.appendChild(table);
}

function exportCSV() {
  const headers = ["Conf?","Code","Name","Type","Workplan","Description","Group"];
  const lines = [headers.join(",")];
  cleanedRows.forEach(r => {
    const rowVals = headers.map(h => {
      const v = r[h] ?? "";
      const needsQuote = /[",\n]/.test(String(v));
      let out = String(v).replace(/"/g, '""');
      return needsQuote ? `"${out}"` : out;
    });
    lines.push(rowVals.join(","));
  });
  const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "cleaned_data.csv";
    a.click();
  }
