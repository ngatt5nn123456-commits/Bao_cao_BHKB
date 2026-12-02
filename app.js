const IGNORED_SHEETS = new Set(["sheet1", "bảng tổng hợp"]);

const DEFAULT_SUMMARY_COLUMNS = [
  "Số tiền mã 41 cột trong quý",
  "Số tiền mã 23 cột trong quý",
  "Số tiền mã 24 cột trong quý",
  "Số còn dư mã 44 cột trong quý",
  "Số còn Thanh toán mã 45 cột trong quý",
  "Kinh phí tạm ứng phải nộp (mã 48 lũy kế)",
  "Kinh phí tạm ứng đã nộp (mã 49 lũy kế)",
  "Kinh phí tạm ứng đã nộp chuyển kỳ sau trong quý (mã 50)",
];

let targetFile = null;
let sourceFiles = [];
let outputBuffer = null;
let outputFileName = "Bang_tong_hop_ket_qua.xlsx";
let lastMatchedUnits = [];
let lastRules = [];

const targetInput = document.getElementById("targetInput");
const sourcesInput = document.getElementById("sourcesInput");
const targetDropzone = document.getElementById("targetDropzone");
const sourcesDropzone = document.getElementById("sourcesDropzone");
const targetLabel = document.getElementById("targetLabel");
const sourcesList = document.getElementById("sourcesList");
const btnProcess = document.getElementById("btnProcess");
const btnDownload = document.getElementById("btnDownload");
const btnReset = document.getElementById("btnReset");
const statusText = document.getElementById("statusText");
const searchInput = document.getElementById("searchInput");

function normalizeText(str) {
  return String(str || "")
    .normalize("NFC")
    .replace(/\s+/g, " ")
    .trim();
}

function normalizeCode(val) {
  if (val === null || val === undefined) return "";
  if (typeof val === "object") {
    if (val.result !== undefined) val = val.result;
    else if (val.richText) val = val.richText.map((r) => r.text).join("");
    else if (val.text) val = val.text;
  }
  if (typeof val === "number") {
    return Number.isInteger(val) ? String(val) : String(val).trim();
  }
  return normalizeText(val);
}

function getRawCellValue(cell) {
  if (!cell) return null;
  const v = cell.value;
  if (v && typeof v === "object") {
    if (v.result !== undefined) return v.result;
    if (v.richText) return v.richText.map((r) => r.text).join("");
    if (v.text) return v.text;
  }
  return v;
}

function toNumber(val) {
  if (val === null || val === undefined || val === "") return 0;
  if (typeof val === "number") return Number.isFinite(val) ? val : 0;
  const cleaned = String(val).trim().replace(/,/g, "");
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function colNumberToLetter(col) {
  let letter = "";
  let n = col;
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

function parseHeaderRules(ws, headerRow = 3, startCol = 4) {
  const rules = [];
  const row = ws.getRow(headerRow);
  const maxCol = Math.max(ws.columnCount || 11, 11);

  for (let c = startCol; c <= maxCol; c++) {
    const raw = getRawCellValue(row.getCell(c));
    if (raw === null || raw === undefined) continue;
    const headerText = normalizeText(raw);
    if (!headerText) continue;

    const lower = headerText.toLowerCase();
    let maMatch = lower.match(/mã\s*(\d+)/);
    if (!maMatch) maMatch = lower.match(/\((\d+)\)/);
    if (!maMatch) continue;

    const maSo = maMatch[1];
    let period = "trong_quy";
    if (lower.includes("lũy kế") || lower.includes("luỹ kế")) {
      period = "luy_ke";
    } else if (lower.includes("trong quý") || lower.includes("trong kỳ")) {
      period = "trong_quy";
    }

    rules.push({
      colIdx: c,
      colLetter: colNumberToLetter(c),
      headerText,
      maSo,
      period,
    });
  }
  return rules;
}

function extractChildSheet(ws, fileName) {
  const sheetName = normalizeText(ws.name);
  const kyQuyetToan = normalizeCode(getRawCellValue(ws.getCell("A2")));
  const innerCode = normalizeCode(getRawCellValue(ws.getCell("B2")));
  const unitName = normalizeCode(getRawCellValue(ws.getCell("C2")));
  const metrics = new Map();

  for (let r = 2; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const maSo = normalizeCode(getRawCellValue(row.getCell(6))); // Cột F
    if (!maSo) continue;
    const trongQuy = toNumber(getRawCellValue(row.getCell(7))); // Cột G
    const luyKe = toNumber(getRawCellValue(row.getCell(8)));    // Cột H
    metrics.set(maSo, { trongQuy, luyKe });
  }

  return { fileName, sheetName, kyQuyetToan, innerCode, unitName, metrics };
}

function findSummarySheet(wb, preferredName = "Bảng tổng hợp") {
  const targetNorm = normalizeText(preferredName).toLowerCase();
  return (
    wb.worksheets.find((s) => normalizeText(s.name).toLowerCase() === targetNorm) || null
  );
}

function createSummarySheet(wb, validChildren) {
  const ws = wb.addWorksheet("Bảng tổng hợp", {
    views: [{ state: "frozen", ySplit: 3 }],
  });

  // Đưa sheet Bảng tổng hợp lên đầu danh sách (vị trí 0)
  ws.orderNo = 0;

  const samplePeriod = validChildren.find((c) => c.kyQuyetToan)?.kyQuyetToan || "";
  const titleText = samplePeriod
    ? `Số liệu tổng hợp (Kỳ ${samplePeriod})`
    : "Số liệu tổng hợp";

  ws.mergeCells("A1:K1");
  const titleCell = ws.getCell("A1");
  titleCell.value = titleText;
  titleCell.font = { name: "Times New Roman", size: 14, bold: true };
  titleCell.alignment = { horizontal: "center", vertical: "middle" };
  ws.getRow(1).height = 28;

  const headers = ["STT", "Tên CSKCB", "Mã CSKCB", ...DEFAULT_SUMMARY_COLUMNS];
  const headerRow = ws.getRow(3);
  headerRow.height = 42;

  const thinBorder = {
    top: { style: "thin" },
    left: { style: "thin" },
    bottom: { style: "thin" },
    right: { style: "thin" },
  };

  headers.forEach((text, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = text;
    cell.font = { name: "Times New Roman", size: 11, bold: true };
    cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFF2F4F8" },
    };
    cell.border = thinBorder;
  });

  ws.getColumn(1).width = 7;
  ws.getColumn(2).width = 46;
  ws.getColumn(3).width = 12;
  for (let c = 4; c <= 11; c++) {
    ws.getColumn(c).width = 18;
  }

  // Tạo sẵn danh sách dòng CSKCB từ các sheet con hợp lệ
  const uniqueUnits = new Map();
  for (const child of validChildren) {
    uniqueUnits.set(child.sheetName, child);
  }

  let stt = 1;
  let rowIdx = 4;
  for (const child of uniqueUnits.values()) {
    const row = ws.getRow(rowIdx);
    row.getCell(1).value = stt++;
    row.getCell(1).alignment = { horizontal: "center", vertical: "middle" };
    row.getCell(2).value = child.unitName;
    row.getCell(2).alignment = { horizontal: "left", vertical: "middle", wrapText: true };
    row.getCell(3).value = child.sheetName;
    row.getCell(3).alignment = { horizontal: "center", vertical: "middle" };

    for (let c = 1; c <= 11; c++) {
      const cell = row.getCell(c);
      cell.font = { name: "Times New Roman", size: 11 };
      cell.border = thinBorder;
      if (c >= 4) {
        cell.numFmt = "#,##0";
        cell.alignment = { horizontal: "right", vertical: "middle" };
      }
    }
    rowIdx++;
  }

  return ws;
}

function setupDropzone(zone, input, onFiles) {
  zone.addEventListener("dragover", (e) => {
    e.preventDefault();
    zone.classList.add("dragover");
  });
  zone.addEventListener("dragleave", () => zone.classList.remove("dragover"));
  zone.addEventListener("drop", (e) => {
    e.preventDefault();
    zone.classList.remove("dragover");
    if (e.dataTransfer.files?.length) onFiles(Array.from(e.dataTransfer.files));
  });
  input.addEventListener("change", (e) => {
    if (e.target.files?.length) onFiles(Array.from(e.target.files));
    input.value = "";
  });
}

setupDropzone(targetDropzone, targetInput, (files) => {
  const xlsx = files.find((f) => f.name.toLowerCase().endsWith(".xlsx"));
  if (!xlsx) return;
  targetFile = xlsx;
  targetLabel.innerHTML = `Đã chọn: <strong>${xlsx.name}</strong>`;
  btnProcess.disabled = false;
  btnDownload.disabled = true;
  outputBuffer = null;
  statusText.textContent = "Sẵn sàng chạy tổng hợp.";
});

setupDropzone(sourcesDropzone, sourcesInput, (files) => {
  for (const f of files) {
    if (!f.name.toLowerCase().endsWith(".xlsx")) continue;
    if (!sourceFiles.some((sf) => sf.name === f.name && sf.size === f.size)) {
      sourceFiles.push(f);
    }
  }
  renderSourceChips();
});

function renderSourceChips() {
  sourcesList.innerHTML = "";
  sourceFiles.forEach((f, idx) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.innerHTML = `<span>${f.name}</span><button type="button" title="Xóa">×</button>`;
    chip.querySelector("button").addEventListener("click", () => {
      sourceFiles.splice(idx, 1);
      renderSourceChips();
    });
    sourcesList.appendChild(chip);
  });
}

btnReset.addEventListener("click", () => {
  targetFile = null;
  sourceFiles = [];
  outputBuffer = null;
  lastMatchedUnits = [];
  lastRules = [];
  targetLabel.innerHTML = 'Kéo thả file Excel vào đây hoặc <strong>bấm để chọn file</strong>';
  renderSourceChips();
  btnProcess.disabled = true;
  btnDownload.disabled = true;
  statusText.textContent = "Vui lòng chọn file Excel đích để bắt đầu.";
  ["rulesSection", "statsSection", "warningsSection", "previewSection"].forEach((id) =>
    document.getElementById(id).classList.add("hidden")
  );
});

btnProcess.addEventListener("click", async () => {
  if (!targetFile) return;
  if (typeof ExcelJS === "undefined") {
    alert("Không tải được thư viện ExcelJS. Vui lòng kiểm tra kết nối mạng để tải CDN.");
    return;
  }

  btnProcess.disabled = true;
  btnDownload.disabled = true;
  statusText.textContent = "Đang đọc và tổng hợp dữ liệu...";

  try {
    const targetBuf = await targetFile.arrayBuffer();
    const wbTarget = new ExcelJS.Workbook();
    await wbTarget.xlsx.load(targetBuf);

    const filesToScan = sourceFiles.length ? sourceFiles : [targetFile];
    const warnings = [];
    const allChildren = [];
    let skippedCount = 0;

    // 1. Quét trước toàn bộ sheet con từ tất cả các file nguồn
    for (const srcFile of filesToScan) {
      let wbSrc = wbTarget;
      if (srcFile !== targetFile) {
        const buf = await srcFile.arrayBuffer();
        wbSrc = new ExcelJS.Workbook();
        await wbSrc.xlsx.load(buf);
      }

      for (const wsChild of wbSrc.worksheets) {
        const normName = normalizeText(wsChild.name).toLowerCase();
        if (IGNORED_SHEETS.has(normName)) continue;

        const child = extractChildSheet(wsChild, srcFile.name);

        // Nguyên tắc: Chỉ khớp mã mới tổng hợp
        if (child.innerCode && child.sheetName !== child.innerCode) {
          warnings.push(
            `[${child.fileName}] Tên sheet '${child.sheetName}' không khớp với Mã CSKCB bên trong (cột B = '${child.innerCode}'). Đã bỏ qua.`
          );
          skippedCount++;
          continue;
        }

        allChildren.push(child);
      }
    }

    // 2. Tìm sheet 'Bảng tổng hợp' hoặc tự động sinh mới nếu chưa có
    let wsSummary = findSummarySheet(wbTarget);
    if (!wsSummary) {
      wsSummary = createSummarySheet(wbTarget, allChildren);
      warnings.unshift(
        "File đích chưa có sheet 'Bảng tổng hợp' nên hệ thống đã tự động tạo mới sheet 'Bảng tổng hợp' từ danh sách các sheet con hợp lệ."
      );
    }

    const rules = parseHeaderRules(wsSummary, 3, 4);
    if (!rules.length) {
      throw new Error("Không nhận diện được quy tắc cột nào tại dòng 3 của 'Bảng tổng hợp'.");
    }

    const codeMap = new Map();
    for (let r = 4; r <= wsSummary.rowCount; r++) {
      const code = normalizeCode(getRawCellValue(wsSummary.getRow(r).getCell(3))); // Cột C
      if (code) {
        if (!codeMap.has(code)) codeMap.set(code, []);
        codeMap.get(code).push(r);
      }
    }

    const seenCodes = new Map();
    const matchedUnits = [];
    let totalCells = 0;

    for (const child of allChildren) {
      if (!codeMap.has(child.sheetName)) {
        warnings.push(
          `[${child.fileName}] Mã '${child.sheetName}' không tồn tại ở cột C trên Bảng tổng hợp. Đã bỏ qua.`
        );
        skippedCount++;
        continue;
      }

      if (seenCodes.has(child.sheetName)) {
        warnings.push(
          `Cảnh báo trùng mã '${child.sheetName}': dữ liệu từ '${child.fileName}' sẽ ghi đè dữ liệu từ '${seenCodes.get(child.sheetName)}'.`
        );
      }
      seenCodes.set(child.sheetName, child.fileName);

      const targetRows = codeMap.get(child.sheetName);
      for (const rowIdx of targetRows) {
        const row = wsSummary.getRow(rowIdx);
        const rowValues = {};

        for (const rule of rules) {
          const m = child.metrics.get(rule.maSo) || { trongQuy: 0, luyKe: 0 };
          const val = rule.period === "trong_quy" ? m.trongQuy : m.luyKe;
          row.getCell(rule.colIdx).value = val;
          rowValues[rule.colLetter] = val;
          totalCells++;
        }

        const unitNameBth = normalizeCode(getRawCellValue(row.getCell(2)));
        matchedUnits.push({
          file: child.fileName,
          code: child.sheetName,
          row: rowIdx,
          unitName: unitNameBth || child.unitName,
          values: rowValues,
        });
      }
    }

    outputBuffer = await wbTarget.xlsx.writeBuffer();
    const baseName = targetFile.name.replace(/\.xlsx$/i, "");
    outputFileName = `${baseName}_DA_TONG_HOP.xlsx`;

    lastRules = rules;
    lastMatchedUnits = matchedUnits;

    renderRules(rules);
    renderStats(matchedUnits.length, totalCells, skippedCount, filesToScan.length);
    renderWarnings(warnings);
    renderPreviewTable(rules, matchedUnits);

    btnDownload.disabled = false;
    statusText.textContent = `Hoàn tất! Đã tổng hợp ${matchedUnits.length} CSKCB (${totalCells} ô).`;
  } catch (err) {
    alert("Lỗi: " + err.message);
    statusText.textContent = "Xử lý thất bại: " + err.message;
  } finally {
    btnProcess.disabled = false;
  }
});

btnDownload.addEventListener("click", () => {
  if (!outputBuffer) return;
  const blob = new Blob([outputBuffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = outputFileName;
  a.click();
  URL.revokeObjectURL(url);
});

searchInput.addEventListener("input", () => {
  const q = searchInput.value.trim().toLowerCase();
  const filtered = lastMatchedUnits.filter(
    (u) => u.code.toLowerCase().includes(q) || u.unitName.toLowerCase().includes(q)
  );
  renderPreviewRows(lastRules, filtered);
});

function renderRules(rules) {
  const grid = document.getElementById("rulesGrid");
  grid.innerHTML = rules
    .map(
      (r) => `
      <div class="rule-item">
        <div><strong>Cột ${r.colLetter}</strong> ← Mã số <strong>${r.maSo}</strong></div>
        <div>Nguồn: ${r.period === "trong_quy" ? "Cột G (Trong quý)" : "Cột H (Lũy kế)"}</div>
      </div>`
    )
    .join("");
  document.getElementById("rulesSection").classList.remove("hidden");
}

function renderStats(matched, cells, skipped, files) {
  document.getElementById("statMatched").textContent = matched;
  document.getElementById("statCells").textContent = cells;
  document.getElementById("statSkipped").textContent = skipped;
  document.getElementById("statFiles").textContent = files;
  document.getElementById("statsSection").classList.remove("hidden");
}

function renderWarnings(warnings) {
  const sec = document.getElementById("warningsSection");
  const list = document.getElementById("warningsList");
  if (!warnings.length) {
    sec.classList.add("hidden");
    return;
  }
  list.innerHTML = warnings.map((w) => `<li>${w}</li>`).join("");
  sec.classList.remove("hidden");
}

function renderPreviewTable(rules, units) {
  const thead = document.querySelector("#previewTable thead");
  thead.innerHTML = `
    <tr>
      <th>Dòng</th>
      <th>Mã CSKCB</th>
      <th>Tên đơn vị</th>
      ${rules.map((r) => `<th class="num">${r.colLetter} (Mã ${r.maSo})</th>`).join("")}
      <th>File nguồn</th>
    </tr>`;
  renderPreviewRows(rules, units);
  document.getElementById("previewSection").classList.remove("hidden");
}

function renderPreviewRows(rules, units) {
  const tbody = document.querySelector("#previewTable tbody");
  const fmt = (n) => Number(n || 0).toLocaleString("en-US");
  tbody.innerHTML = units
    .map(
      (u) => `
      <tr>
        <td>${u.row}</td>
        <td><strong>${u.code}</strong></td>
        <td>${u.unitName}</td>
        ${rules.map((r) => `<td class="num">${fmt(u.values[r.colLetter])}</td>`).join("")}
        <td>${u.file}</td>
      </tr>`
    )
    .join("");
}
