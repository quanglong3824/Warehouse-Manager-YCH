import { MarkdownLocatorReader } from "./markdown-locator-reader.js";
import { ExcelToMarkdown } from "./excel-to-markdown.js";

const LOCATOR_FILE_URL = "./data/stdlocatorreport-32.md";
const DISPLAY_COLUMNS = ["Location", "Whse", "Aisle", "Location Type", "Product Code", "Product Desc", "Lot No", "Status Code", "Life", "Physical Quantity", "Scan Pick", "Allocated", "Avail Qty", "Qc", "#PLT", "To Plt", "Lẻ", "Expiry Date", "Remaining", "% Shelf life", "Pallet ID", "PO Number"];
const GROUP_COLUMNS = ["Whse", "Location", "Product Code", "Lot No"];
const PAGE_SIZE_DEFAULT = 25;
const aliases = {
  "Whse": ["whse", "warehouse", "wh", "warehouse code"],
  "Aisle": ["aisle"],
  "Location": ["location", "loc", "locator", "locatin"],
  "Location Type": ["location type", "sloc", "storage location type"],
  "Vendor Code": ["vendor code", "vendor"],
  "Product Code": ["product code", "pro code", "sku", "item code", "material code"],
  "Product Desc": ["product desc", "product description", "description", "item description"],
  "Lot No": ["lot no", "lot", "batch", "batch no", "lot number"],
  "GRN Date": ["grn date", "received date"],
  "Expiry Date": ["expiry date", "expiry", "expiration date", "expiration"],
  "Pallet ID": ["pallet id", "plt id", "license plate", "lpn"],
  "Status Code": ["status code", "s.tus", "status", "stock status"],
  "Issue UOM": ["issue uom", "uom", "unit"],
  "Avail Qty": ["avail qty", "avail", "available", "available qty"],
  "Resv Qty": ["resv qty", "reserved qty", "reserved"],
  "Physical Quantity": ["physical quantity", "phys qty", "physical qty", "on hand"],
  "PO Number": ["po number", "po no", "purchase order"],
  "Scan Pick": ["scan pick", "scanned pick", "pick scanned", "picked qty"],
  "Allocated": ["alloc", "allocated", "allocated qty", "allocation"],
  "Qc": ["qc", "quality control", "qc qty"],
  "#PLT": ["#plt", "plt", "pallets", "pallet count", "no of pallets"],
  "To Plt": ["to plt", "to pallet", "pallet qty"],
  "Lẻ": ["lẻ", "le", "loose", "loose qty", "loose quantity"],
  "Life": ["life", "shelf life"],
  "Remaining": ["remaining", "days remaining", "remaining days"],
  "% Shelf life": ["% shelf life", "shelf life %", "remaining shelf life"]
};

let locatorRecords = [];
let filteredRecords = [];
let displayRecords = [];
let generatedMarkdown = "";
let generatedMarkdownFileName = "";
let currentPage = 1;
let sortColumn = "Location";
let sortDirection = "asc";
let currentView = "location";

const byId = id => document.getElementById(id);
const elements = {
  excelFileInput: byId("excelFileInput"), markdownFileInput: byId("markdownFileInput"), btnLoadServer: byId("btnLoadServer"), btnDownloadMarkdown: byId("btnDownloadMarkdown"),
  loadingBox: byId("loadingBox"), loadingTitle: byId("loadingTitle"), loadingDetail: byId("loadingDetail"), statusBadge: byId("statusBadge"),
  summarySection: byId("summarySection"), searchSection: byId("searchSection"), totalRecords: byId("totalRecords"), totalLocations: byId("totalLocations"), totalPallets: byId("totalPallets"), totalAvailableQty: byId("totalAvailableQty"),
  totalAllocated: byId("totalAllocated"), totalScanned: byId("totalScanned"), totalTopUp: byId("totalTopUp"), searchField: byId("searchField"), searchInput: byId("searchInput"),
  warehouseFilter: byId("warehouseFilter"), locationTypeFilter: byId("locationTypeFilter"), pageSize: byId("pageSize"), btnClear: byId("btnClear"), btnExportCsv: byId("btnExportCsv"),
  btnPrevPage: byId("btnPrevPage"), btnNextPage: byId("btnNextPage"), pageInfo: byId("pageInfo"), resultInfo: byId("resultInfo"), resultTable: byId("resultTable"), emptyState: byId("emptyState"),
  viewLocation: byId("viewLocation"), viewDetails: byId("viewDetails"), groupingHint: byId("groupingHint")
};

byId("todayDate").textContent = new Intl.DateTimeFormat("vi-VN", { weekday: "long", day: "2-digit", month: "long", year: "numeric" }).format(new Date());
elements.excelFileInput.addEventListener("change", importExcelFile);
elements.markdownFileInput.addEventListener("change", importMarkdownFile);
elements.btnLoadServer.addEventListener("click", loadMarkdownFromServer);
elements.btnDownloadMarkdown.addEventListener("click", downloadGeneratedMarkdown);
elements.btnClear.addEventListener("click", clearSearch);
elements.btnExportCsv.addEventListener("click", exportCsv);
elements.btnPrevPage.addEventListener("click", () => changePage(currentPage - 1));
elements.btnNextPage.addEventListener("click", () => changePage(currentPage + 1));
elements.searchInput.addEventListener("input", debounce(searchLocator, 160));
elements.searchField.addEventListener("change", searchLocator);
elements.warehouseFilter.addEventListener("change", searchLocator);
elements.locationTypeFilter.addEventListener("change", searchLocator);
elements.pageSize.addEventListener("change", () => { currentPage = 1; renderCurrentPage(); });
elements.searchInput.addEventListener("keydown", event => { if (event.key === "Escape") clearSearch(); });
elements.viewLocation.addEventListener("click", () => setView("location"));
elements.viewDetails.addEventListener("click", () => setView("details"));
elements.resultTable.querySelector("thead").addEventListener("click", event => {
  const header = event.target.closest("th[data-column]");
  if (!header) return;
  const column = header.dataset.column;
  sortDirection = sortColumn === column && sortDirection === "asc" ? "desc" : "asc";
  sortColumn = column;
  renderCurrentPage();
});

async function importExcelFile(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    resetGeneratedMarkdown();
    setLoading(true, "Đang xử lý file Excel...", file.name);
    await nextFrame();
    const converted = await ExcelToMarkdown.convertFile(file, { onProgress: message => { elements.loadingDetail.textContent = message; } });
    generatedMarkdown = converted.markdown;
    generatedMarkdownFileName = file.name;
    elements.btnDownloadMarkdown.disabled = false;
    updateLoading("Đang nạp dữ liệu Locator...", `${formatNumber(converted.rowCount)} bản ghi, ${formatNumber(converted.columnCount)} cột`);
    await nextFrame();
    await finishImport(MarkdownLocatorReader.parse(generatedMarkdown), `${file.name} → Locator`);
  } catch (error) { handleError(error); }
  finally { setLoading(false); event.target.value = ""; }
}

async function importMarkdownFile(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    resetGeneratedMarkdown();
    setLoading(true, "Đang đọc báo cáo Markdown...", file.name);
    await nextFrame();
    await finishImport(await MarkdownLocatorReader.readFromFile(file), file.name);
  } catch (error) { handleError(error); }
  finally { setLoading(false); event.target.value = ""; }
}

async function loadMarkdownFromServer() {
  try {
    resetGeneratedMarkdown();
    setLoading(true, "Đang tải dữ liệu mẫu...", LOCATOR_FILE_URL);
    await nextFrame();
    await finishImport(await MarkdownLocatorReader.readFromUrl(LOCATOR_FILE_URL), "Báo cáo mẫu trên repository");
  } catch (error) { handleError(error); }
  finally { setLoading(false); }
}

async function finishImport(result, sourceName) {
  locatorRecords = result.records.map(normalizeRecord).filter(record => record.Location || record["Product Code"] || record["Pallet ID"]);
  if (!locatorRecords.length) throw new Error("Không tìm thấy bản ghi hàng hóa hợp lệ. Kiểm tra header Location, Product Code/Pro Code và dữ liệu trong file.");
  updateSummary();
  populateFilters();
  elements.summarySection.classList.remove("hidden");
  elements.searchSection.classList.remove("hidden");
  elements.statusBadge.textContent = `${formatNumber(locatorRecords.length)} dòng dữ liệu`;
  elements.statusBadge.title = sourceName;
  elements.statusBadge.classList.add("ready");
  elements.searchInput.value = "";
  elements.searchField.value = "all";
  elements.warehouseFilter.value = "";
  elements.locationTypeFilter.value = "";
  currentPage = 1;
  searchLocator();
}

function normalizeRecord(record) {
  const byNormalizedName = new Map(Object.entries(record).map(([key, value]) => [normalizeHeader(key), value]));
  const normalized = { ...record };
  for (const [canonical, names] of Object.entries(aliases)) {
    const match = [canonical, ...names].map(normalizeHeader).find(key => byNormalizedName.has(key));
    if (match !== undefined) normalized[canonical] = byNormalizedName.get(match);
  }
  for (const key of DISPLAY_COLUMNS) if (normalized[key] === undefined) normalized[key] = "";
  return normalized;
}

function normalizeHeader(value) {
  return String(value ?? "").toLocaleLowerCase("vi").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/[^a-z0-9#%]+/g, "").trim();
}

function populateFilters() {
  fillFilter(elements.warehouseFilter, "Whse", "Tất cả kho");
  fillFilter(elements.locationTypeFilter, "Location Type", "Tất cả loại");
}
function fillFilter(select, key, placeholder) {
  const values = [...new Set(locatorRecords.map(record => String(record[key] ?? "").trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b, "vi", { numeric: true }));
  select.replaceChildren(new Option(placeholder, ""));
  for (const value of values) select.add(new Option(value, value));
}

function makeLocationRows(records) {
  const groups = new Map();
  for (const record of records) {
    const key = GROUP_COLUMNS.map(column => String(record[column] ?? "").trim().toLocaleLowerCase("vi")).join("\u001f");
    let group = groups.get(key);
    if (!group) {
      group = { ...record, "Physical Quantity": 0, "Scan Pick": 0, Allocated: 0, "Avail Qty": 0, Qc: 0, "#PLT": 0, "To Plt": 0, "Lẻ": 0, _palletIds: new Set(), _rowCount: 0, _hasPalletCount: false, _hasLooseColumn: false, _hasAllocationColumn: false, _hasScanColumn: false };
      groups.set(key, group);
    }
    group._rowCount++;
    for (const field of ["Physical Quantity", "Scan Pick", "Allocated", "Avail Qty", "Qc", "#PLT", "To Plt", "Lẻ"]) {
      const exists = String(record[field] ?? "").trim() !== "";
      group[field] += parseNumber(record[field]);
      if (field === "#PLT" && exists) group._hasPalletCount = true;
      if (field === "Lẻ" && exists) group._hasLooseColumn = true;
      if (field === "Allocated" && exists) group._hasAllocationColumn = true;
      if (field === "Scan Pick" && exists) group._hasScanColumn = true;
    }
    if (record["Pallet ID"]) group._palletIds.add(String(record["Pallet ID"]).trim());
  }
  return [...groups.values()].map(group => {
    const palletCount = group._palletIds.size || (group._hasPalletCount ? group["#PLT"] : group._rowCount);
    return { ...group, "#PLT": palletCount, "Pallet ID": [...group._palletIds].join(", "), "Location Lines": group._rowCount, _topUp: group._hasLooseColumn && group["Lẻ"] > 0 && group["Avail Qty"] > 0 && group["Allocated"] <= 0 && group["Scan Pick"] <= 0, _palletIds: undefined };
  });
}

function searchLocator() {
  const keyword = elements.searchInput.value.trim().toLocaleLowerCase("vi");
  const field = elements.searchField.value;
  const warehouse = elements.warehouseFilter.value;
  const locationType = elements.locationTypeFilter.value;
  const base = currentView === "location" ? makeLocationRows(locatorRecords) : locatorRecords;
  displayRecords = base;
  filteredRecords = base.filter(record => {
    if (warehouse && String(record.Whse ?? "") !== warehouse) return false;
    if (locationType && String(record["Location Type"] ?? "") !== locationType) return false;
    if (!keyword) return true;
    const values = field === "all" ? DISPLAY_COLUMNS.map(column => record[column] ?? "") : [record[field] ?? ""];
    return values.some(value => String(value).toLocaleLowerCase("vi").includes(keyword));
  });
  currentPage = 1;
  renderCurrentPage();
}

function renderCurrentPage() {
  const pageSize = Number(elements.pageSize.value) || PAGE_SIZE_DEFAULT;
  const pageCount = Math.max(1, Math.ceil(filteredRecords.length / pageSize));
  currentPage = Math.min(Math.max(currentPage, 1), pageCount);
  const sorted = [...filteredRecords].sort((a, b) => compareValues(a[sortColumn], b[sortColumn]) * (sortDirection === "asc" ? 1 : -1));
  const start = (currentPage - 1) * pageSize;
  const pageRecords = sorted.slice(start, start + pageSize);
  renderResults(pageRecords);
  elements.emptyState.classList.toggle("hidden", filteredRecords.length > 0);
  elements.resultTable.classList.toggle("hidden", filteredRecords.length === 0);
  elements.resultInfo.textContent = filteredRecords.length
    ? `Đang hiển thị ${formatNumber(start + 1)}–${formatNumber(Math.min(start + pageSize, filteredRecords.length))} / ${formatNumber(filteredRecords.length)} ${currentView === "location" ? "dòng vị trí · gom theo kho + location + SKU + lot" : "dòng chi tiết"}${filteredRecords.length !== displayRecords.length ? ` (tổng ${formatNumber(displayRecords.length)})` : ""}.`
    : "Không tìm thấy kết quả phù hợp.";
  elements.pageInfo.textContent = filteredRecords.length ? `Trang ${formatNumber(currentPage)} / ${formatNumber(pageCount)}` : "Không có dữ liệu";
  elements.btnPrevPage.disabled = currentPage <= 1 || filteredRecords.length === 0;
  elements.btnNextPage.disabled = currentPage >= pageCount || filteredRecords.length === 0;
}

function renderResults(records) {
  const thead = elements.resultTable.querySelector("thead");
  const tbody = elements.resultTable.querySelector("tbody");
  thead.replaceChildren(); tbody.replaceChildren();
  const columns = currentView === "location" ? [...DISPLAY_COLUMNS.slice(0, 20), "Location Lines", "Pallet Status", "Hạ bù"] : DISPLAY_COLUMNS;
  const headerRow = document.createElement("tr");
  for (const column of columns) {
    const th = document.createElement("th"); th.dataset.column = column; th.scope = "col";
    th.textContent = `${column}${sortColumn === column ? (sortDirection === "asc" ? " ↑" : " ↓") : ""}`;
    th.setAttribute("aria-sort", sortColumn === column ? (sortDirection === "asc" ? "ascending" : "descending") : "none");
    headerRow.appendChild(th);
  }
  thead.appendChild(headerRow);
  const fragment = document.createDocumentFragment();
  for (const record of records) {
    const row = document.createElement("tr");
    for (const column of columns) {
      const cell = document.createElement("td");
      if (column === "Pallet Status") {
        const statuses = [];
        if (parseNumber(record["Scan Pick"]) > 0) statuses.push(makeBadge("Đã scan pick", "picked"));
        if (parseNumber(record.Allocated) > 0) statuses.push(makeBadge("Đã allocated", "allocated"));
        if (!statuses.length) statuses.push(makeBadge(parseNumber(record["Avail Qty"]) > 0 ? "Sẵn sàng" : "Hết khả dụng", parseNumber(record["Avail Qty"]) > 0 ? "available" : "empty"));
        cell.append(...statuses);
      } else if (column === "Hạ bù") {
        if (record._topUp) cell.append(makeBadge(`Có thể hạ bù · ${formatNumber(record["Lẻ"])}`, "topup"));
        else if (!record._hasLooseColumn) cell.append(makeBadge("Thiếu cột Lẻ", "unknown"));
        else cell.append(makeBadge(record.Allocated > 0 || record["Scan Pick"] > 0 ? "Đang xử lý · không hạ bù" : "Không có hàng lẻ", "unknown"));
      } else {
        const value = column === "Location Lines" ? record._rowCount : record[column];
        const text = column === "#PLT" || ["Physical Quantity", "Scan Pick", "Allocated", "Avail Qty", "Qc", "Lẻ"].includes(column) ? formatMetric(value) : String(value ?? "");
        cell.textContent = text; cell.title = text;
      }
      row.appendChild(cell);
    }
    fragment.appendChild(row);
  }
  tbody.appendChild(fragment);
}

function makeBadge(text, type) { const badge = document.createElement("span"); badge.className = `state-badge state-${type}`; badge.textContent = text; return badge; }
function formatMetric(value) { return value === "" || value === null || value === undefined ? "—" : formatNumber(parseNumber(value)); }
function updateSummary() {
  const locations = new Set(); const pallets = new Set();
  let available = 0; let allocated = 0; let scanned = 0; let topUp = 0;
  for (const record of locatorRecords) {
    if (record.Location?.trim()) locations.add(record.Location.trim());
    if (record["Pallet ID"]?.trim()) pallets.add(record["Pallet ID"].trim());
    available += parseNumber(record["Avail Qty"]); allocated += parseNumber(record.Allocated); scanned += parseNumber(record["Scan Pick"]);
  }
  if (!pallets.size) for (const row of makeLocationRows(locatorRecords)) pallets.add(`${row.Whse}|${row.Location}|${row["Product Code"]}|${row["Lot No"]}|${row["#PLT"]}`);
  topUp = makeLocationRows(locatorRecords).filter(record => record._topUp).length;
  elements.totalRecords.textContent = formatNumber(locatorRecords.length);
  elements.totalLocations.textContent = formatNumber(locations.size);
  elements.totalPallets.textContent = formatNumber(pallets.size);
  elements.totalAvailableQty.textContent = formatNumber(available);
  elements.totalAllocated.textContent = formatNumber(allocated);
  elements.totalScanned.textContent = formatNumber(scanned);
  elements.totalTopUp.textContent = formatNumber(topUp);
}
function setView(view) {
  currentView = view;
  elements.viewLocation.classList.toggle("active", view === "location");
  elements.viewDetails.classList.toggle("active", view === "details");
  elements.viewLocation.setAttribute("aria-pressed", String(view === "location"));
  elements.viewDetails.setAttribute("aria-pressed", String(view === "details"));
  elements.groupingHint.textContent = view === "location" ? "Gom theo kho + location + SKU + lot để theo dõi số pallet, phân bổ và hàng lẻ có thể hạ bù." : "Chi tiết từng dòng từ báo cáo gốc. Hàng đã allocated hoặc scan pick được đánh dấu riêng.";
  sortColumn = "Location"; sortDirection = "asc"; searchLocator();
}
function changePage(page) { currentPage = page; renderCurrentPage(); }
function exportCsv() {
  if (!filteredRecords.length) return;
  const columns = currentView === "location" ? [...DISPLAY_COLUMNS.slice(0, 20), "Location Lines", "Pallet Status", "Hạ bù"] : DISPLAY_COLUMNS;
  const csvEscape = value => `"${String(value ?? "").replace(/"/g, '""')}"`;
  const valueFor = (record, column) => column === "Location Lines" ? record._rowCount : column === "Pallet Status" ? [parseNumber(record["Scan Pick"]) > 0 ? "Đã scan pick" : "", parseNumber(record.Allocated) > 0 ? "Đã allocated" : ""].filter(Boolean).join("; ") || "Sẵn sàng" : column === "Hạ bù" ? record._topUp ? `Có thể hạ bù (${record["Lẻ"]})` : "Không" : record[column];
  const lines = [columns.map(csvEscape).join(","), ...filteredRecords.map(record => columns.map(column => csvEscape(valueFor(record, column))).join(","))];
  const blob = new Blob(["\uFEFF", lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob); const link = document.createElement("a");
  link.href = url; link.download = `warehouse-${currentView}-${new Date().toISOString().slice(0, 10)}.csv`; link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
function downloadGeneratedMarkdown() { try { ExcelToMarkdown.download(generatedMarkdown, generatedMarkdownFileName); } catch (error) { handleError(error); } }
function resetGeneratedMarkdown() { generatedMarkdown = ""; generatedMarkdownFileName = ""; elements.btnDownloadMarkdown.disabled = true; }
function clearSearch() { elements.searchInput.value = ""; elements.searchField.value = "all"; elements.warehouseFilter.value = ""; elements.locationTypeFilter.value = ""; currentPage = 1; searchLocator(); elements.searchInput.focus(); }
function parseNumber(value) { const normalized = String(value ?? "").replace(/,/g, "").replace(/[()]/g, match => match === "(" ? "-" : "").replace(/[^\d.+-]/g, "").trim(); const number = Number(normalized); return Number.isFinite(number) ? number : 0; }
function compareValues(a, b) { const left = String(a ?? "").trim(); const right = String(b ?? "").trim(); const leftNumber = parseNumber(left); const rightNumber = parseNumber(right); if (left && right && Number.isFinite(leftNumber) && Number.isFinite(rightNumber)) return leftNumber - rightNumber; return left.localeCompare(right, "vi", { numeric: true, sensitivity: "base" }); }
function setLoading(visible, title = "", detail = "") { elements.loadingBox.classList.toggle("hidden", !visible); elements.excelFileInput.disabled = visible; elements.markdownFileInput.disabled = visible; elements.btnLoadServer.disabled = visible; elements.btnDownloadMarkdown.disabled = visible || !generatedMarkdown; if (visible) updateLoading(title, detail); }
function updateLoading(title, detail) { elements.loadingTitle.textContent = title; elements.loadingDetail.textContent = detail; }
function handleError(error) { console.error(error); elements.statusBadge.textContent = "Nạp dữ liệu thất bại"; elements.statusBadge.classList.remove("ready"); window.alert(error?.message || "Đã xảy ra lỗi khi đọc dữ liệu."); }
function nextFrame() { return new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve, 0))); }
function debounce(callback, delay) { let timer; return (...args) => { clearTimeout(timer); timer = setTimeout(() => callback(...args), delay); }; }
function formatNumber(value) { return new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 2 }).format(value); }
