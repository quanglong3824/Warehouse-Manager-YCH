import { MarkdownLocatorReader } from "./markdown-locator-reader.js";
import { ExcelToMarkdown } from "./excel-to-markdown.js";
import { buildInventoryModel, parseNumber, compareValues } from "./inventory-model.js";

const LOCATOR_FILE_URL = "./data/stdlocatorreport-32.md";
const DISPLAY_COLUMNS = ["Location", "Whse", "Aisle", "Location Type", "Product Code", "Product Desc", "Lot No", "Status Code", "Life", "Physical Quantity", "Resv Qty", "Scan Pick", "Allocated", "Avail Qty", "Qc", "#PLT", "To Plt", "Lẻ", "Expiry Date", "Remaining", "% Shelf life", "Pallet ID", "PO Number", "Owner Code", "Vendor Code"];
const LOCATION_COLUMNS = ["Location", "Whse", "Product Code", "Product Desc", "Lot No", "Status Code", "#PLT", "Allocated", "Soft Allocated Pallets", "Scan Pick", "Resv Qty", "Avail Qty", "Physical Quantity", "Pallet Status", "Hạ bù", "Location Lines", "Location Type", "Owner Code", "Vendor Code", "Lẻ", "Expiry Date", "Pallet ID"];
const COLUMN_LABELS = { "#PLT": "Pallet tồn", "Allocated": "Allocated (SL)", "Soft Allocated Pallets": "PLT đặt trước (quy đổi)", "Scan Pick": "Scan pick (SL)", "Resv Qty": "Reserved (SL)", "Pallet Status": "Trạng thái line", "Location Lines": "Dòng nguồn" };
const NUMERIC_COLUMNS = new Set(["#PLT", "Physical Quantity", "Resv Qty", "Scan Pick", "Allocated", "Soft Allocated Pallets", "Avail Qty", "Qc", "Lẻ", "To Plt"]);
const PAGE_SIZE_DEFAULT = 25;
const aliases = {
  "Whse": ["whse", "warehouse", "wh", "warehouse code"],
  "Aisle": ["aisle"],
  "Location": ["location", "loc", "locator", "locatin"],
  "Location Type": ["location type", "sloc", "storage location type"],
  "Vendor Code": ["vendor code", "vendor"],
  "Owner Code": ["owner code", "owner"],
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
  "Soft Allocated Qty": ["soft allocated qty", "soft allocation qty", "soft allocated"],
  "Qc": ["qc", "quality control", "qc qty"],
  "#PLT": ["#plt", "plt", "pallets", "pallet count", "no of pallets"],
  "To Plt": ["to plt", "to pallet", "pallet qty"],
  "Lẻ": ["lẻ", "le", "loose", "loose qty", "loose quantity"],
  "Life": ["life", "shelf life"],
  "Remaining": ["remaining", "days remaining", "remaining days"],
  "% Shelf life": ["% shelf life", "shelf life %", "remaining shelf life"]
};

let locatorRecords = [];
let locationRows = [];
let importOptions = { hasAllocationReport: false, hasScanReport: false };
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
  totalAllocated: byId("totalAllocated"), totalScanned: byId("totalScanned"), totalTopUp: byId("totalTopUp"), totalAllocatedPallets: byId("totalAllocatedPallets"), searchField: byId("searchField"), searchInput: byId("searchInput"),
  importReport: byId("importReport"), importSheetList: byId("importSheetList"), importNotes: byId("importNotes"), allocationFilter: byId("allocationFilter"),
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
elements.allocationFilter.addEventListener("change", searchLocator);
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
    await finishImport(converted, file.name);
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
  const records = result.records.map(normalizeRecord).filter(record => record.Location || record["Product Code"] || record["Pallet ID"]);
  const inventory = records.filter(record => !record["Report Type"] || record["Report Type"] === "inventory");
  const operations = records.filter(record => record["Report Type"] === "allocation");
  if (!inventory.length) throw new Error("Không tìm thấy bản ghi tồn kho hợp lệ. Cần sheet tồn kho có Whse/Warehouse, Location và Product Code/Pro Code.");
  const sheets = result.importInfo?.sheets || [];
  const options = {
    hasAllocationReport: sheets.some(sheet => sheet.type === "allocation" && ["loaded", "empty"].includes(sheet.status)) || operations.some(record => record["Report Type"] === "allocation"),
    hasScanReport: false
  };
  const model = buildInventoryModel(inventory, operations, options);
  locatorRecords = inventory;
  locationRows = model.rows;
  importOptions = options;
  renderImportReport(sheets, sourceName, model.unmatchedOperations);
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
  elements.allocationFilter.value = "";
  elements.allocationFilter.disabled = currentView !== "location";
  updateGroupingHint();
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

function renderImportReport(sheets, sourceName, unmatchedOperations) {
  elements.importSheetList.replaceChildren();
  const names = { inventory: "Tồn kho", allocation: "Allocated", staging: "Pallet Staging", unknown: "Khác" };
  for (const sheet of sheets.length ? sheets : [{ name: sourceName, type: "inventory", rowCount: locatorRecords.length, status: "loaded" }]) {
    const item = document.createElement("li");
    const title = document.createElement("strong");
    const detail = document.createElement("span");
    title.textContent = sheet.name;
    detail.textContent = `${names[sheet.type] || "Khác"} · ${sheet.status === "empty" ? "Không có dữ liệu" : sheet.status === "unsupported" ? "Chưa đọc được cấu trúc" : `${formatNumber(sheet.rowCount)} dòng`}`;
    item.append(title, detail);
    elements.importSheetList.appendChild(item);
  }
  const notes = [];
  if (importOptions.hasAllocationReport) notes.push("Allocated lấy từ sheet Soft Allocation và chỉ ghép một lần vào từng line. PLT đặt trước là số quy đổi theo lượng hàng/pallet đồng nhất của line; báo cáo chưa chỉ định Pallet ID được đặt trước.");
  if (!locationRows.some(row => row._hasScanColumn)) notes.push("Chưa có dữ liệu scan pick xác nhận.");
  if (sheets.some(sheet => sheet.type === "staging")) notes.push("Sheet Pallet Staging được nhận diện riêng, chưa dùng để suy ra số lượng đã pick.");
  if (unmatchedOperations.length) notes.push(`${formatNumber(unmatchedOperations.length)} dòng nghiệp vụ chưa ghép được duy nhất vào tồn kho; số liệu trên bảng chỉ gồm phần đã ghép. Kiểm tra kho, location, SKU, lot, trạng thái, owner và vendor.`);
  elements.importNotes.textContent = notes.join(" ");
  elements.importNotes.classList.toggle("import-warning", unmatchedOperations.length > 0);
  elements.importReport.classList.remove("hidden");
}

function searchLocator() {
  const keyword = elements.searchInput.value.trim().toLocaleLowerCase("vi");
  const field = elements.searchField.value;
  const warehouse = elements.warehouseFilter.value;
  const locationType = elements.locationTypeFilter.value;
  const base = currentView === "location" ? locationRows : locatorRecords;
  displayRecords = base;
  filteredRecords = base.filter(record => {
    if (warehouse && String(record.Whse ?? "") !== warehouse) return false;
    if (locationType && String(record["Location Type"] ?? "") !== locationType) return false;
    if (currentView === "location") {
      if (elements.allocationFilter.value === "allocated" && !(record._hasAllocationColumn && parseNumber(record.Allocated) > 0)) return false;
      if (elements.allocationFilter.value === "unallocated" && !(record._hasAllocationColumn && parseNumber(record.Allocated) === 0)) return false;
      if (elements.allocationFilter.value === "unknown" && record._hasAllocationColumn) return false;
    }
    if (!keyword) return true;
    const values = field === "all" ? getDisplayColumns().map(column => valueFor(record, column)) : [record[field] ?? ""];
    return values.some(value => String(value).toLocaleLowerCase("vi").includes(keyword));
  });
  currentPage = 1;
  renderCurrentPage();
}

function renderCurrentPage() {
  const pageSize = Number(elements.pageSize.value) || PAGE_SIZE_DEFAULT;
  const pageCount = Math.max(1, Math.ceil(filteredRecords.length / pageSize));
  currentPage = Math.min(Math.max(currentPage, 1), pageCount);
  const sorted = sortedRecords();
  const start = (currentPage - 1) * pageSize;
  const pageRecords = sorted.slice(start, start + pageSize);
  renderResults(pageRecords);
  elements.emptyState.classList.toggle("hidden", filteredRecords.length > 0);
  elements.resultTable.classList.toggle("hidden", filteredRecords.length === 0);
  elements.resultInfo.textContent = filteredRecords.length
    ? `Đang hiển thị ${formatNumber(start + 1)}–${formatNumber(Math.min(start + pageSize, filteredRecords.length))} / ${formatNumber(filteredRecords.length)} ${currentView === "location" ? "line tồn kho" : "dòng chi tiết"}${filteredRecords.length !== displayRecords.length ? ` (tổng ${formatNumber(displayRecords.length)})` : ""}.`
    : "Không tìm thấy kết quả phù hợp.";
  elements.pageInfo.textContent = filteredRecords.length ? `Trang ${formatNumber(currentPage)} / ${formatNumber(pageCount)}` : "Không có dữ liệu";
  elements.btnPrevPage.disabled = currentPage <= 1 || filteredRecords.length === 0;
  elements.btnNextPage.disabled = currentPage >= pageCount || filteredRecords.length === 0;
}

function renderResults(records) {
  const thead = elements.resultTable.querySelector("thead");
  const tbody = elements.resultTable.querySelector("tbody");
  thead.replaceChildren(); tbody.replaceChildren();
  const columns = getDisplayColumns();
  const headerRow = document.createElement("tr");
  for (const column of columns) {
    const th = document.createElement("th"); th.dataset.column = column; th.scope = "col";
    th.textContent = `${COLUMN_LABELS[column] || column}${sortColumn === column ? (sortDirection === "asc" ? " ↑" : " ↓") : ""}`;
    if (column === "Soft Allocated Pallets") th.title = "Quy đổi Allocated / lượng hàng mỗi pallet khi các pallet của line có số lượng đồng nhất; không chỉ định Pallet ID.";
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
        cell.append(...lineStatuses(record).map(status => makeBadge(status.text, status.type)));
      } else if (column === "Hạ bù") {
        cell.append(makeBadge(topUpText(record), record._topUp ? "topup" : "unknown"));
      } else {
        const value = valueFor(record, column);
        const text = NUMERIC_COLUMNS.has(column) && value !== "Theo line" ? formatMetric(value) : String(value ?? "");
        cell.textContent = text; cell.title = text;
        if (column === "Allocated" && value === "Theo line") cell.title = "Sheet Allocated không chỉ định Pallet ID. Xem số lượng ở chế độ Gom theo location.";
      }
      row.appendChild(cell);
    }
    fragment.appendChild(row);
  }
  tbody.appendChild(fragment);
}

function getDisplayColumns() { return currentView === "location" ? LOCATION_COLUMNS : DISPLAY_COLUMNS; }
function sortedRecords() { return [...filteredRecords].sort((a, b) => compareValues(valueFor(a, sortColumn), valueFor(b, sortColumn)) * (sortDirection === "asc" ? 1 : -1)); }
function lineStatuses(record) {
  const statuses = [];
  if (record._hasAllocationColumn && parseNumber(record.Allocated) > 0) statuses.push({ text: "Đã đặt trước", type: "allocated" });
  if (record._hasScanColumn && parseNumber(record["Scan Pick"]) > 0) statuses.push({ text: "Có scan pick", type: "picked" });
  if (!record._hasAllocationColumn) statuses.push({ text: "Chưa có dữ liệu allocated", type: "unknown" });
  if (!record._hasScanColumn) statuses.push({ text: "Chưa có dữ liệu pick", type: "unknown" });
  if (!statuses.length) statuses.push({ text: parseNumber(record["Avail Qty"]) > 0 ? "Có tồn khả dụng" : "Hết khả dụng", type: parseNumber(record["Avail Qty"]) > 0 ? "available" : "empty" });
  return statuses;
}
function topUpText(record) {
  if (record._topUp) return `Có thể hạ bù · ${formatNumber(record["Lẻ"])}`;
  if (!record._hasLooseColumn) return "Thiếu cột Lẻ";
  if (!record._hasAllocationColumn || !record._hasScanColumn) return "Thiếu dữ liệu allocated/pick";
  if (parseNumber(record.Allocated) > 0 || parseNumber(record["Scan Pick"]) > 0 || parseNumber(record["Resv Qty"]) > 0) return "Đang giữ hàng · không hạ bù";
  return parseNumber(record["Avail Qty"]) <= 0 ? "Hết khả dụng" : "Không có hàng lẻ";
}
function valueFor(record, column) {
  if (column === "Location Lines") return record._rowCount;
  if (column === "Pallet Status") return lineStatuses(record).map(status => status.text).join("; ");
  if (column === "Hạ bù") return topUpText(record);
  if (column === "Allocated" && currentView === "details" && importOptions.hasAllocationReport) return "Theo line";
  return record[column] ?? "";
}
function makeBadge(text, type) { const badge = document.createElement("span"); badge.className = `state-badge state-${type}`; badge.textContent = text; return badge; }
function formatMetric(value) { return value === "" || value === null || value === undefined ? "—" : formatNumber(parseNumber(value)); }
function updateSummary() {
  const locations = new Set(); const pallets = new Set();
  let available = 0;
  for (const record of locatorRecords) {
    if (record.Location?.trim()) locations.add(`${record.Whse}|${record.Location.trim()}`);
    if (record["Pallet ID"]?.trim()) pallets.add(`${record.Whse}|${record["Pallet ID"].trim()}`);
    available += parseNumber(record["Avail Qty"]);
  }
  const hasAllocated = locationRows.some(row => row._hasAllocationColumn);
  const hasScanned = locationRows.some(row => row._hasScanColumn);
  const allocated = locationRows.reduce((total, row) => total + parseNumber(row.Allocated), 0);
  const scanned = locationRows.reduce((total, row) => total + parseNumber(row["Scan Pick"]), 0);
  const allocatedLines = locationRows.filter(row => parseNumber(row.Allocated) > 0);
  const hasPalletEstimate = hasAllocated && allocatedLines.every(row => row["Soft Allocated Pallets"] !== "" && row["Soft Allocated Pallets"] !== undefined);
  const equivalentPallets = allocatedLines.reduce((total, row) => total + parseNumber(row["Soft Allocated Pallets"]), 0);
  elements.totalRecords.textContent = formatNumber(locatorRecords.length);
  elements.totalLocations.textContent = formatNumber(locations.size);
  elements.totalPallets.textContent = formatNumber(pallets.size || locationRows.reduce((total, row) => total + parseNumber(row["#PLT"]), 0));
  elements.totalAvailableQty.textContent = formatNumber(available);
  setMetric(elements.totalAllocated, hasAllocated ? allocated : null);
  setMetric(elements.totalScanned, hasScanned ? scanned : null);
  setMetric(elements.totalAllocatedPallets, hasPalletEstimate ? equivalentPallets : null, "Chưa xác định");
  const hasTopUpData = locationRows.some(row => row._hasLooseColumn && row._hasAllocationColumn && row._hasScanColumn);
  setMetric(elements.totalTopUp, hasTopUpData ? locationRows.filter(row => row._topUp).length : null, "Chưa đủ dữ liệu");
  const unknownAllocationLines = locationRows.filter(row => !row._hasAllocationColumn).length;
  byId("allocatedSummaryNote").textContent = hasAllocated ? `${formatNumber(allocatedLines.length)} line có đặt trước${unknownAllocationLines ? ` · ${formatNumber(unknownAllocationLines)} line chưa rõ` : ""}` : "cần báo cáo Allocated";
  byId("scannedSummaryNote").textContent = hasScanned ? "tổng theo cột Scan Pick có dữ liệu" : "chưa có nguồn xác nhận pick";
}
function setMetric(element, value, emptyLabel = "Chưa có dữ liệu") { element.textContent = value === null ? emptyLabel : formatNumber(value); element.classList.toggle("metric-unknown", value === null); }
function updateGroupingHint() {
  elements.groupingHint.textContent = currentView === "location"
    ? `Mỗi line gồm kho + location + SKU + lot + trạng thái + owner + vendor.${importOptions.hasAllocationReport ? " Allocated ghép từ sheet 2; PLT đặt trước là số quy đổi." : " Allocated/pick chỉ hiện khi báo cáo có dữ liệu."}`
    : "Chi tiết từng dòng tồn kho gốc. Allocated ở cấp line; báo cáo chưa cho biết Pallet ID nào được đặt trước.";
}
function setView(view) {
  currentView = view;
  elements.viewLocation.classList.toggle("active", view === "location");
  elements.viewDetails.classList.toggle("active", view === "details");
  elements.viewLocation.setAttribute("aria-pressed", String(view === "location"));
  elements.viewDetails.setAttribute("aria-pressed", String(view === "details"));
  updateGroupingHint();
  elements.allocationFilter.disabled = view !== "location";
  sortColumn = "Location"; sortDirection = "asc"; searchLocator();
}
function changePage(page) { currentPage = page; renderCurrentPage(); }
function exportCsv() {
  if (!filteredRecords.length) return;
  const columns = getDisplayColumns();
  const csvEscape = value => `"${String(value ?? "").replace(/"/g, '""')}"`;
  const lines = [columns.map(column => csvEscape(COLUMN_LABELS[column] || column)).join(","), ...sortedRecords().map(record => columns.map(column => csvEscape(valueFor(record, column))).join(","))];
  const blob = new Blob(["\uFEFF", lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob); const link = document.createElement("a");
  link.href = url; link.download = `warehouse-${currentView}-${new Date().toISOString().slice(0, 10)}.csv`; link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
function downloadGeneratedMarkdown() { try { ExcelToMarkdown.download(generatedMarkdown, generatedMarkdownFileName); } catch (error) { handleError(error); } }
function resetGeneratedMarkdown() { generatedMarkdown = ""; generatedMarkdownFileName = ""; elements.btnDownloadMarkdown.disabled = true; }
function clearSearch() { elements.searchInput.value = ""; elements.searchField.value = "all"; elements.warehouseFilter.value = ""; elements.locationTypeFilter.value = ""; elements.allocationFilter.value = ""; currentPage = 1; searchLocator(); elements.searchInput.focus(); }
function setLoading(visible, title = "", detail = "") { elements.loadingBox.classList.toggle("hidden", !visible); elements.excelFileInput.disabled = visible; elements.markdownFileInput.disabled = visible; elements.btnLoadServer.disabled = visible; elements.btnDownloadMarkdown.disabled = visible || !generatedMarkdown; if (visible) updateLoading(title, detail); }
function updateLoading(title, detail) { elements.loadingTitle.textContent = title; elements.loadingDetail.textContent = detail; }
function handleError(error) { console.error(error); elements.statusBadge.textContent = "Nạp dữ liệu thất bại"; elements.statusBadge.classList.remove("ready"); window.alert(error?.message || "Đã xảy ra lỗi khi đọc dữ liệu."); }
function nextFrame() { return new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve, 0))); }
function debounce(callback, delay) { let timer; return (...args) => { clearTimeout(timer); timer = setTimeout(() => callback(...args), delay); }; }
function formatNumber(value) { return new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 2 }).format(value); }
