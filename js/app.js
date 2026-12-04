import { MarkdownLocatorReader } from "./markdown-locator-reader.js";
import { ExcelToMarkdown } from "./excel-to-markdown.js";

const LOCATOR_FILE_URL = "./data/stdlocatorreport-32.md";
const DISPLAY_COLUMNS = ["Whse", "Aisle", "Location", "Location Type", "Vendor Code", "Product Code", "Product Desc", "Lot No", "GRN Date", "Expiry Date", "Pallet ID", "Status Code", "Issue UOM", "Avail Qty", "Resv Qty", "Physical Quantity", "PO Number"];
const PAGE_SIZE_DEFAULT = 25;

let locatorRecords = [];
let filteredRecords = [];
let generatedMarkdown = "";
let generatedMarkdownFileName = "";
let currentPage = 1;
let sortColumn = "Location";
let sortDirection = "asc";

const byId = id => document.getElementById(id);
const elements = {
  excelFileInput: byId("excelFileInput"), markdownFileInput: byId("markdownFileInput"),
  btnLoadServer: byId("btnLoadServer"), btnDownloadMarkdown: byId("btnDownloadMarkdown"),
  loadingBox: byId("loadingBox"), loadingTitle: byId("loadingTitle"), loadingDetail: byId("loadingDetail"),
  statusBadge: byId("statusBadge"), summarySection: byId("summarySection"), searchSection: byId("searchSection"),
  totalRecords: byId("totalRecords"), totalLocations: byId("totalLocations"), totalPallets: byId("totalPallets"),
  totalAvailableQty: byId("totalAvailableQty"), searchField: byId("searchField"), searchInput: byId("searchInput"),
  warehouseFilter: byId("warehouseFilter"), locationTypeFilter: byId("locationTypeFilter"), pageSize: byId("pageSize"),
  btnSearch: byId("btnSearch"), btnClear: byId("btnClear"), btnExportCsv: byId("btnExportCsv"),
  btnPrevPage: byId("btnPrevPage"), btnNextPage: byId("btnNextPage"), pageInfo: byId("pageInfo"),
  resultInfo: byId("resultInfo"), resultTable: byId("resultTable"), emptyState: byId("emptyState")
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
    await finishImport(MarkdownLocatorReader.parse(generatedMarkdown), `${file.name} → Markdown → Locator`);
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
  if (!result.records?.length) throw new Error("Không tìm thấy bản ghi hàng hóa hợp lệ trong file.");
  locatorRecords = result.records;
  updateSummary();
  populateFilters();
  elements.summarySection.classList.remove("hidden");
  elements.searchSection.classList.remove("hidden");
  elements.statusBadge.textContent = `${formatNumber(locatorRecords.length)} bản ghi`;
  elements.statusBadge.title = sourceName;
  elements.statusBadge.classList.add("ready");
  elements.searchInput.value = "";
  elements.searchField.value = "all";
  elements.warehouseFilter.value = "";
  elements.locationTypeFilter.value = "";
  currentPage = 1;
  searchLocator();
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

function searchLocator() {
  const keyword = elements.searchInput.value.trim().toLocaleLowerCase("vi");
  const field = elements.searchField.value;
  const warehouse = elements.warehouseFilter.value;
  const locationType = elements.locationTypeFilter.value;
  filteredRecords = locatorRecords.filter(record => {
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
    ? `Đang hiển thị ${formatNumber(start + 1)}–${formatNumber(Math.min(start + pageSize, filteredRecords.length))} trong ${formatNumber(filteredRecords.length)} bản ghi${filteredRecords.length !== locatorRecords.length ? ` (tổng ${formatNumber(locatorRecords.length)})` : ""}.`
    : "Không tìm thấy kết quả phù hợp.";
  elements.pageInfo.textContent = filteredRecords.length ? `Trang ${formatNumber(currentPage)} / ${formatNumber(pageCount)}` : "Không có dữ liệu";
  elements.btnPrevPage.disabled = currentPage <= 1 || filteredRecords.length === 0;
  elements.btnNextPage.disabled = currentPage >= pageCount || filteredRecords.length === 0;
}

function renderResults(records) {
  const thead = elements.resultTable.querySelector("thead");
  const tbody = elements.resultTable.querySelector("tbody");
  thead.replaceChildren();
  tbody.replaceChildren();
  const headerRow = document.createElement("tr");
  for (const column of DISPLAY_COLUMNS) {
    const th = document.createElement("th");
    th.dataset.column = column;
    th.scope = "col";
    th.textContent = `${column}${sortColumn === column ? (sortDirection === "asc" ? " ↑" : " ↓") : ""}`;
    th.setAttribute("aria-sort", sortColumn === column ? (sortDirection === "asc" ? "ascending" : "descending") : "none");
    headerRow.appendChild(th);
  }
  thead.appendChild(headerRow);
  const fragment = document.createDocumentFragment();
  for (const record of records) {
    const row = document.createElement("tr");
    for (const column of DISPLAY_COLUMNS) {
      const cell = document.createElement("td");
      const value = String(record[column] ?? "");
      cell.textContent = value;
      cell.title = value;
      row.appendChild(cell);
    }
    fragment.appendChild(row);
  }
  tbody.appendChild(fragment);
}

function updateSummary() {
  const locations = new Set();
  const pallets = new Set();
  let available = 0;
  for (const record of locatorRecords) {
    if (record.Location?.trim()) locations.add(record.Location.trim());
    if (record["Pallet ID"]?.trim()) pallets.add(record["Pallet ID"].trim());
    available += parseNumber(record["Avail Qty"]);
  }
  elements.totalRecords.textContent = formatNumber(locatorRecords.length);
  elements.totalLocations.textContent = formatNumber(locations.size);
  elements.totalPallets.textContent = formatNumber(pallets.size);
  elements.totalAvailableQty.textContent = formatNumber(available);
}

function changePage(page) { currentPage = page; renderCurrentPage(); }
function exportCsv() {
  if (!filteredRecords.length) return;
  const csvEscape = value => `"${String(value ?? "").replace(/"/g, '""')}"`;
  const lines = [DISPLAY_COLUMNS.map(csvEscape).join(","), ...filteredRecords.map(record => DISPLAY_COLUMNS.map(column => csvEscape(record[column])).join(","))];
  const blob = new Blob(["\uFEFF", lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `warehouse-inventory-${new Date().toISOString().slice(0, 10)}.csv`;
  link.click();
  URL.revokeObjectURL(url);
}
function downloadGeneratedMarkdown() {
  try { ExcelToMarkdown.download(generatedMarkdown, generatedMarkdownFileName); }
  catch (error) { handleError(error); }
}
function resetGeneratedMarkdown() { generatedMarkdown = ""; generatedMarkdownFileName = ""; elements.btnDownloadMarkdown.disabled = true; }
function clearSearch() {
  elements.searchInput.value = "";
  elements.searchField.value = "all";
  elements.warehouseFilter.value = "";
  elements.locationTypeFilter.value = "";
  currentPage = 1;
  searchLocator();
  elements.searchInput.focus();
}
function parseNumber(value) {
  const normalized = String(value ?? "").replace(/,/g, "").trim();
  const number = Number(normalized);
  return Number.isFinite(number) ? number : 0;
}
function compareValues(a, b) {
  const left = String(a ?? "").trim();
  const right = String(b ?? "").trim();
  const leftNumber = Number(left.replace(/,/g, ""));
  const rightNumber = Number(right.replace(/,/g, ""));
  if (left && right && Number.isFinite(leftNumber) && Number.isFinite(rightNumber)) return leftNumber - rightNumber;
  return left.localeCompare(right, "vi", { numeric: true, sensitivity: "base" });
}
function setLoading(visible, title = "", detail = "") {
  elements.loadingBox.classList.toggle("hidden", !visible);
  elements.excelFileInput.disabled = visible;
  elements.markdownFileInput.disabled = visible;
  elements.btnLoadServer.disabled = visible;
  elements.btnDownloadMarkdown.disabled = visible || !generatedMarkdown;
  if (visible) updateLoading(title, detail);
}
function updateLoading(title, detail) { elements.loadingTitle.textContent = title; elements.loadingDetail.textContent = detail; }
function handleError(error) {
  console.error(error);
  elements.statusBadge.textContent = "Nạp dữ liệu thất bại";
  elements.statusBadge.classList.remove("ready");
  window.alert(error?.message || "Đã xảy ra lỗi khi đọc dữ liệu.");
}
function nextFrame() { return new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve, 0))); }
function debounce(callback, delay) {
  let timer;
  return (...args) => { clearTimeout(timer); timer = setTimeout(() => callback(...args), delay); };
}
function formatNumber(value) { return new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 2 }).format(value); }
