import {
    MarkdownLocatorReader
} from "./markdown-locator-reader.js";

import {
    ExcelToMarkdown
} from "./excel-to-markdown.js";

const LOCATOR_FILE_URL =
    "./data/stdlocatorreport-32.md";

const MAX_DISPLAY_ROWS = 100;

const DISPLAY_COLUMNS = [
    "Whse",
    "Aisle",
    "Location",
    "Location Type",
    "Vendor Code",
    "Product Code",
    "Product Desc",
    "Lot No",
    "GRN Date",
    "Expiry Date",
    "Pallet ID",
    "Status Code",
    "Issue UOM",
    "Avail Qty",
    "Resv Qty",
    "Physical Quantity",
    "PO Number"
];

let locatorRecords = [];
let searchableIndex = [];

let generatedMarkdown = "";
let generatedMarkdownFileName = "";

const elements = {
    excelFileInput:
        document.getElementById("excelFileInput"),

    markdownFileInput:
        document.getElementById("markdownFileInput"),

    btnLoadServer:
        document.getElementById("btnLoadServer"),

    btnDownloadMarkdown:
        document.getElementById(
            "btnDownloadMarkdown"
        ),

    loadingBox:
        document.getElementById("loadingBox"),

    loadingTitle:
        document.getElementById("loadingTitle"),

    loadingDetail:
        document.getElementById("loadingDetail"),

    statusBadge:
        document.getElementById("statusBadge"),

    summarySection:
        document.getElementById("summarySection"),

    searchSection:
        document.getElementById("searchSection"),

    resultSection:
        document.getElementById("resultSection"),

    totalRecords:
        document.getElementById("totalRecords"),

    totalLocations:
        document.getElementById("totalLocations"),

    totalPallets:
        document.getElementById("totalPallets"),

    totalAvailableQty:
        document.getElementById(
            "totalAvailableQty"
        ),

    searchField:
        document.getElementById("searchField"),

    searchInput:
        document.getElementById("searchInput"),

    btnSearch:
        document.getElementById("btnSearch"),

    btnClear:
        document.getElementById("btnClear"),

    resultInfo:
        document.getElementById("resultInfo"),

    resultTable:
        document.getElementById("resultTable")
};

elements.excelFileInput.addEventListener(
    "change",
    importExcelFile
);

elements.markdownFileInput.addEventListener(
    "change",
    importMarkdownFile
);

elements.btnLoadServer.addEventListener(
    "click",
    loadMarkdownFromServer
);

elements.btnDownloadMarkdown.addEventListener(
    "click",
    downloadGeneratedMarkdown
);

elements.btnSearch.addEventListener(
    "click",
    searchLocator
);

elements.btnClear.addEventListener(
    "click",
    clearSearch
);

elements.searchInput.addEventListener(
    "keydown",
    event => {
        if (event.key === "Enter") {
            searchLocator();
        }
    }
);

elements.searchField.addEventListener(
    "change",
    () => {
        if (elements.searchInput.value.trim()) {
            searchLocator();
        }
    }
);

async function importExcelFile(event) {
    const file = event.target.files[0];

    if (!file) {
        return;
    }

    try {
        resetGeneratedMarkdown();

        setLoading(
            true,
            "Đang xử lý Excel...",
            file.name
        );

        await nextFrame();

        /*
         * Bước 1: Excel thành Markdown trong RAM.
         */
        const converted =
            await ExcelToMarkdown.convertFile(
                file,
                {
                    onProgress: message => {
                        elements.loadingDetail.textContent =
                            message;
                    }
                }
            );

        generatedMarkdown =
            converted.markdown;

        generatedMarkdownFileName =
            file.name;

        elements.btnDownloadMarkdown.disabled =
            false;

        updateLoading(
            "Đang import Markdown...",
            `${formatNumber(converted.rowCount)} records, ` +
            `${formatNumber(converted.columnCount)} columns`
        );

        await nextFrame();

        /*
         * Bước 2: Markdown chạy qua parser Locator cũ.
         */
        const parsed =
            MarkdownLocatorReader.parse(
                generatedMarkdown
            );

        await finishImport(
            parsed,
            `${file.name} → Markdown → Locator`
        );
    } catch (error) {
        handleError(error);
    } finally {
        setLoading(false);
        event.target.value = "";
    }
}

async function importMarkdownFile(event) {
    const file = event.target.files[0];

    if (!file) {
        return;
    }

    try {
        resetGeneratedMarkdown();

        setLoading(
            true,
            "Đang đọc Markdown...",
            file.name
        );

        await nextFrame();

        const result =
            await MarkdownLocatorReader.readFromFile(
                file
            );

        await finishImport(
            result,
            file.name
        );
    } catch (error) {
        handleError(error);
    } finally {
        setLoading(false);
        event.target.value = "";
    }
}

async function loadMarkdownFromServer() {
    try {
        resetGeneratedMarkdown();

        setLoading(
            true,
            "Đang tải Locator...",
            LOCATOR_FILE_URL
        );

        await nextFrame();

        const result =
            await MarkdownLocatorReader.readFromUrl(
                LOCATOR_FILE_URL
            );

        await finishImport(
            result,
            LOCATOR_FILE_URL
        );
    } catch (error) {
        handleError(error);
    } finally {
        setLoading(false);
    }
}

async function finishImport(result, sourceName) {
    locatorRecords = result.records;

    updateLoading(
        "Đang tạo search index...",
        `${formatNumber(locatorRecords.length)} records`
    );

    await nextFrame();

    buildSearchIndex();
    updateSummary();
    clearSearch();

    elements.summarySection.classList.remove(
        "hidden"
    );

    elements.searchSection.classList.remove(
        "hidden"
    );

    elements.statusBadge.textContent =
        `${formatNumber(locatorRecords.length)} records`;

    elements.statusBadge.title = sourceName;
    elements.statusBadge.classList.add("ready");

    elements.searchInput.focus();
}

function buildSearchIndex() {
    searchableIndex =
        locatorRecords.map(record => {
            const allText = DISPLAY_COLUMNS
                .map(column =>
                    record[column] ?? ""
                )
                .join(" ")
                .toLocaleLowerCase("vi");

            return {
                record,
                allText
            };
        });
}

function searchLocator() {
    const keyword = elements.searchInput.value
        .trim()
        .toLocaleLowerCase("vi");

    const field = elements.searchField.value;

    if (!keyword) {
        elements.resultInfo.textContent =
            "Nhập từ khóa để tìm kiếm.";

        elements.resultSection.classList.add(
            "hidden"
        );

        clearTable();
        return;
    }

    const results = [];
    let totalMatches = 0;

    for (const item of searchableIndex) {
        const matched = field === "all"
            ? item.allText.includes(keyword)
            : String(item.record[field] ?? "")
                .toLocaleLowerCase("vi")
                .includes(keyword);

        if (!matched) {
            continue;
        }

        totalMatches++;

        if (results.length < MAX_DISPLAY_ROWS) {
            results.push(item.record);
        }
    }

    renderResults(results);

    if (totalMatches === 0) {
        elements.resultInfo.textContent =
            "Không tìm thấy kết quả.";

        elements.resultSection.classList.add(
            "hidden"
        );

        return;
    }

    elements.resultSection.classList.remove(
        "hidden"
    );

    if (totalMatches > MAX_DISPLAY_ROWS) {
        elements.resultInfo.textContent =
            `Tìm thấy ${formatNumber(totalMatches)} records. ` +
            `Hiển thị ${MAX_DISPLAY_ROWS} records đầu tiên.`;
    } else {
        elements.resultInfo.textContent =
            `Tìm thấy ${formatNumber(totalMatches)} records.`;
    }
}

function renderResults(records) {
    const thead =
        elements.resultTable.querySelector("thead");

    const tbody =
        elements.resultTable.querySelector("tbody");

    thead.replaceChildren();
    tbody.replaceChildren();

    if (!records.length) {
        return;
    }

    const headerRow =
        document.createElement("tr");

    for (const column of DISPLAY_COLUMNS) {
        const th =
            document.createElement("th");

        th.textContent = column;

        headerRow.appendChild(th);
    }

    thead.appendChild(headerRow);

    const fragment =
        document.createDocumentFragment();

    for (const record of records) {
        const row =
            document.createElement("tr");

        for (const column of DISPLAY_COLUMNS) {
            const cell =
                document.createElement("td");

            const value =
                String(record[column] ?? "");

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

    let totalAvailableQty = 0;

    for (const record of locatorRecords) {
        const location =
            record.Location?.trim();

        const palletId =
            record["Pallet ID"]?.trim();

        if (location) {
            locations.add(location);
        }

        if (palletId) {
            pallets.add(palletId);
        }

        totalAvailableQty += parseNumber(
            record["Avail Qty"]
        );
    }

    elements.totalRecords.textContent =
        formatNumber(locatorRecords.length);

    elements.totalLocations.textContent =
        formatNumber(locations.size);

    elements.totalPallets.textContent =
        formatNumber(pallets.size);

    elements.totalAvailableQty.textContent =
        formatNumber(totalAvailableQty);
}

function downloadGeneratedMarkdown() {
    try {
        ExcelToMarkdown.download(
            generatedMarkdown,
            generatedMarkdownFileName
        );
    } catch (error) {
        handleError(error);
    }
}

function resetGeneratedMarkdown() {
    generatedMarkdown = "";
    generatedMarkdownFileName = "";

    elements.btnDownloadMarkdown.disabled =
        true;
}

function clearSearch() {
    elements.searchInput.value = "";
    elements.resultInfo.textContent = "";

    clearTable();

    elements.resultSection.classList.add(
        "hidden"
    );
}

function clearTable() {
    elements.resultTable
        .querySelector("thead")
        .replaceChildren();

    elements.resultTable
        .querySelector("tbody")
        .replaceChildren();
}

function parseNumber(value) {
    const normalized = String(value ?? "")
        .replace(/,/g, "")
        .trim();

    const number = Number(normalized);

    return Number.isFinite(number)
        ? number
        : 0;
}

function setLoading(
    visible,
    title = "",
    detail = ""
) {
    elements.loadingBox.classList.toggle(
        "hidden",
        !visible
    );

    elements.excelFileInput.disabled =
        visible;

    elements.markdownFileInput.disabled =
        visible;

    elements.btnLoadServer.disabled =
        visible;

    if (visible) {
        updateLoading(title, detail);
    }
}

function updateLoading(title, detail) {
    elements.loadingTitle.textContent =
        title;

    elements.loadingDetail.textContent =
        detail;
}

function handleError(error) {
    console.error(error);

    elements.statusBadge.textContent =
        "Import thất bại";

    elements.statusBadge.classList.remove(
        "ready"
    );

    alert(error.message);
}

function nextFrame() {
    return new Promise(resolve => {
        requestAnimationFrame(() => {
            setTimeout(resolve, 0);
        });
    });
}

function formatNumber(value) {
    return new Intl.NumberFormat(
        "vi-VN"
    ).format(value);
}