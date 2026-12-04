import {
    MarkdownLocatorReader
} from "./markdown-locator-reader.js";

/*
 * Đường dẫn tương đối tính từ index.html.
 * Nếu file nằm trong thư mục data thì giữ nguyên dòng này.
 */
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

const elements = {
    btnLoadServer: document.getElementById("btnLoadServer"),
    fileInput: document.getElementById("fileInput"),

    loadingBox: document.getElementById("loadingBox"),
    loadingTitle: document.getElementById("loadingTitle"),
    loadingDetail: document.getElementById("loadingDetail"),

    statusBadge: document.getElementById("statusBadge"),

    summarySection: document.getElementById("summarySection"),
    searchSection: document.getElementById("searchSection"),
    resultSection: document.getElementById("resultSection"),

    totalRecords: document.getElementById("totalRecords"),
    totalLocations: document.getElementById("totalLocations"),
    totalPallets: document.getElementById("totalPallets"),
    totalAvailableQty:
        document.getElementById("totalAvailableQty"),

    searchField: document.getElementById("searchField"),
    searchInput: document.getElementById("searchInput"),
    btnSearch: document.getElementById("btnSearch"),
    btnClear: document.getElementById("btnClear"),

    resultInfo: document.getElementById("resultInfo"),
    resultTable: document.getElementById("resultTable")
};

elements.btnLoadServer.addEventListener(
    "click",
    loadLocatorFromServer
);

elements.fileInput.addEventListener(
    "change",
    loadLocatorFromLocalFile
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

async function loadLocatorFromServer() {
    await executeLoad(async () => {
        return MarkdownLocatorReader.readFromUrl(
            LOCATOR_FILE_URL
        );
    });
}

async function loadLocatorFromLocalFile(event) {
    const file = event.target.files[0];

    if (!file) {
        return;
    }

    await executeLoad(async () => {
        return MarkdownLocatorReader.readFromFile(file);
    });

    event.target.value = "";
}

async function executeLoad(loader) {
    try {
        setLoading(
            true,
            "Đang đọc Locator...",
            "File lớn nên có thể mất vài giây."
        );

        /*
         * Nhường browser một frame để loading UI kịp hiển thị.
         */
        await waitForNextFrame();

        const result = await loader();

        locatorRecords = result.records;

        setLoading(
            true,
            "Đang tạo search index...",
            `${formatNumber(locatorRecords.length)} records`
        );

        await waitForNextFrame();

        buildSearchIndex();
        updateSummary();
        clearTable();

        elements.summarySection.classList.remove("hidden");
        elements.searchSection.classList.remove("hidden");
        elements.resultSection.classList.add("hidden");

        elements.statusBadge.textContent =
            `${formatNumber(locatorRecords.length)} records`;

        elements.statusBadge.classList.add("ready");

        elements.searchInput.focus();
    } catch (error) {
        console.error(error);

        elements.statusBadge.textContent = "Load thất bại";
        elements.statusBadge.classList.remove("ready");

        alert(error.message);
    } finally {
        setLoading(false);
    }
}

function buildSearchIndex() {
    searchableIndex = locatorRecords.map(record => {
        const allText = DISPLAY_COLUMNS
            .map(column => record[column] ?? "")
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

        elements.resultSection.classList.add("hidden");
        clearTable();

        return;
    }

    const results = [];
    let totalMatches = 0;

    for (const indexedItem of searchableIndex) {
        const matched = field === "all"
            ? indexedItem.allText.includes(keyword)
            : String(indexedItem.record[field] ?? "")
                .toLocaleLowerCase("vi")
                .includes(keyword);

        if (!matched) {
            continue;
        }

        totalMatches++;

        /*
         * Chỉ giữ tối đa 100 dòng để render.
         * Vẫn đếm tổng số kết quả.
         */
        if (results.length < MAX_DISPLAY_ROWS) {
            results.push(indexedItem.record);
        }
    }

    renderResults(results);

    if (totalMatches === 0) {
        elements.resultInfo.textContent =
            "Không tìm thấy kết quả.";

        elements.resultSection.classList.add("hidden");
        return;
    }

    elements.resultSection.classList.remove("hidden");

    if (totalMatches > MAX_DISPLAY_ROWS) {
        elements.resultInfo.textContent =
            `Tìm thấy ${formatNumber(totalMatches)} records. ` +
            `Đang hiển thị ${MAX_DISPLAY_ROWS} records đầu tiên.`;
    } else {
        elements.resultInfo.textContent =
            `Tìm thấy ${formatNumber(totalMatches)} records.`;
    }
}

function renderResults(records) {
    const thead = elements.resultTable.querySelector("thead");
    const tbody = elements.resultTable.querySelector("tbody");

    thead.replaceChildren();
    tbody.replaceChildren();

    if (records.length === 0) {
        return;
    }

    const headerRow = document.createElement("tr");

    for (const column of DISPLAY_COLUMNS) {
        const th = document.createElement("th");

        th.textContent = column;
        headerRow.appendChild(th);
    }

    thead.appendChild(headerRow);

    const fragment = document.createDocumentFragment();

    for (const record of records) {
        const row = document.createElement("tr");

        for (const column of DISPLAY_COLUMNS) {
            const cell = document.createElement("td");
            const value = record[column] ?? "";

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
        const location = record.Location?.trim();
        const palletId = record["Pallet ID"]?.trim();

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

function parseNumber(value) {
    if (value === null || value === undefined) {
        return 0;
    }

    const normalized = String(value)
        .replace(/,/g, "")
        .trim();

    const number = Number(normalized);

    return Number.isFinite(number)
        ? number
        : 0;
}

function clearSearch() {
    elements.searchInput.value = "";
    elements.resultInfo.textContent = "";

    clearTable();
    elements.resultSection.classList.add("hidden");

    elements.searchInput.focus();
}

function clearTable() {
    elements.resultTable
        .querySelector("thead")
        .replaceChildren();

    elements.resultTable
        .querySelector("tbody")
        .replaceChildren();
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

    elements.btnLoadServer.disabled = visible;
    elements.fileInput.disabled = visible;

    if (visible) {
        elements.loadingTitle.textContent = title;
        elements.loadingDetail.textContent = detail;
    }
}

function waitForNextFrame() {
    return new Promise(resolve => {
        requestAnimationFrame(() => {
            setTimeout(resolve, 0);
        });
    });
}

function formatNumber(value) {
    return new Intl.NumberFormat("vi-VN").format(value);
}