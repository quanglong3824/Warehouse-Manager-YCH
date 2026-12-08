import { getByHeader, isWarehouseDataRecord, makeUniqueHeaders, parseHeader } from "./header-utils.js";

export class ExcelToMarkdown {
    static HEADER_MARKERS = ["Whse", "Location", "Product Code"];

    static async convertFile(file, options = {}) {
        const { onProgress = () => {} } = options;
        const sheetJs = this.ensureSheetJsLoaded();
        onProgress("Đang đọc file Excel...");
        const arrayBuffer = await file.arrayBuffer();
        const workbook = sheetJs.read(arrayBuffer, { type: "array", dense: true, cellDates: false, cellFormula: false, cellHTML: false, cellStyles: false });
        if (!workbook.SheetNames.length) throw new Error("File Excel không có sheet.");
        return this.convertWorkbook(workbook, { sheetJs, onProgress });
    }

    static convertWorkbook(workbook, { sheetJs = this.ensureSheetJsLoaded(), onProgress = () => {} } = {}) {
        const records = [];
        const headers = new Set();
        const sheets = [];
        for (const name of workbook.SheetNames) {
            onProgress(`Đang đọc sheet: ${name}`);
            const worksheet = workbook.Sheets[name];
            this.repairWorksheetRange(worksheet, sheetJs);
            const rawRows = sheetJs.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: false, blankrows: false });
            const headerIndex = this.findHeaderIndex(rawRows);
            const sheetHeaders = headerIndex >= 0 ? makeUniqueHeaders(this.normalizeRow(rawRows[headerIndex])) : [];
            const type = this.detectReportType(name, sheetHeaders);
            if (headerIndex < 0) {
                const empty = !rawRows.some(row => row.some(cell => String(cell ?? "").trim() && !/^no\s+data$/i.test(String(cell).trim())));
                sheets.push({ name, type, rowCount: 0, status: empty ? "empty" : "unsupported" });
                continue;
            }
            sheetHeaders.forEach(header => headers.add(header));
            let rowCount = 0;
            for (const rawRow of rawRows.slice(headerIndex + 1)) {
                const row = this.fitColumnCount(this.normalizeRow(rawRow), sheetHeaders.length);
                const record = Object.fromEntries(sheetHeaders.map((header, index) => [header, row[index]]));
                if (!isWarehouseDataRecord(record)) continue;
                record["Report Type"] = type;
                record["Source Sheet"] = name;
                records.push(record);
                rowCount++;
            }
            sheets.push({ name, type, rowCount, status: rowCount ? "loaded" : "empty" });
        }
        const inventorySheets = sheets.filter(sheet => sheet.type === "inventory");
        const rowCount = inventorySheets.reduce((sum, sheet) => sum + sheet.rowCount, 0);
        if (!rowCount) throw new Error("Không tìm thấy dữ liệu tồn kho. Cần các cột Whse/Warehouse, Location và Product Code/Pro Code trong sheet Locator.");
        headers.add("Report Type"); headers.add("Source Sheet");
        const columns = [...headers];
        const importInfo = { sheets };
        onProgress(`Đang chuyển ${rowCount} dòng tồn kho và ${records.length - rowCount} dòng nghiệp vụ sang Markdown...`);
        const metadata = JSON.stringify(importInfo).replace(/</g, "\\u003c");
        const markdown = `<!-- warehouse-import: ${metadata} -->\n${this.rowsToMarkdown([columns, ...records.map(record => columns.map(header => record[header] ?? ""))])}`;
        return { records, headers: columns, markdown, sheetName: inventorySheets.map(sheet => sheet.name).join(", "), rowCount, columnCount: columns.length, importInfo };
    }

    static detectReportType(name, headers = []) {
        const normalizedName = parseHeader(name);
        if (normalizedName.includes("staging")) return "staging";
        if (normalizedName.includes("softalloc") || headers.includes("Soft Allocated Qty")) return "allocation";
        if (headers.length || normalizedName.includes("locator")) return "inventory";
        return "unknown";
    }

    // Some WMS exports declare A1 as the entire used range despite containing thousands of rows.
    static repairWorksheetRange(worksheet, sheetJs) {
        if (!worksheet) return;
        const denseRows = Array.isArray(worksheet) ? worksheet : worksheet["!data"];
        let maxRow = -1; let maxColumn = -1;
        if (denseRows) {
            for (let row = 0; row < denseRows.length; row++) {
                const cells = denseRows[row];
                if (!cells) continue;
                for (let column = 0; column < cells.length; column++) {
                    if (cells[column] === undefined) continue;
                    maxRow = Math.max(maxRow, row); maxColumn = Math.max(maxColumn, column);
                }
            }
        } else {
            for (const address of Object.keys(worksheet)) {
                if (address.startsWith("!")) continue;
                const cell = sheetJs.utils.decode_cell(address);
                maxRow = Math.max(maxRow, cell.r); maxColumn = Math.max(maxColumn, cell.c);
            }
        }
        if (maxRow >= 0 && maxColumn >= 0) worksheet["!ref"] = sheetJs.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow, c: maxColumn } });
    }

    static findHeaderIndex(rows) {
        return rows.findIndex(row => {
            const headers = row.map(parseHeader);
            return getByHeader(headers, "Whse") >= 0 && getByHeader(headers, "Location") >= 0 && getByHeader(headers, "Product Code") >= 0;
        });
    }

    static normalizeRow(row) {
        return row.map(value => value === null || value === undefined ? "" : String(value).replace(/\r\n/g, " ").replace(/[\r\n]/g, " ").replace(/\s+/g, " ").trim());
    }

    static fitColumnCount(row, columnCount) {
        if (row.length === columnCount) return row;
        return row.length < columnCount ? [...row, ...Array(columnCount - row.length).fill("")] : row.slice(0, columnCount);
    }

    static rowsToMarkdown(rows) {
        if (!rows.length) return "";
        const header = rows[0];
        const markdownLines = [this.makeMarkdownRow(header), this.makeMarkdownRow(header.map(() => "---"))];
        for (let index = 1; index < rows.length; index++) markdownLines.push(this.makeMarkdownRow(rows[index]));
        return markdownLines.join("\n");
    }

    static makeMarkdownRow(row) { return `| ${row.map(value => this.escapeMarkdownCell(value)).join(" | ")} |`; }
    static escapeMarkdownCell(value) { return String(value ?? "").replace(/\\/g, "\\\\").replace(/\|/g, "\\|").replace(/[\r\n]/g, " ").trim(); }

    static download(markdown, originalFileName) {
        if (!markdown) throw new Error("Chưa có dữ liệu Markdown để tải.");
        const blob = new Blob([markdown], { type: "text/markdown;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const anchor = document.createElement("a");
        anchor.href = url;
        anchor.download = this.createOutputName(originalFileName);
        document.body.appendChild(anchor); anchor.click(); anchor.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    static createOutputName(fileName) { return `${String(fileName || "locator").replace(/\.[^.]+$/, "")}.md`; }
    static ensureSheetJsLoaded() {
        const sheetJs = globalThis.XLSX || globalThis.window?.XLSX;
        if (!sheetJs) throw new Error("SheetJS chưa được tải. Kiểm tra kết nối và thư viện XLSX trong index.html.");
        return sheetJs;
    }
}
