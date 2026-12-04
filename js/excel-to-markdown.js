import { getByHeader, parseHeader } from "./header-utils.js";

export class ExcelToMarkdown {
    static HEADER_MARKERS = ["Whse", "Location", "Product Code"];

    static async convertFile(file, options = {}) {
        const { onProgress = () => {} } = options;
        this.ensureSheetJsLoaded();
        onProgress("Đang đọc file Excel...");
        const arrayBuffer = await file.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer, { type: "array", dense: true, cellDates: false, cellFormula: false, cellHTML: false, cellStyles: false });
        if (!workbook.SheetNames.length) throw new Error("File Excel không có sheet.");
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        onProgress(`Đang đọc sheet: ${sheetName}`);
        const rawRows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: false, blankrows: false });
        if (!rawRows.length) throw new Error("Sheet Excel không có dữ liệu.");
        const headerIndex = this.findHeaderIndex(rawRows);
        if (headerIndex === -1) throw new Error("Không tìm thấy header kho. Cần các cột Whse/Warehouse, Location và Product Code/Pro Code.");
        const rows = rawRows.slice(headerIndex).map(row => this.normalizeRow(row));
        const headers = rows[0];
        const normalizedRows = rows.map(row => this.fitColumnCount(row, headers.length)).filter((row, index) => index === 0 || row.some(cell => String(cell).trim() !== ""));
        onProgress(`Đang chuyển ${normalizedRows.length - 1} records sang Markdown...`);
        return { markdown: this.rowsToMarkdown(normalizedRows), sheetName, rowCount: Math.max(0, normalizedRows.length - 1), columnCount: headers.length };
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
    static ensureSheetJsLoaded() { if (typeof window.XLSX === "undefined") throw new Error("SheetJS chưa được tải. Kiểm tra kết nối và thư viện XLSX trong index.html."); }
}
