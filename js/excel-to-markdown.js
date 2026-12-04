export class ExcelToMarkdown {
    static HEADER_MARKERS = [
        "Whse",
        "Location",
        "Product Code",
        "Pallet ID"
    ];

    static async convertFile(file, options = {}) {
        const {
            onProgress = () => {}
        } = options;

        this.ensureSheetJsLoaded();

        onProgress("Đang đọc file Excel...");

        const arrayBuffer = await file.arrayBuffer();

        /*
         * dense:true thường tiết kiệm bộ nhớ hơn với sheet lớn.
         * cellDates:false giữ dữ liệu ngày gần với cách Excel hiển thị.
         */
        const workbook = XLSX.read(arrayBuffer, {
            type: "array",
            dense: true,
            cellDates: false,
            cellFormula: false,
            cellHTML: false,
            cellStyles: false
        });

        if (!workbook.SheetNames.length) {
            throw new Error("File Excel không có sheet.");
        }

        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];

        onProgress(`Đang đọc sheet: ${sheetName}`);

        const rawRows = XLSX.utils.sheet_to_json(
            worksheet,
            {
                header: 1,
                defval: "",
                raw: false,
                blankrows: false
            }
        );

        if (!rawRows.length) {
            throw new Error("Sheet Excel không có dữ liệu.");
        }

        const headerIndex =
            this.findHeaderIndex(rawRows);

        if (headerIndex === -1) {
            throw new Error(
                "Không tìm thấy header Locator. " +
                "Cần có Whse, Location, Product Code và Pallet ID."
            );
        }

        const rows = rawRows
            .slice(headerIndex)
            .map(row => this.normalizeRow(row));

        const headers = rows[0];

        /*
         * Số cột chuẩn lấy từ header thật.
         * Dòng dữ liệu dư hoặc thiếu cột sẽ được chuẩn hóa.
         */
        const normalizedRows = rows
            .map(row =>
                this.fitColumnCount(
                    row,
                    headers.length
                )
            )
            .filter((row, index) => {
                if (index === 0) {
                    return true;
                }

                return row.some(cell =>
                    String(cell).trim() !== ""
                );
            });

        onProgress(
            `Đang chuyển ${normalizedRows.length - 1} records sang Markdown...`
        );

        const markdown =
            this.rowsToMarkdown(normalizedRows);

        return {
            markdown,
            sheetName,
            rowCount:
                Math.max(0, normalizedRows.length - 1),
            columnCount: headers.length
        };
    }

    static findHeaderIndex(rows) {
        return rows.findIndex(row => {
            const values = row.map(value =>
                String(value ?? "").trim()
            );

            return this.HEADER_MARKERS.every(marker =>
                values.includes(marker)
            );
        });
    }

    static normalizeRow(row) {
        return row.map(value => {
            if (value === null || value === undefined) {
                return "";
            }

            return String(value)
                .replace(/\r\n/g, " ")
                .replace(/\r/g, " ")
                .replace(/\n/g, " ")
                .replace(/\s+/g, " ")
                .trim();
        });
    }

    static fitColumnCount(row, columnCount) {
        if (row.length === columnCount) {
            return row;
        }

        if (row.length < columnCount) {
            return [
                ...row,
                ...Array(columnCount - row.length).fill("")
            ];
        }

        return row.slice(0, columnCount);
    }

    static rowsToMarkdown(rows) {
        if (!rows.length) {
            return "";
        }

        const header = rows[0];

        const markdownLines = [
            this.makeMarkdownRow(header),
            this.makeMarkdownRow(
                header.map(() => "---")
            )
        ];

        /*
         * Dùng mảng rồi join một lần.
         * Không nối string liên tục vì file Locator khá lớn.
         */
        for (let index = 1; index < rows.length; index++) {
            markdownLines.push(
                this.makeMarkdownRow(rows[index])
            );
        }

        return markdownLines.join("\n");
    }

    static makeMarkdownRow(row) {
        const cells = row.map(value =>
            this.escapeMarkdownCell(value)
        );

        return `| ${cells.join(" | ")} |`;
    }

    static escapeMarkdownCell(value) {
        return String(value ?? "")
            .replace(/\\/g, "\\\\")
            .replace(/\|/g, "\\|")
            .replace(/\r\n/g, " ")
            .replace(/\r/g, " ")
            .replace(/\n/g, " ")
            .trim();
    }

    static download(markdown, originalFileName) {
        if (!markdown) {
            throw new Error(
                "Chưa có dữ liệu Markdown để tải."
            );
        }

        const outputName = this.createOutputName(
            originalFileName
        );

        const blob = new Blob(
            [markdown],
            {
                type: "text/markdown;charset=utf-8"
            }
        );

        const url = URL.createObjectURL(blob);
        const anchor = document.createElement("a");

        anchor.href = url;
        anchor.download = outputName;

        document.body.appendChild(anchor);
        anchor.click();
        anchor.remove();

        setTimeout(() => {
            URL.revokeObjectURL(url);
        }, 1000);
    }

    static createOutputName(fileName) {
        const baseName = String(fileName || "locator")
            .replace(/\.[^.]+$/, "");

        return `${baseName}.md`;
    }

    static ensureSheetJsLoaded() {
        if (
            typeof window.XLSX === "undefined"
        ) {
            throw new Error(
                "SheetJS chưa được tải. " +
                "Kiểm tra thẻ script XLSX trong index.html."
            );
        }
    }
}