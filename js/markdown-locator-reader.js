export class MarkdownLocatorReader {
    static HEADER_MARKER = "Whse";
    static MIN_EXPECTED_COLUMNS = 40;

    static async readFromUrl(url) {
        const response = await fetch(url, {
            cache: "no-store"
        });

        if (!response.ok) {
            throw new Error(
                `Không tải được file. HTTP ${response.status}`
            );
        }

        const text = await response.text();

        return this.parse(text);
    }

    static async readFromFile(file) {
        const text = await file.text();

        return this.parse(text);
    }

    static parse(markdownText) {
        const lines = markdownText
            .replace(/\r\n/g, "\n")
            .replace(/\r/g, "\n")
            .split("\n")
            .map(line => line.trim())
            .filter(Boolean);

        const headerIndex = lines.findIndex(line => {
            if (!line.startsWith("|")) {
                return false;
            }

            const cells = this.parseRow(line);

            return cells[0] === this.HEADER_MARKER &&
                   cells.includes("Location") &&
                   cells.includes("Pallet ID");
        });

        if (headerIndex === -1) {
            throw new Error(
                "Không tìm thấy header Locator Report."
            );
        }

        const headers = this.makeUniqueHeaders(
            this.parseRow(lines[headerIndex])
        );

        const records = [];
        let currentLine = "";

        for (let index = headerIndex + 1; index < lines.length; index++) {
            const line = lines[index];

            if (!line.startsWith("|")) {
                continue;
            }

            if (this.isSeparatorRow(line)) {
                continue;
            }

            currentLine = currentLine
                ? `${currentLine} ${line}`
                : line;

            const columns = this.parseRow(currentLine);

            /*
             * Một số ô trong file gốc bị xuống dòng.
             * Nếu chưa đủ số cột thì tiếp tục ghép dòng kế tiếp.
             */
            if (
                columns.length < headers.length &&
                columns.length < this.MIN_EXPECTED_COLUMNS
            ) {
                continue;
            }

            const normalizedColumns =
                this.normalizeColumnCount(columns, headers.length);

            const record = {};

            headers.forEach((header, columnIndex) => {
                record[header] =
                    normalizedColumns[columnIndex] ?? "";
            });

            if (this.isValidDataRow(record)) {
                records.push(record);
            }

            currentLine = "";
        }

        return {
            headers,
            records
        };
    }

    static parseRow(line) {
    let cleaned = line.trim();

    if (cleaned.startsWith("|")) {
        cleaned = cleaned.slice(1);
    }

    if (cleaned.endsWith("|")) {
        cleaned = cleaned.slice(0, -1);
    }

    const cells = [];
    let currentCell = "";
    let escaped = false;

    for (const character of cleaned) {
        if (escaped) {
            currentCell += character;
            escaped = false;
            continue;
        }

        if (character === "\\") {
            escaped = true;
            continue;
        }

        if (character === "|") {
            cells.push(currentCell.trim());
            currentCell = "";
            continue;
        }

        currentCell += character;
    }

    if (escaped) {
        currentCell += "\\";
    }

    cells.push(currentCell.trim());

    return cells;
}

    static normalizeColumnCount(columns, expectedCount) {
        if (columns.length === expectedCount) {
            return columns;
        }

        if (columns.length < expectedCount) {
            return [
                ...columns,
                ...Array(expectedCount - columns.length).fill("")
            ];
        }

        /*
         * Nếu dư cột, giữ đúng số cột của header.
         * Các cột dư được ghép vào cột cuối.
         */
        const normalized = columns.slice(0, expectedCount);

        normalized[expectedCount - 1] = columns
            .slice(expectedCount - 1)
            .join(" ")
            .trim();

        return normalized;
    }

    static makeUniqueHeaders(headers) {
        const countMap = new Map();

        return headers.map((header, index) => {
            const baseName =
                header || `Column ${index + 1}`;

            const count = countMap.get(baseName) || 0;

            countMap.set(baseName, count + 1);

            return count === 0
                ? baseName
                : `${baseName}_${count + 1}`;
        });
    }

    static isSeparatorRow(line) {
        const cells = this.parseRow(line);

        return cells.length > 0 &&
            cells.every(cell => /^:?-{3,}:?$/.test(cell));
    }

    static isValidDataRow(record) {
        return Boolean(
            record.Whse ||
            record.Location ||
            record["Product Code"] ||
            record["Pallet ID"]
        );
    }
}