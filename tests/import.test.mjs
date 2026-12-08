import assert from "node:assert/strict";
import fs from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";
import { ExcelToMarkdown } from "../js/excel-to-markdown.js";
import { MarkdownLocatorReader } from "../js/markdown-locator-reader.js";

const sheet = rows => Object.assign(rows.map(row => row.map(value => ({ v: value }))), { "!ref": "A1" });
const sheetJs = { utils: {
    sheet_to_json: worksheet => Array.from(worksheet, row => row.map(cell => cell?.v ?? "")),
    encode_range: range => JSON.stringify(range)
} };

test("imports every report without turning allocation rows into stock", () => {
    const workbook = { SheetNames: ["StdLocatorReport", "StdLocatorSoftAllocationReport", "StdLocatorPalletStagingReport"], Sheets: {
        StdLocatorReport: sheet([["Printed: today"], ["Warehouse", "loc", "sku", "Pallet ID", "Avail Qty"], ["WH", "A01", "00123", "000000000000000001", "78"], ["***End of Report***"]]),
        StdLocatorSoftAllocationReport: sheet([["Whse", "Location", "Product Code", "Soft Allocated Qty"], ["WH", "A01", "00123", "39"], ["***End of Report***"]]),
        StdLocatorPalletStagingReport: sheet([["No Data"]])
    } };
    const converted = ExcelToMarkdown.convertWorkbook(workbook, { sheetJs });
    assert.equal(converted.rowCount, 1);
    assert.equal(converted.records.length, 2);
    assert.equal(converted.records[0]["Pallet ID"], "000000000000000001");
    assert.equal(converted.records[1]["Report Type"], "allocation");
    assert.equal(converted.records[1]["Soft Allocated Qty"], "39");
    assert.deepEqual(converted.importInfo.sheets.map(s => [s.type, s.rowCount, s.status]), [["inventory", 1, "loaded"], ["allocation", 1, "loaded"], ["staging", 0, "empty"]]);
    assert.deepEqual(JSON.parse(workbook.Sheets.StdLocatorReport["!ref"]), { s: { r: 0, c: 0 }, e: { r: 3, c: 4 } });
    const restored = MarkdownLocatorReader.parse(converted.markdown);
    assert.deepEqual(restored.importInfo, converted.importInfo);
    assert.equal(restored.records.length, 2);
    assert.equal(restored.records[1]["Soft Allocated Qty"], "39");
    assert.equal(restored.records[0]["Avail Qty"], "78");
    assert.equal(restored.records[1]["Avail Qty"], "");
});

test("accepts header aliases and rejects repeated headers and report footers", () => {
    const parsed = MarkdownLocatorReader.parse("| Warehouse | loc | sku |\n| --- | --- | --- |\n| WH | A01 | 00123 |\n| Warehouse | loc | sku |\n| ***End of Report*** | | |\n");
    assert.deepEqual(parsed.headers, ["Whse", "Location", "Product Code"]);
    assert.deepEqual(parsed.records, [{ Whse: "WH", Location: "A01", "Product Code": "00123" }]);
});

test("Markdown export preserves escaped data and keeps pallet counts separate from IDs", () => {
    const markdown = ExcelToMarkdown.rowsToMarkdown([["Whse", "Location", "Product Code", "Product Desc", "#PLT"], ["WH", "A01", "SKU", "a | b \\ c", "2"]]);
    const result = MarkdownLocatorReader.parse(markdown);
    assert.equal(result.records[0]["Product Desc"], "a | b \\ c");
    assert.equal(result.records[0]["#PLT"], "2");
    assert.equal(result.records[0]["Pallet ID"], undefined);
});

test("a staging report is preserved without assigning pick quantities", () => {
    const workbook = { SheetNames: ["Stock", "StdLocatorPalletStagingReport"], Sheets: {
        Stock: sheet([["Whse", "Location", "Product Code"], ["WH", "A01", "SKU"]]),
        StdLocatorPalletStagingReport: sheet([["Whse", "Location", "Product Code", "Resv Qty"], ["WH", "A01", "SKU", "4"]])
    } };
    const result = ExcelToMarkdown.convertWorkbook(workbook, { sheetJs });
    assert.equal(result.records[1]["Report Type"], "staging");
    assert.equal(result.records[1]["Scan Pick"], undefined);
    assert.equal(result.rowCount, 1);
});

test("old repository Markdown still parses", () => {
    const result = MarkdownLocatorReader.parse(fs.readFileSync(new URL("../data/stdlocatorreport-32.md", import.meta.url), "utf8"));
    // The final End of Report marker is not a stock record.
    assert.equal(result.records.length, 19450);
    assert.equal(result.importInfo, undefined);
});

const realFile = new URL("../data/stdLocatorReport-4.xlsx", import.meta.url);
test("real three-sheet workbook retains allocation totals and survives Markdown roundtrip", { skip: !process.env.SHEETJS_PATH || !fs.existsSync(realFile) }, async () => {
    const require = createRequire(import.meta.url);
    const original = globalThis.XLSX;
    try {
        globalThis.XLSX = require(process.env.SHEETJS_PATH);
        const bytes = fs.readFileSync(realFile);
        const converted = await ExcelToMarkdown.convertFile({ arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) });
        assert.equal(converted.rowCount, 14915);
        assert.equal(converted.records.filter(r => r["Report Type"] === "allocation").length, 180);
        assert.equal(converted.records.filter(r => r["Report Type"] === "allocation").reduce((sum, r) => sum + Number(r["Soft Allocated Qty"]), 0), 93623);
        const restored = MarkdownLocatorReader.parse(converted.markdown);
        assert.equal(restored.records.length, 15095);
        assert.deepEqual(restored.importInfo, converted.importInfo);
    } finally {
        globalThis.XLSX = original;
    }
});
