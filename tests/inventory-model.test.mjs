import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import { createRequire } from "node:module";
import { buildInventoryModel, compareValues, parseNumber } from "../js/inventory-model.js";
import { ExcelToMarkdown } from "../js/excel-to-markdown.js";
import { MarkdownLocatorReader } from "../js/markdown-locator-reader.js";

const base = { Whse: "DOPWH", Location: "A03", "Product Code": "10000966", "Lot No": "231026-Q-N", "Status Code": "01", "Owner Code": "SPVB_DOP", "Vendor Code": "FG04" };
const inventory = (count = 9, extra = {}) => Array.from({ length: count }, (_, index) => ({ ...base, "Pallet ID": String(index + 1).padStart(18, "0"), "Physical Quantity": "78", "Avail Qty": "78", "Resv Qty": "0", ...extra }));
const allocation = (extra = {}) => ({ ...base, "Report Type": "allocation", "Soft Allocated Qty": "156", ...extra });

test("line allocation joins once without increasing inventory quantities or pallets", () => {
  const { rows, matchedOperationCount, unmatchedOperations } = buildInventoryModel(inventory(), [allocation()], { hasAllocationReport: true });
  assert.equal(rows.length, 1);
  assert.equal(rows[0].Allocated, 156);
  assert.equal(rows[0]["Soft Allocated Qty"], 156);
  assert.equal(rows[0]["Physical Quantity"], 702);
  assert.equal(rows[0]["Avail Qty"], 702);
  assert.equal(rows[0]["#PLT"], 9);
  assert.equal(rows[0]["Soft Allocated Pallets"], 2);
  assert.equal(rows[0]["Scan Pick"], "");
  assert.equal(matchedOperationCount, 1);
  assert.deepEqual(unmatchedOperations, []);
});

test("complete allocation report overrides base values, including known zero lines", () => {
  const records = [...inventory(1, { Allocated: "20" }), ...inventory(1, { Location: "A04", Allocated: "40" })];
  const { rows } = buildInventoryModel(records, [allocation({ "Soft Allocated Qty": "50", Allocated: "50" })], { hasAllocationReport: true });
  assert.equal(rows[0].Allocated, 50);
  assert.equal(rows[1].Allocated, 0);
  assert.equal(rows[1]._hasAllocationColumn, true);
  assert.equal(buildInventoryModel(records).rows[0].Allocated, 20);
});

test("same location/SKU/lot with different owner, vendor or status stays separate", () => {
  const records = [...inventory(1), ...inventory(1, { "Status Code": "02" }), ...inventory(1, { "Owner Code": "OTHER" }), ...inventory(1, { "Vendor Code": "FG03" })];
  const ops = [allocation({ "Soft Allocated Qty": "20" }), allocation({ "Status Code": "02", "Soft Allocated Qty": "30" }), allocation({ "Owner Code": "OTHER", "Soft Allocated Qty": "40" }), allocation({ "Vendor Code": "FG03", "Soft Allocated Qty": "50" })];
  const result = buildInventoryModel(records, ops, { hasAllocationReport: true });
  assert.equal(result.rows.length, 4);
  assert.deepEqual(result.rows.map(row => row.Allocated), [20, 30, 40, 50]);
  assert.equal(result.matchedOperationCount, 4);
});

test("missing optional join dimensions are accepted only when unambiguous", () => {
  const ops = [allocation({ "Owner Code": "", "Vendor Code": "", "Status Code": "" })];
  assert.equal(buildInventoryModel(inventory(), ops).matchedOperationCount, 1);
  const result = buildInventoryModel([...inventory(), ...inventory(1, { "Status Code": "02" })], ops);
  assert.equal(result.matchedOperationCount, 0);
  assert.equal(result.unmatchedOperations[0]._matchIssue, "ambiguous");
  assert.equal(result.rows[0].Allocated, "");
});

test("ambiguous allocation lines stay unknown even when the allocation report is complete", () => {
  const records = [...inventory(1), ...inventory(1, { "Status Code": "02" }), ...inventory(1, { Location: "A04" })];
  const result = buildInventoryModel(records, [allocation({ "Status Code": "" })], { hasAllocationReport: true });
  assert.deepEqual(result.rows.map(row => row.Allocated), ["", "", 0]);
  assert.equal(result.rows[0]._hasAllocationColumn, false);
  assert.equal(result.rows[0]["Soft Allocated Qty"], "");
  assert.equal(result.rows[0]["Allocated Pallets"], "");
  assert.equal(result.unmatchedOperations[0]._matchIssue, "ambiguous");
});

test("unknown operations are retained instead of allocated to a different lot or location", () => {
  const result = buildInventoryModel(inventory(), [allocation({ Location: "A04" }), allocation({ "Lot No": "OTHER" })]);
  assert.equal(result.unmatchedOperations.length, 2);
  assert.equal(result.matchedOperationCount, 0);
  assert.equal(result.rows[0].Allocated, "");
});

test("mixed pallet quantities and duplicate pallet IDs do not produce an equivalent count", () => {
  const mixed = inventory(2);
  mixed[1]["Physical Quantity"] = "40";
  assert.equal(buildInventoryModel(mixed, [allocation({ "Soft Allocated Qty": "78" })]).rows[0]["Allocated Pallets"], "");
  const duplicate = inventory(2);
  duplicate[1]["Pallet ID"] = duplicate[0]["Pallet ID"];
  assert.equal(buildInventoryModel(duplicate, [allocation()]).rows[0]["Allocated Pallets"], "");
});

test("staging and reserved stock never imply a scanned pick", () => {
  const records = inventory(1, { "Resv Qty": "15", "Lẻ": "10" });
  const result = buildInventoryModel(records, [{ ...base, "Report Type": "staging", "Pallet ID": "1" }], { hasAllocationReport: true });
  assert.equal(result.rows[0]["Scan Pick"], "");
  assert.equal(result.rows[0]["Resv Qty"], 15);
  assert.equal(result.rows[0]._topUp, false);
});

test("only explicit scan quantities are shown and unknown picks prevent top-up recommendations", () => {
  const records = inventory(1, { "Lẻ": "10" });
  assert.equal(buildInventoryModel(records, [], { hasAllocationReport: true }).rows[0]._topUp, false);
  const zeroPick = buildInventoryModel(records, [{ ...base, "Scan Pick": "0" }], { hasAllocationReport: true }).rows[0];
  assert.equal(zeroPick._topUp, true);
  const scanned = buildInventoryModel(records, [{ ...base, "Scan Pick": "20" }], { hasAllocationReport: true }).rows[0];
  assert.equal(scanned["Scan Pick"], 20);
  assert.equal(scanned._topUp, false);
});

test("a blank scan value on one pallet keeps a partially reported line unknown", () => {
  const records = inventory(2, { "Lẻ": "10" });
  records[0]["Scan Pick"] = "0";
  const { rows } = buildInventoryModel(records, [], { hasAllocationReport: true });
  assert.equal(rows[0]["Scan Pick"], "");
  assert.equal(rows[0]._hasScanColumn, false);
  assert.equal(rows[0]._topUp, false);
});

test("numeric parsing and sorting preserve text order", () => {
  assert.equal(parseNumber("1,234.50"), 1234.5);
  assert.equal(parseNumber("(78)"), -78);
  assert.equal(parseNumber("Pepsi"), 0);
  assert.ok(compareValues("Pepsi", "Aquafina") > 0);
  assert.ok(compareValues("A02", "B01") < 0);
  assert.ok(compareValues("2", "10") < 0);
});

test("the original Markdown stock sample has no invented allocations or picks", async () => {
  const markdown = await fs.readFile(new URL("../data/stdlocatorreport-32.md", import.meta.url), "utf8");
  const parsed = MarkdownLocatorReader.parse(markdown);
  const { rows } = buildInventoryModel(parsed.records);
  assert.equal(parsed.records.length, 19450);
  assert.ok(rows.length > 0);
  assert.ok(rows.every(row => row.Allocated === "" && row["Scan Pick"] === "" && !row._topUp));
});

test("real three-sheet workbook preserves stock, line allocations and Markdown roundtrip", { skip: !process.env.SHEETJS_PATH }, async () => {
  const require = createRequire(import.meta.url);
  const originalSheetJs = globalThis.XLSX;
  globalThis.XLSX = require(process.env.SHEETJS_PATH);
  try {
    const bytes = await fs.readFile(new URL("../data/stdLocatorReport-4.xlsx", import.meta.url));
    const result = await ExcelToMarkdown.convertFile({
      arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
    });
    const assertModel = converted => {
      const records = converted.records.filter(record => record["Report Type"] === "inventory");
      const operations = converted.records.filter(record => record["Report Type"] !== "inventory");
      assert.equal(records.length, 14915);
      assert.equal(operations.length, 180);
      const model = buildInventoryModel(records, operations, { hasAllocationReport: true });
      assert.equal(model.rows.length, 1511);
      assert.equal(model.matchedOperationCount, 180);
      assert.equal(model.unmatchedOperations.length, 0);
      const total = column => model.rows.reduce((sum, row) => sum + parseNumber(row[column]), 0);
      assert.equal(total("Allocated"), 93623);
      assert.equal(total("Avail Qty"), 3043934);
      assert.equal(total("Physical Quantity"), 3055112);
      assert.equal(total("Resv Qty"), 11178);
      assert.equal(total("Allocated Pallets"), 1217);
      const line = model.rows.find(row => row.Location === "A03" && row["Product Code"] === "10000966" && row["Lot No"] === "231026-Q-N" && row["Status Code"] === "01" && row["Vendor Code"] === "FG04");
      assert.ok(line);
      assert.equal(line["#PLT"], 9);
      assert.equal(line.Allocated, 156);
      assert.equal(line["Allocated Pallets"], 2);
      assert.equal(line["Scan Pick"], "");
      assert.ok(model.rows.every(row => row["Scan Pick"] === ""));
      assert.ok(model.rows.every(row => !row._topUp));
    };
    assert.equal(result.importInfo.sheets.length, 3);
    assert.equal(result.importInfo.sheets[2].type, "staging");
    assert.equal(result.importInfo.sheets[2].status, "empty");
    assertModel(result);
    const roundtrip = MarkdownLocatorReader.parse(result.markdown);
    assert.deepEqual(roundtrip.importInfo, result.importInfo);
    assertModel(roundtrip);
  } finally {
    if (originalSheetJs === undefined) delete globalThis.XLSX;
    else globalThis.XLSX = originalSheetJs;
  }
});
