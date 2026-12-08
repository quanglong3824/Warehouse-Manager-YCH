const CORE_COLUMNS = ["Whse", "Location", "Product Code", "Lot No"];
const DETAIL_COLUMNS = ["Status Code", "Owner Code", "Vendor Code"];
const GROUP_COLUMNS = [...CORE_COLUMNS, ...DETAIL_COLUMNS];
const SUM_COLUMNS = ["Physical Quantity", "Resv Qty", "Scan Pick", "Allocated", "Avail Qty", "Qc", "#PLT", "To Plt", "Lẻ", "Soft Allocated Qty"];

const normalized = value => String(value ?? "").trim().toLocaleLowerCase("vi");
const hasValue = value => String(value ?? "").trim() !== "";
const keyFor = (record, columns) => JSON.stringify(columns.map(column => normalized(record[column])));

function numericValue(value) {
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  let text = String(value ?? "").trim();
  if (!text) return null;
  if (/^\(.*\)$/.test(text)) text = `-${text.slice(1, -1)}`;
  text = text.replace(/[\s,]/g, "");
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(text)) return null;
  const number = Number(text);
  return Number.isFinite(number) ? number : null;
}

export function parseNumber(value) { return numericValue(value) ?? 0; }

export function compareValues(leftValue, rightValue) {
  const left = String(leftValue ?? "").trim();
  const right = String(rightValue ?? "").trim();
  const leftNumber = numericValue(left);
  const rightNumber = numericValue(right);
  if (leftNumber !== null && rightNumber !== null) return leftNumber - rightNumber;
  return left.localeCompare(right, "vi", { numeric: true, sensitivity: "base" });
}

/**
 * Inventory rows describe physical stock. Supplemental rows describe operations
 * on a line and are joined once; they never create or duplicate stock pallets.
 */
export function buildInventoryModel(records, operationalRecords = [], options = {}) {
  const { hasAllocationReport = false, hasScanReport = false } = options;
  const groups = new Map();
  const coreGroups = new Map();
  for (const record of records) {
    const key = keyFor(record, GROUP_COLUMNS);
    let group = groups.get(key);
    if (!group) {
      group = {
        ...record,
        _rowCount: 0,
        _palletIds: new Set(),
        _palletQuantities: [],
        _hasPalletCount: false,
        _hasLooseColumn: false,
        _hasAllocationColumn: false,
        _hasSoftAllocationColumn: hasAllocationReport,
        _hasScanColumn: hasScanReport,
        _hasReservedColumn: false,
        _inventoryAllocationCount: 0,
        _inventoryScanCount: 0,
        _operationAllocated: 0,
        _operationSoftAllocated: 0,
        _operationScan: 0,
        _allocationOperationCount: 0,
        _scanOperationCount: 0,
        _ambiguousAllocation: false,
        _ambiguousScan: false,
        _sourceSheets: new Set()
      };
      for (const column of SUM_COLUMNS) group[column] = 0;
      groups.set(key, group);
      const coreKey = keyFor(record, CORE_COLUMNS);
      if (!coreGroups.has(coreKey)) coreGroups.set(coreKey, []);
      coreGroups.get(coreKey).push(group);
    }
    group._rowCount++;
    for (const column of SUM_COLUMNS) group[column] += parseNumber(record[column]);
    if (hasValue(record["#PLT"])) group._hasPalletCount = true;
    if (hasValue(record["Lẻ"])) group._hasLooseColumn = true;
    if (hasValue(record.Allocated)) group._inventoryAllocationCount++;
    if (hasValue(record["Soft Allocated Qty"])) group._hasSoftAllocationColumn = true;
    if (hasValue(record["Scan Pick"])) group._inventoryScanCount++;
    if (hasValue(record["Resv Qty"])) group._hasReservedColumn = true;
    const palletId = String(record["Pallet ID"] ?? "").trim();
    if (palletId) group._palletIds.add(palletId);
    group._palletQuantities.push({ palletId, quantity: numericValue(record["Physical Quantity"]) });
    if (hasValue(record["Source Sheet"])) group._sourceSheets.add(record["Source Sheet"]);
  }

  const unmatchedOperations = [];
  let matchedOperationCount = 0;
  for (const record of operationalRecords) {
    const candidates = (coreGroups.get(keyFor(record, CORE_COLUMNS)) || []).filter(group =>
      DETAIL_COLUMNS.every(column => !hasValue(record[column]) || normalized(record[column]) === normalized(group[column]))
    );
    if (candidates.length !== 1) {
      unmatchedOperations.push({ ...record, _matchIssue: candidates.length ? "ambiguous" : "unmatched" });
      for (const candidate of candidates) {
        if (hasValue(record["Soft Allocated Qty"]) || hasValue(record.Allocated)) candidate._ambiguousAllocation = true;
        if (hasValue(record["Scan Pick"])) candidate._ambiguousScan = true;
      }
      continue;
    }
    const group = candidates[0];
    matchedOperationCount++;
    const hasSoft = hasValue(record["Soft Allocated Qty"]);
    const hasAllocated = hasValue(record.Allocated);
    if (hasSoft || hasAllocated) {
      // The soft-allocation report is authoritative, rather than an extra
      // quantity to add to an existing Allocated column for the same line.
      const quantity = parseNumber(hasSoft ? record["Soft Allocated Qty"] : record.Allocated);
      group._operationAllocated += quantity;
      group._operationSoftAllocated += hasSoft ? quantity : 0;
      group._allocationOperationCount++;
      group._hasAllocationColumn = true;
      if (hasSoft) group._hasSoftAllocationColumn = true;
    }
    // A staging row alone never means that a pick has been scanned.
    if (hasValue(record["Scan Pick"])) {
      group._operationScan += parseNumber(record["Scan Pick"]);
      group._scanOperationCount++;
      group._hasScanColumn = true;
    }
    if (hasValue(record["Source Sheet"])) group._sourceSheets.add(record["Source Sheet"]);
  }

  const rows = [...groups.values()].map(group => {
    group._hasAllocationColumn = !group._ambiguousAllocation && (hasAllocationReport || group._allocationOperationCount > 0 || group._inventoryAllocationCount === group._rowCount);
    group._hasSoftAllocationColumn = !group._ambiguousAllocation && group._hasSoftAllocationColumn;
    group._hasScanColumn = !group._ambiguousScan && (hasScanReport || group._scanOperationCount > 0 || group._inventoryScanCount === group._rowCount);
    if (hasAllocationReport || group._allocationOperationCount) {
      group.Allocated = group._operationAllocated;
      group["Soft Allocated Qty"] = group._operationSoftAllocated;
    }
    if (group._scanOperationCount) group["Scan Pick"] = group._operationScan;
    if (!group._hasAllocationColumn) group.Allocated = "";
    if (!group._hasSoftAllocationColumn) group["Soft Allocated Qty"] = "";
    if (!group._hasScanColumn) group["Scan Pick"] = "";
    if (!group._hasReservedColumn) group["Resv Qty"] = "";

    const quantities = group._palletQuantities;
    const unitQuantity = quantities[0]?.quantity;
    const uniformPallets = unitQuantity > 0 && group._palletIds.size === group._rowCount &&
      quantities.every(pallet => pallet.palletId && pallet.quantity === unitQuantity);
    const equivalentPallets = group._hasAllocationColumn && uniformPallets && group.Allocated >= 0 && group.Allocated <= group["Physical Quantity"]
      ? group.Allocated / unitQuantity : "";
    const palletCount = group._palletIds.size || (group._hasPalletCount ? group["#PLT"] : group._rowCount);
    const row = {
      ...group,
      "#PLT": palletCount,
      "Pallet ID": [...group._palletIds].join(", "),
      "Source Sheet": [...group._sourceSheets].join(", "),
      "Location Lines": group._rowCount,
      "Allocated Pallets": equivalentPallets,
      "Soft Allocated Pallets": equivalentPallets,
      _topUp: group._hasLooseColumn && group["Lẻ"] > 0 && group["Avail Qty"] > 0 &&
        group._hasAllocationColumn && group._hasScanColumn && group.Allocated <= 0 &&
        group["Scan Pick"] <= 0 && group["Resv Qty"] <= 0
    };
    for (const key of ["_palletIds", "_palletQuantities", "_sourceSheets", "_operationAllocated", "_operationSoftAllocated", "_operationScan", "_allocationOperationCount", "_scanOperationCount", "_inventoryAllocationCount", "_inventoryScanCount", "_ambiguousAllocation", "_ambiguousScan"]) delete row[key];
    return row;
  });
  return { rows, unmatchedOperations, matchedOperationCount };
}

export function makeLocationRows(records, operationalRecords = [], options = {}) {
  return buildInventoryModel(records, operationalRecords, options).rows;
}
