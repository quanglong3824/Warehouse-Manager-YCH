export function parseHeader(value) {
  const header = String(value ?? "").toLocaleLowerCase("vi").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/[^a-z0-9#%]+/g, "").trim();
  return header;
}

const ALIASES = {
  "Whse": ["whse", "warehouse", "wh", "warehousecode"],
  "Location": ["location", "loc", "locator", "locatin"],
  "Product Code": ["productcode", "procode", "sku", "itemcode", "materialcode"],
  "Pallet ID": ["palletid", "pltid", "lpn", "licenseplate"],
  "Lot No": ["lotno", "lot", "batch", "batchno", "lotnumber"],
  "Owner Code": ["ownercode", "owner"],
  "Vendor Code": ["vendorcode", "vendor"],
  "Status Code": ["statuscode", "stus", "status", "stockstatus"],
  "Soft Allocated Qty": ["softallocatedqty", "softallocationqty", "softallocatedquantity"],
  "Allocated": ["allocated", "alloc", "allocatedqty", "allocation"],
  "Scan Pick": ["scanpick", "scannedpick", "pickscanned", "pickedqty"],
  "Report Type": ["reporttype"],
  "Source Sheet": ["sourcesheet"]
};

export function canonicalHeader(value) {
  const normalized = parseHeader(value);
  return Object.keys(ALIASES).find(name => parseHeader(name) === normalized || ALIASES[name].includes(normalized)) || String(value ?? "").trim();
}

export function makeUniqueHeaders(headers) {
  const counts = new Map();
  return headers.map((header, index) => {
    const name = canonicalHeader(header) || `Column ${index + 1}`;
    const count = (counts.get(name) || 0) + 1;
    counts.set(name, count);
    return count === 1 ? name : `${name}_${count}`;
  });
}

export function isWarehouseDataRecord(record) {
  const names = ["Whse", "Location", "Product Code"];
  const values = names.map(name => String(record[name] ?? "").trim());
  return values.every(Boolean) && !values.every((value, index) => getByHeader([parseHeader(value)], names[index]) === 0);
}

export function getByHeader(normalizedHeaders, canonicalName) {
  const candidates = [parseHeader(canonicalName), ...(ALIASES[canonicalName] || [])];
  return normalizedHeaders.findIndex(header => candidates.includes(header));
}
