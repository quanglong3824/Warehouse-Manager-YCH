export function parseHeader(value) {
  const header = String(value ?? "").toLocaleLowerCase("vi").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/[^a-z0-9#%]+/g, "").trim();
  return header;
}

const ALIASES = {
  "Whse": ["whse", "warehouse", "wh", "warehousecode"],
  "Location": ["location", "loc", "locator", "locatin"],
  "Product Code": ["productcode", "procode", "sku", "itemcode", "materialcode"],
  "Pallet ID": ["palletid", "pltid", "lpn", "licenseplate", "pallet", "#plt", "plt", "pallets", "palletcount"]
};

export function getByHeader(normalizedHeaders, canonicalName) {
  const candidates = [parseHeader(canonicalName), ...(ALIASES[canonicalName] || [])];
  return normalizedHeaders.findIndex(header => candidates.includes(header));
}
