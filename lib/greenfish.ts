import JSZip from "jszip";
import * as XLSX from "xlsx";
import Papa from "papaparse";

export type Row = Record<string, string>;
export type Item = { title: string; qty: number; variant?: string; productId?: string; variantId?: string; sku?: string; lineId?: string };
export type Order = {
  order: string;
  shopifyOrderId?: string;
  area: string;
  items: Item[];
  collection: boolean;
  collectionReason: "" | "method" | "no-address";
  method: string;
  street: string;
  suburb: string;
  city: string;
  province: string;
  zip: string;
  customer: string;
  mapsUrl: string;
};
export type AreaMode = "zip" | "suburb" | "city" | "street";
export type Template = {
  buf: ArrayBuffer;
  /** column letter -> header text, from row 3 of Sheet1 */
  headers: Record<string, string>;
  /** normalised Shopify title -> column header (or IGNORE), from the template's own `mapping` sheet */
  mapping: Map<string, string>;
  /** normalised product family (title before the first "|") -> header, only where every mapped variant agrees */
  families: Map<string, string>;
};
/** One product line of an order, and where it landed. */
export type Line = { title: string; variant?: string; qty: number; entree: boolean; size?: string; header?: string; ignored?: boolean; /** product with no column of its own: goes in the ADD section */ spare?: string; how: "template" | "family" | "saved" | "automatic" | "none" };
/** `spare` lines go in the ADD section; `unlisted` is products found on no list at all. */
export type Placed = { order: Order; cells: Record<string, number | string>; lines: Line[]; spare: Line[]; unlisted: Line[] };
/** One upload. Once added, a batch is never changed by later uploads. */
export type Batch = { id: string; importId?: string; at: string; fileName: string; orders: Order[]; skipped: number };

export const FIRST_ROW = 4;
export const LAST_ROW = 32; // 29 order rows per page
export const ROWS_PER_PAGE = LAST_ROW - FIRST_ROW + 1;
/** Blank ADD columns for products which do not match a defined product section. */
export const SPARE_COLUMNS = ["BG", "BH"];
/** Additional unmatched products are preserved as text in the final ADD column. */
export const OTHER_COLUMN = "BI";
/** Not seafood or food: gift cards, merchandise, fees and tools are never added to the sheet. */
const NON_PRODUCT = /gift card|hoodie|greenfish cap|service fee|turtle programme|test product|courier|braai tong|oyster knife|chopsticks|sushi mat|sauce dish/i;
export const isNonProductTitle = (title: string) => NON_PRODUCT.test(title);

/** "Yellowtail Fillets | Fresh Fish Box | Wild caught" -> "FRESH YELLOWTAIL FILLETS" */
export function spareLabel(title: string): string {
  const [first, ...rest] = title.split("|").map(x => x.trim());
  let base = first.replace(/\([^)]*\)/g, "").replace(/entr[eé]e/gi, "").replace(/\s+/g, " ").trim();
  const state = /fresh/i.test(base) ? "" : /fresh/i.test(rest.join(" ")) ? "FRESH " : /frozen/i.test(base) ? "" : /frozen/i.test(rest.join(" ")) ? "FROZEN " : "";
  const label = (state + base).toUpperCase();
  return label.length > 30 ? label.slice(0, 29).trim() + "." : label;
}

/** lower-case, no accents, straight quotes, single spaces, tidy pipes */
export const norm = (s: string) =>
  s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\u2018\u2019\u00b4`]/g, "'")
    .toLowerCase().replace(/\s+/g, " ").replace(/\s*\|\s*/g, " | ").trim();
const isEntree = (s: string) => /entr[eé]e/i.test(s.normalize("NFC"));
const sizeFrom = (s: string): string | undefined => {
  const text = s.toUpperCase().replace(/[‐‑‒–—_-]/g, " ").replace(/\s+/g, " ");
  const numbered = /\b([2-5])\s*X\s*(?:LARGE|L)\b/.exec(text);
  if (numbered) return `${"x".repeat(Number(numbered[1]))}l`;
  const xlarge = /\b(X{1,5})\s*LARGE\b/.exec(text);
  if (xlarge) return `${"x".repeat(xlarge[1].length)}l`;
  const compact = /\b(XXXXXL|XXXXL|XXXL|XXL|XL)\b/.exec(text);
  if (compact) return compact[1].toLowerCase();
  if (/\bEXTRA\s*LARGE\b/.test(text)) return "xl";
  if (/\bSMALL\b/.test(text)) return "s";
  if (/\bMEDIUM\b/.test(text)) return "m";
  if (/\bLARGE\b/.test(text)) return "l";
  const single = /\b([SML])\b/.exec(text);
  return single?.[1].toLowerCase();
};
const familyOf = (s: string) => norm(s).split(" | ")[0].replace(/\bentree\b/g, "").replace(/\s+/g, " ").trim();

/* ---------- reading the Shopify export ---------- */
export async function readExport(file: File): Promise<Row[]> {
  if (/\.csv$/i.test(file.name)) return Papa.parse<Row>(await file.text(), { header: true, skipEmptyLines: true }).data;
  const wb = XLSX.read(await file.arrayBuffer());
  return XLSX.utils.sheet_to_json<Row>(wb.Sheets[wb.SheetNames[0]], { defval: "", raw: false });
}

const COLLECT = /collect|pick.?up|in.?store/i;

/** Shopify exports one row per line item; only the first row of an order carries the shipping details. */
export function groupOrders(rows: Row[]): Order[] {
  const orders = new Map<string, Order>();
  const g = (r: Row, k: string) => (r[k] || "").trim();
  for (const r of rows) {
    const id = g(r, "Name");
    if (!id) continue;
    let o = orders.get(id);
    if (!o) {
      o = { order: id, shopifyOrderId: g(r, "Id") || g(r, "Order ID") || undefined, area: "", items: [], collection: false, collectionReason: "", method: "", street: "", suburb: "", city: "", province: "", zip: "", customer: "", mapsUrl: "" };
      orders.set(id, o);
    }
    o.method ||= g(r, "Shipping Method");
    o.street ||= g(r, "Shipping Address1");
    o.suburb ||= g(r, "Shipping Address2");
    o.city ||= g(r, "Shipping City");
    o.province ||= g(r, "Shipping Province Name") || g(r, "Shipping Province");
    o.zip ||= g(r, "Shipping Zip").replace(/^'/, "");
    o.customer ||= g(r, "Shipping Name") || g(r, "Billing Name");
    const title = g(r, "Lineitem name");
    const variant = g(r, "Lineitem variant") || g(r, "Variant");
    const productId = g(r, "Lineitem product id") || g(r, "Product ID") || g(r, "Product Id");
    const variantId = g(r, "Lineitem variant id") || g(r, "Variant ID") || g(r, "Variant Id");
    const sku = g(r, "Lineitem sku") || g(r, "Variant SKU") || g(r, "SKU");
    const lineId = g(r, "Lineitem id") || g(r, "Line item ID");
    const rawQty = g(r, "Lineitem quantity").replace(/,/g, "");
    const qty = rawQty && /^-?\d+(?:\.\d+)?$/.test(rawQty) ? Number(rawQty) : 0;
    if (title && Number.isFinite(qty) && qty !== 0) o.items.push({ title, qty, variant: variant || undefined, productId: productId || undefined, variantId: variantId || undefined, sku: sku || undefined, lineId: lineId || undefined });
  }
  for (const o of orders.values()) {
    // A collection is any order whose shipping method says so, or that has no street address at all.
    o.collectionReason = COLLECT.test(o.method) ? "method" : !o.street ? "no-address" : "";
    o.collection = o.collectionReason !== "";
    const parts = [o.street, o.suburb, o.city, o.province, o.zip, "South Africa"]
      .filter(Boolean).filter((x, i, a) => i === 0 || x.toLowerCase() !== a[i - 1].toLowerCase());
    // The full address only feeds the map link. It is never shown or written to the sheet.
    o.mapsUrl = o.collection ? "" : "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(parts.join(", "));
  }
  return [...orders.values()];
}

export function areaText(o: Order, mode: AreaMode): string {
  if (o.collection) return "COLLECTION";
  if (mode === "street") return o.street || o.suburb || o.city;
  if (mode === "city") return o.city;
  if (mode === "suburb") return o.suburb || o.city;
  return o.zip || o.suburb || o.city; // postal code
}

/** Adds a new upload to the day. Orders already on the sheet are left exactly as they were. */
export function mergeBatch(batches: Batch[], incoming: Order[], fileName: string, at = new Date().toISOString()) {
  const have = new Set(batches.flatMap(b => b.orders.map(o => o.order)));
  const fresh = incoming.filter(o => !have.has(o.order));
  const skipped = incoming.length - fresh.length;
  const next = fresh.length ? [...batches, { id: at + fileName, at, fileName, orders: fresh, skipped }] : batches;
  return { batches: next, added: fresh.length, skipped };
}

/* ---------- reading the template ---------- */
export function readTemplate(buf: ArrayBuffer): Template {
  const wb = XLSX.read(buf);
  const s1 = wb.Sheets[wb.SheetNames[0]];
  const headers: Record<string, string> = {};
  for (const key of Object.keys(s1)) {
    const m = /^([A-Z]+)3$/.exec(key);
    if (m && s1[key].v != null && String(s1[key].v).trim()) headers[m[1]] = String(s1[key].v).trim();
  }
  const mapping = new Map<string, string>();
  const ms = wb.Sheets["mapping"];
  if (ms) for (const r of XLSX.utils.sheet_to_json<string[]>(ms, { header: 1, defval: "" }).slice(1))
    if (r[0] && r[1]) mapping.set(norm(String(r[0])), String(r[1]).trim());

  const seen = new Map<string, Set<string>>();
  for (const [title, h] of mapping) {
    const f = familyOf(title);
    if (!seen.has(f)) seen.set(f, new Set());
    seen.get(f)!.add(h);
  }
  const families = new Map<string, string>();
  for (const [f, hs] of seen) if (hs.size === 1) families.set(f, [...hs][0]);
  return { buf, headers, mapping, families };
}

/* ---------- title -> column ---------- */
function resolve(title: string, t: Template, saved: Record<string, string>, item?: Item, identifierRules: Record<string, string> = {}): { header?: string; how: Line["how"] } {
  const byId = (item?.variantId && identifierRules[item.variantId]) || (item?.productId && identifierRules[item.productId]) || (item?.sku && identifierRules[item.sku.toLowerCase()]);
  if (byId) return { header: byId, how: "saved" };
  const n = norm(title);
  // Database-backed catalog choices override the workbook's seed mapping.
  if (saved[n]) return { header: saved[n], how: "saved" };
  const exact = t.mapping.get(n);
  if (exact) return { header: exact, how: "template" };
  // Shopify appends " - Variant" to the product title: use the longest mapped title that is a prefix.
  let best: string | undefined, len = 0;
  for (const [k, v] of t.mapping) if (n.startsWith(k + " - ") && k.length > len) { best = v; len = k.length; }
  if (best) return { header: best, how: "template" };
  // A new size/variant of a product the template already knows (all its variants sit in one column).
  const fam = t.families.get(familyOf(title));
  if (fam) return { header: fam, how: "family" };
  return { how: "none" };
}

/** The sheet has two NOR SALMON columns: the first sits in the fresh block, the second in the frozen block. */
function columnFor(header: string, title: string, t: Template): string | undefined {
  const cols = Object.entries(t.headers).filter(([, h]) => norm(h) === norm(header)).map(([c]) => c);
  if (!cols.length) return undefined;
  if (cols.length === 1) return cols[0];
  return /fresh/i.test(title) ? cols[0] : cols[cols.length - 1];
}

/** Whole numbers print as 2, entrée orders print as 1e, a mix prints as 2+1e. */
export function show(q: number, e: number): number | string {
  if (q && e) return `${q}+${e}e`;
  return e ? `${e}e` : q;
}

function productDetails(title: string): string {
  const text = title.split("|").slice(1).join(" ").toUpperCase();
  const found = [
    ["FRESH", /\bFRESH\b/],
    ["FROZEN", /\bFROZEN\b/],
    ["PREMIUM", /\bPREMIUM\b/],
    ["SKIN PACK", /\bSKIN\s*PACK\b/],
    ["FILLET", /\bFILLETS?\b/],
    ["PORTION", /\bPORTIONS?\b/],
    ["LIVE", /\bLIVE\b/],
  ].filter(([, re]) => (re as RegExp).test(text)).map(([label]) => label as string);
  return [...new Set(found)].join(" · ");
}

type DynamicBucket = "FRESH" | "LIVE" | "FROZEN" | "PRAWNS" | "PREM" | "SKIN" | "MEAT" | "JAP";
const DYNAMIC_SLOTS: Record<DynamicBucket, string[]> = {
  FRESH: ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"],
  LIVE: ["O", "P", "Q"],
  FROZEN: ["R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI"],
  PRAWNS: ["AJ", "AK", "AL", "AM", "AN", "AO"],
  PREM: ["AP", "AQ", "AR", "AS", "AT"],
  SKIN: ["AU", "AV", "AW", "AX"],
  MEAT: ["AY", "AZ", "BA", "BB"],
  JAP: ["BC", "BD", "BE", "BF"],
};

function categoryFor(title: string): DynamicBucket | undefined {
  const text = title.toUpperCase();
  // Frozen status on seafood titles takes precedence over secondary JAP/product tags.
  if (/\bSUPER\s+FROZEN\b/.test(text) && /\bTUNA\b/.test(text)) return "FROZEN";
  if (/\b(TROUT|CRAYFISH|SMOKED\s+TUNA|SPRING\s+ROLLS?)\b/.test(text)) return "FROZEN";
  if (/\bPRAWNS?\b/.test(text)) return "PRAWNS";
  // Keep product forms in their own sections, even when their titles also say fresh or frozen.
  if (/\bPREMIUM\s+(?:PORTION|FILLET)\s+RANGE\b|\bPREMIUM\s+PACK\b|\bPREM\s+(?:PORTION|FILLET|PACK)\b/.test(text)) return "PREM";
  if (/\bSKIN\s*PACK\b/.test(text)) return "SKIN";
  // Seafood sold as tail meat stays seafood; MEAT is for cured meat products.
  if (/\b(PRAWN|CRAB|LOBSTER|MUSSEL|OYSTER|SCALLOP|SQUID|OCTOPUS)\b.*\bMEAT\b/.test(text)) return undefined;
  if (/\bCURED\s*MEAT\b|\bSAUSAGE\b|\bSALAMI\b|\bBACON\b|\bHAM\b|\bPASTRAMI\b|\bVENISON\s+(?:MINCE|BURGER|BOEREWORS)\b/.test(text)) return "MEAT";
  if (/\bJAPANESE\b|\bSUSHI\b|\bSASHIMI\b|\bNORI\b|\bWASABI\b|\bMISO\b|\bRICE\s+VINEGAR\b/.test(text)) return "JAP";
  return undefined;
}
function isFishProduct(title: string): boolean {
  return /\b(FISH|FILLET|STEAK|SALMON|TUNA|HAKE|KINGKLIP|YELLOWTAIL|SNOEK|SOLE|TROUT|SARDINES?|MARLIN|MOONFISH|DORADO|STUMPNOSE|KABELJOU|BASS|GURNARD|SAILFISH|BUTTERFISH|MONKFISH|LOBSTERS?|LANGOUSTINES?|SCAMPI|SQUID|OCTOPUS|SCALLOPS?|CRABS?|OYSTERS?|MUSSELS?|ABALONE)\b/i.test(title);
}

function dynamicBucket(title: string): DynamicBucket | undefined {
  const text = title.toUpperCase();
  const fresh = /\bFRESH\b/.test(text);
  const frozen = /\bFROZEN\b/.test(text);
  const live = /\bLIVE\b/.test(text);
  const fish = isFishProduct(title);
  // The three live products on the new template are Fresh Oysters, Mussels and Abalone.
  if ((fresh || live) && /\b(OYSTERS?|MUSSELS?|ABALONE)\b/.test(text)) return "LIVE";
  // A Fresh tuna sushi block is a fresh-fish item, not a JAP-section product.
  if (fish && fresh && /\bSUSHI\s*BLOCK\b/.test(text)) return "FRESH";
  const special = categoryFor(title);
  if (special) return special;
  // Plain Nor Salmon fillets follow the ordered Fresh/Frozen state.
  if (fish && /\bSALMON\b/.test(text) && (fresh || frozen)) return fresh ? "FRESH" : "FROZEN";
  if (fish && fresh) return "FRESH";
  if (fish && frozen) return "FROZEN";
  return undefined;
}

/** A category destination for catalog products that use the existing automatic section routing. */
export function automaticProductRoute(title: string): { header: string; category: string } | undefined {
  const bucket = dynamicBucket(title);
  return bucket ? { header: categoryHeading(title, bucket), category: bucket } : undefined;
}

function categoryHeading(title: string, bucket: DynamicBucket): string {
  const text = title.toUpperCase();
  if (bucket === "LIVE") {
    if (/\bOYSTERS?\b/.test(text)) return "FRESH OYSTERS";
    if (/\bMUSSELS?\b/.test(text)) return "FRESH MUSSELS";
    return "FRESH ABALONE";
  }
  const base = title.split("|")[0].replace(/\s+/g, " ").trim();
  const state = bucket === "FRESH" ? "FR" : bucket === "FROZEN" ? "FZ"
    : /\bFRESH\b/.test(text) ? "FR" : /\bFROZEN\b/.test(text) ? "FZ" : "";
  const category = ["PREM", "SKIN", "MEAT", "JAP"].includes(bucket) ? bucket : "";
  const tags = [state, category].filter(Boolean).join("/");
  const suffix = tags ? ` · ${tags}` : "";
  const max = 26;
  const room = Math.max(8, max - suffix.length);
  const shortBase = base.length > room ? `${base.slice(0, room - 1).trimEnd()}…` : base;
  return `${shortBase}${suffix}`;
}
const routeTitle = (line: Pick<Line, "title" | "variant">) => [line.title, line.variant].filter(Boolean).join(" | ");
const dynamicKey = (title: string, bucket: DynamicBucket) => `${bucket}|${norm(categoryHeading(title, bucket))}`;
function allocateDynamic(page: Placed[], t?: Template) {
  const columns = new Map<string, string>();
  const headings = new Map<string, string>();
  const overflow = new Set<string>();
  const next: Partial<Record<DynamicBucket, number>> = {};
  for (const p of page) for (const line of p.lines) {
    const title = routeTitle(line);
    const bucket = dynamicBucket(title);
    if (!bucket) continue;
    const label = categoryHeading(title, bucket);
    const key = dynamicKey(title, bucket);
    if (columns.has(key) || overflow.has(key)) continue;
    const templateColumn = t && Object.entries(t.headers).find(([, header]) => norm(header) === norm(label))?.[0];
    if (templateColumn) {
      columns.set(key, templateColumn);
      continue;
    }
    const index = next[bucket] || 0;
    const available = t ? DYNAMIC_SLOTS[bucket].filter(col => !t.headers[col]) : DYNAMIC_SLOTS[bucket];
    const col = available[index];
    next[bucket] = index + 1;
    if (col) { columns.set(key, col); headings.set(col, label); }
    else overflow.add(key);
  }
  return { columns, headings, overflow };
}
function formatQuantities(lines: Pick<Line, "qty" | "entree" | "size">[]): number | string {
  const totals: Record<string, number> = {};
  for (const line of lines) {
    // Entrée is its own marker; don't append a size to it (1e, never 1se).
    const key = line.entree ? "e" : (line.size || "").toLowerCase();
    totals[key] = (totals[key] || 0) + line.qty;
  }
  const order = ["", "s", "m", "l", "xl", "xxl", "xxxl", "xxxxl", "xxxxxl", "e"];
  const keys = Object.keys(totals).sort((a, b) => order.indexOf(a) - order.indexOf(b));
  if (keys.length === 1 && keys[0] === "") return totals[""];
  return keys.map(k => `${totals[k]}${k}`).join(", ");
}
export function place(orders: Order[], t: Template, saved: Record<string, string> = {}, areaMode: AreaMode = "zip", identifierRules: Record<string, string> = {}): Placed[] {
  return orders.map(order => {
    const sums: Record<string, Line[]> = {};
    const lines: Line[] = [];
    for (const it of order.items) {
      let r = resolve(it.title, t, saved, it, identifierRules);
      // "IGNORE" only means the template has no column for it, so a choice made in the app may fill it in.
      const choice = saved[norm(it.title)];
      if (r.header?.toUpperCase() === "IGNORE" && choice && choice.toUpperCase() !== "IGNORE") r = { header: choice, how: "saved" };
      const line: Line = { title: it.title, variant: it.variant, qty: it.qty, entree: isEntree(routeTitle({ title: it.title, variant: it.variant })), size: sizeFrom(routeTitle({ title: it.title, variant: it.variant })), how: r.how, header: r.header };
      const bucket = dynamicBucket(routeTitle(line));
      const col = r.header && r.header.toUpperCase() !== "IGNORE" ? columnFor(r.header, it.title, t) : undefined;
      if (col) {
        const grouped = (sums[col] ||= []);
        grouped.push(line);
      } else if (r.header?.toUpperCase() === "ADD" && bucket) {
        line.how = "automatic";
        line.header = categoryHeading(routeTitle(line), bucket);
        line.spare = spareLabel(it.title);
      } else if (r.header?.toUpperCase() === "ADD") {
        line.header = "ADD"; line.spare = spareLabel(it.title); line.how = "none";
      } else if (isNonProductTitle(routeTitle(line))) {
        line.ignored = true; line.header = "IGNORE";
      } else if (bucket) {
        line.how = "automatic";
        line.header = categoryHeading(routeTitle(line), bucket);
        line.spare = spareLabel(it.title); // used only if this section runs out of template columns
      } else {
        line.spare = spareLabel(it.title); // no column of its own: add it in a spare column
        if (!r.header) line.how = "none"; else if (r.header.toUpperCase() !== "IGNORE") line.how = "none";
      }
      lines.push(line);
    }
    const cells: Record<string, number | string> = {};
    for (const [c, lines] of Object.entries(sums)) cells[c] = formatQuantities(lines);
    return {
      order: { ...order, area: areaText(order, areaMode) }, cells, lines,
      spare: lines.filter(l => l.spare), unlisted: lines.filter(l => l.how === "none"),
    };
  });
}

/** Which spare column each extra product gets on one page: first come, first served. */
export function assignSpare(page: Placed[]) {
  const map: Record<string, string> = {};
  const overflow: string[] = [];
  const dynamic = allocateDynamic(page);
  for (const p of page) for (const l of p.spare) {
    const title = routeTitle(l);
    const bucket = dynamicBucket(title);
    if (bucket && dynamic.columns.has(dynamicKey(title, bucket))) continue;
    const label = l.spare || spareLabel(l.title);
    if (map[label] || overflow.includes(label)) continue;
    const free = SPARE_COLUMNS[Object.keys(map).length];
    if (free) map[label] = free; else overflow.push(label);
  }
  return { map, overflow };
}
/* ---------- writing into the template without touching anything else ---------- */
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export function setCell(xml: string, ref: string, value: string | number): string {
  const re = new RegExp(`<((?:[A-Za-z_][\\w.-]*:)?c) r="${ref}"((?:\\s+[A-Za-z:]+="[^"]*")*)\\s*(?:/>|>[\\s\\S]*?</(?:[A-Za-z_][\\w.-]*:)?c>)`);
  const m = re.exec(xml);
  const makeCell = (tag: string, attrs: string) => {
    const prefix = tag.includes(":") ? `${tag.split(":")[0]}:` : "";
    const cleanAttrs = attrs.replace(/\s+t="[^"]*"/, "");
    return typeof value === "number"
      ? `<${tag} r="${ref}"${cleanAttrs}><${prefix}v>${value}</${prefix}v></${tag}>`
      : `<${tag} r="${ref}"${cleanAttrs} t="inlineStr"><${prefix}is><${prefix}t xml:space="preserve">${esc(value)}</${prefix}t></${prefix}is></${tag}>`;
  };
  if (m) return xml.replace(re, () => makeCell(m[1], m[2]));

  // Some template cells (including the first order cell B4) are intentionally
  // blank and omitted from the worksheet XML. Add them in-place so exports work.
  const cellRef = /^([A-Z]+)(\d+)$/.exec(ref);
  if (!cellRef) throw new Error(`Invalid template cell reference: ${ref}`);
  const [, column, rowNumber] = cellRef;
  const rowRe = new RegExp(`(<row\\b[^>]*\\br="${rowNumber}"[^>]*>)([\\s\\S]*?)(</row>)`);
  const row = rowRe.exec(xml);
  if (!row) throw new Error(`Template row ${rowNumber} not found for cell ${ref}`);

  const columnNumber = colNum(column);
  const existingCells = [...row[2].matchAll(/<((?:[A-Za-z_][\w.-]*:)?c)\b([^>]*\br="([A-Z]+)\d+")[^>]*\/?\s*>/g)];
  const insertBefore = existingCells.find(cell => colNum(cell[3]) > columnNumber);
  // Reuse the style of this column's nearest populated data cell when available.
  const styled = [...xml.matchAll(new RegExp(`<c\\b([^>]*\\br="${column}(\\d+)"[^>]*\\bs="(\\d+)"[^>]*)>`, "g"))]
    .filter(cell => Number(cell[2]) >= 4)
    .sort((a, b) => Math.abs(Number(a[2]) - Number(rowNumber)) - Math.abs(Number(b[2]) - Number(rowNumber)))[0];
  const attrs = styled ? ` s="${styled[3]}"` : "";
  const newCell = makeCell("c", attrs);
  const body = insertBefore ? row[2].slice(0, insertBefore.index) + newCell + row[2].slice(insertBefore.index) : row[2] + newCell;
  return xml.slice(0, row.index) + row[1] + body + row[3] + xml.slice(row.index + row[0].length);
}

export async function fillTemplate(t: Template, page: Placed[], opts: { date: string; pageNo: number; pageCount: number }): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(t.buf, { createFolders: false });
  const wbXml = await zip.file("xl/workbook.xml")!.async("string");
  const rid = /<(?:[A-Za-z_][\w.-]*:)?sheet\b[^>]*r:id="([^"]+)"/.exec(wbXml)![1];
  const rels = await zip.file("xl/_rels/workbook.xml.rels")!.async("string");
  const target = new RegExp(`<Relationship [^>]*Id="${rid}"[^>]*>`).exec(rels)![0];
  const path = "xl/" + /Target="([^"]+)"/.exec(target)![1].replace(/^\/?(xl\/)?/, "");
  let xml = await zip.file(path)!.async("string");
  const widenColumn = (sheet: string, column: string, width: number) => {
    const number = colNum(column);
    return sheet.replace(/<col\b[^>]*\/>/g, tag => {
      const min = Number(/\smin="(\d+)"/.exec(tag)?.[1] || 0);
      const max = Number(/\smax="(\d+)"/.exec(tag)?.[1] || 0);
      const oldWidth = Number(/\swidth="([\d.]+)"/.exec(tag)?.[1] || 0);
      if (number < min || number > max || oldWidth >= width) return tag;
      const attrs = tag.slice(4, -2);
      const make = (lo: number, hi: number, w: number) => `<col${attrs.replace(/\smin="\d+"/, ` min="${lo}"`).replace(/\smax="\d+"/, ` max="${hi}"`).replace(/\swidth="[\d.]+"/, ` width="${w}"`)} />`;
      const pieces: string[] = [];
      if (min < number) pieces.push(make(min, number - 1, oldWidth));
      pieces.push(make(number, number, width));
      if (number < max) pieces.push(make(number + 1, max, oldWidth));
      return pieces.join("");
    });
  };
  const dynamic = allocateDynamic(page, t);
  const spare = assignSpare(page);
  xml = setCell(xml, "C1", opts.date);
  xml = setCell(xml, "G1", `PAGE:  ${opts.pageNo}  OF  ${opts.pageCount}`);

  const allDynamicCols = Object.values(DYNAMIC_SLOTS).flat();
  for (const col of allDynamicCols) if (!t.headers[col]) xml = setCell(xml, `${col}3`, "");

  for (const [col, label] of dynamic.headings) xml = setCell(xml, `${col}3`, label);

  page.forEach((p, i) => {
    const r = FIRST_ROW + i;
    const n = p.order.order.replace(/^#/, "");
    xml = setCell(xml, `B${r}`, /^\d+$/.test(n) ? Number(n) : n);
    if (p.order.area) xml = setCell(xml, `C${r}`, p.order.area);

    const values = new Map<string, Line[]>();
    for (const line of p.lines) {
      const title = routeTitle(line);
      const bucket = line.how === "automatic" ? dynamicBucket(title) : undefined;
      if (bucket) {
        const col = dynamic.columns.get(dynamicKey(title, bucket));
        if (col) {
          const list = values.get(col) || [];
          list.push(line); values.set(col, list);
        }
      } else if (!line.spare && !line.ignored && line.header && line.header.toUpperCase() !== "IGNORE") {
        const col = columnFor(line.header, line.title, t);
        if (col) {
          const list = values.get(col) || [];
          list.push(line); values.set(col, list);
        }
      }
    }
    for (const [col, lines] of values) {
      xml = widenColumn(xml, col, 4);
      xml = setCell(xml, `${col}${r}`, formatQuantities(lines));
    }

    const overflow: string[] = [];
    for (const label of Object.keys(spare.map)) {
      const lines = p.spare.filter(l => {
        if (l.spare !== label) return false;
        const bucket = dynamicBucket(routeTitle(l));
        return !bucket || !dynamic.columns.has(dynamicKey(routeTitle(l), bucket));
      });
      if (lines.length) xml = setCell(xml, `${spare.map[label]}${r}`, formatQuantities(lines));
    }
    for (const label of spare.overflow) {
      const lines = p.spare.filter(l => {
        if (l.spare !== label) return false;
        const bucket = dynamicBucket(routeTitle(l));
        return !bucket || !dynamic.columns.has(dynamicKey(routeTitle(l), bucket));
      });
      if (lines.length) overflow.push(`${label} ${formatQuantities(lines)}`);
    }
    if (overflow.length) xml = setCell(xml, `${OTHER_COLUMN}${r}`, "OTHER: " + overflow.join("; "));
  });
  for (const [label, col] of Object.entries(spare.map)) xml = setCell(xml, `${col}3`, label);
  zip.file(path, xml);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Build one Excel workbook with a worksheet for each 29-order delivery page. */
export async function fillWorkbook(t: Template, pages: Placed[][], date: string): Promise<Uint8Array> {
  if (!pages.length) throw new Error("There are no order pages to export.");
  const rendered: Uint8Array[] = [];
  for (let i = 0; i < pages.length; i++) {
    rendered.push(await fillTemplate(t, pages[i], { date, pageNo: i + 1, pageCount: pages.length }));
  }

  const workbook = await JSZip.loadAsync(rendered[0]);
  let workbookXml = await workbook.file("xl/workbook.xml")!.async("string");
  let relationships = await workbook.file("xl/_rels/workbook.xml.rels")!.async("string");
  let contentTypes = await workbook.file("[Content_Types].xml")!.async("string");
  workbookXml = workbookXml.replace(/(<(?:x:)?sheet\b[^>]*\bname=")[^"]*(")/, "$1Sheet 1$2");

  for (let i = 1; i < rendered.length; i++) {
    const sheetNo = i + 1;
    const sheetPath = `xl/worksheets/sheet${sheetNo}.xml`;
    const pageZip = await JSZip.loadAsync(rendered[i]);
    const sheetXml = await pageZip.file("xl/worksheets/sheet1.xml")!.async("string");
    const relationshipId = `GreenfishSheet${sheetNo}`;
    workbook.file(sheetPath, sheetXml);
    workbookXml = workbookXml.replace(/<\/x:sheets>/, `<x:sheet name="Sheet ${sheetNo}" sheetId="${sheetNo}" r:id="${relationshipId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" /></x:sheets>`);
    relationships = relationships.replace(/<\/Relationships>/, `<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet${sheetNo}.xml" Id="${relationshipId}" /></Relationships>`);
    contentTypes = contentTypes.replace(/<\/Types>/, `<Override PartName="/${sheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" /></Types>`);
  }

  workbook.file("xl/workbook.xml", workbookXml);
  workbook.file("xl/_rels/workbook.xml.rels", relationships);
  workbook.file("[Content_Types].xml", contentTypes);
  return workbook.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
const colNum = (l: string) => l.split("").reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);

/** A compact view of one sheet: only the products that were actually ordered become columns. */
export function compactTable(t: Template, page: Placed[]) {
  const spare = assignSpare(page);
  const dynamic = allocateDynamic(page, t);
  const cols = new Map<string, string>(); // column letter -> product name
  for (const p of page) for (const c of Object.keys(p.cells)) cols.set(c, t.headers[c] || c);
  for (const [col, label] of dynamic.headings) cols.set(col, label);
  for (const [label, letter] of Object.entries(spare.map)) cols.set(letter, label);
  const letters = [...cols.keys()].sort((a, b) => colNum(a) - colNum(b));
  const rows = page.map(p => {
    const values: Record<string, number | string> = { ...p.cells };
    const dynamicLines = new Map<string, Line[]>();
    for (const l of p.lines) {
      const title = routeTitle(l);
      const bucket = l.how === "automatic" ? dynamicBucket(title) : undefined;
      const col = bucket ? dynamic.columns.get(dynamicKey(title, bucket)) : undefined;
      if (col) (dynamicLines.get(col) || (dynamicLines.set(col, []), dynamicLines.get(col)!)).push(l);
    }
    for (const [col, lines] of dynamicLines) values[col] = formatQuantities(lines);
    const over: string[] = [];
    for (const l of p.spare) {
      const title = routeTitle(l);
      const bucket = dynamicBucket(title);
      if (bucket && dynamic.columns.has(dynamicKey(title, bucket))) continue;
      const label = l.spare || spareLabel(l.title);
      const lines = p.spare.filter(x => {
        const xTitle = routeTitle(x);
        const xBucket = dynamicBucket(xTitle);
        return (x.spare || spareLabel(x.title)) === label && (!xBucket || !dynamic.columns.has(dynamicKey(xTitle, xBucket)));
      });
      if (spare.map[label]) values[spare.map[label]] = formatQuantities(lines);
      else if (!over.some(x => x.startsWith(`${label} `))) over.push(`${label} ${formatQuantities(lines)}`);
    }
    return { placed: p, values, over };
  });
  return { letters, names: cols, rows, hasOver: rows.some(r => r.over.length > 0) };
}

export const paginate = <T,>(a: T[]) => {
  const pages: T[][] = [];
  for (let i = 0; i < a.length; i += ROWS_PER_PAGE) pages.push(a.slice(i, i + ROWS_PER_PAGE));
  return pages.length ? pages : [[]];
};












