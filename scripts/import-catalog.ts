import fs from "node:fs";
import path from "node:path";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { automaticProductRoute, isNonProductTitle, norm } from "../lib/greenfish";

async function main() {
const input = process.argv[2];
if (!input) throw new Error("Usage: npm run catalog:import -- path/to/products_export.csv");
const envFile = path.resolve(".env.local");
if (fs.existsSync(envFile)) for (const line of fs.readFileSync(envFile, "utf8").split(/\r?\n/)) {
  const match = /^\s*(SUPABASE_URL|SUPABASE_SECRET_KEY|SUPABASE_SERVICE_ROLE_KEY)\s*=\s*(.*)\s*$/.exec(line);
  if (match && !process.env[match[1]]) process.env[match[1]] = match[2].replace(/^['"]|['"]$/g, "");
}
const url = process.env.SUPABASE_URL?.replace(/\/$/, "");
const key = process.env.SUPABASE_SECRET_KEY || process.env.SUPABASE_SERVICE_ROLE_KEY;
if (!url || !key) throw new Error("Set SUPABASE_URL and SUPABASE_SECRET_KEY in .env.local first.");

const raw = fs.readFileSync(input, "utf8");
const rows = Papa.parse<Record<string, string>>(raw, { header: true, skipEmptyLines: true }).data;
const workbook = XLSX.readFile("public/template.xlsx");
const mapSheet = workbook.Sheets.mapping;
if (!mapSheet) throw new Error("public/template.xlsx must include a mapping sheet.");
const mapping = new Map<string, string>();
for (const row of XLSX.utils.sheet_to_json<any[]>(mapSheet, { header: 1, defval: "" }).slice(1))
  if (row[0] && row[1]) mapping.set(norm(String(row[0])), String(row[1]).trim());

const products = new Map<string, any>();
const variants = new Map<string, { handle: string; sku: string; label: string | null; options: Record<string, string> }>();
let currentHandle = "";
for (const row of rows) {
  const handle = String(row.Handle || currentHandle).trim();
  if (row.Handle) currentHandle = String(row.Handle).trim();
  const title = String(row.Title || "").trim();
  if (row.Handle && title) {
    const mapped = mapping.get(norm(title));
    const excluded = isNonProductTitle(title);
    const explicitHeader = mapped && mapped.toUpperCase() !== "IGNORE" ? mapped : undefined;
    const automatic = explicitHeader ? undefined : automaticProductRoute(title);
    const header = explicitHeader || automatic?.header || null;
    products.set(handle, {
      handle,
      canonical_name: title,
      normalized_name: norm(title),
      template_header: excluded ? null : header,
      category: excluded ? null : automatic?.category || (explicitHeader ? "template" : null),
      status: excluded ? "excluded" : header ? "mapped" : "unmapped",
      active: String(row.Status || "active").toLowerCase() === "active",
    });
  }
  const sku = String(row["Variant SKU"] || "").trim();
  if (handle && sku) {
    const options: Record<string, string> = {};
    for (const n of [1, 2, 3]) {
      const name = String(row[`Option${n} Name`] || "").trim();
      const value = String(row[`Option${n} Value`] || "").trim();
      if (name && value && name.toLowerCase() !== "title") options[name] = value;
    }
    variants.set(`${handle}\u0000${sku}`, { handle, sku, label: Object.values(options).join(" / ") || null, options });
  }
}

async function rest<T>(table: string, body: unknown, conflict: string): Promise<T> {
  const response = await fetch(`${url}/rest/v1/${table}?on_conflict=${encodeURIComponent(conflict)}&select=*`, {
    method: "POST",
    headers: { apikey: key!, ...(key!.startsWith("sb_secret_") ? {} : { Authorization: `Bearer ${key}` }), "Content-Type": "application/json", Prefer: "resolution=merge-duplicates,return=representation" },
    body: JSON.stringify(body),
  });
  const text = await response.text();
  if (!response.ok) throw new Error(`${table}: ${response.status} ${text}`);
  return (text ? JSON.parse(text) : []) as T;
}

const saved: any[] = [];
const values = [...products.values()];
for (let i = 0; i < values.length; i += 100) saved.push(...await rest<any[]>("products", values.slice(i, i + 100), "handle"));
const ids = new Map(saved.map(p => [p.handle, p.id]));
const variantRows = [...variants.values()].flatMap(v => ids.has(v.handle) ? [{ product_id: ids.get(v.handle), sku: v.sku, size_label: v.label, option_values: v.options }] : []);
for (let i = 0; i < variantRows.length; i += 100) await rest("product_variants", variantRows.slice(i, i + 100), "product_id,sku");

const counts = values.reduce((c, p) => { c.total++; c[p.status]++; return c; }, { total: 0, mapped: 0, unmapped: 0, excluded: 0 });
console.log(JSON.stringify({ ...counts, variants: variantRows.length }, null, 2));
}

main().catch(error => {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
});
