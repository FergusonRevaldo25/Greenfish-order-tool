import { createHash } from "node:crypto";
import { db, requireAdmin } from "@/lib/server/supabase";
import { isNonProductTitle, norm } from "@/lib/greenfish";

export const runtime = "nodejs";

type CatalogProduct = { id: string; shopify_product_id: string | null; canonical_name: string; normalized_name: string; status: string; product_variants: any[]; product_aliases: any[] };

export async function GET(req: Request) {
  try {
    requireAdmin(req);
    const date = new URL(req.url).searchParams.get("date");
    if (!date) return Response.json({ error: "date is required" }, { status: 400 });
    const orders = await db<any[]>(`orders?select=*,order_lines(*,products(shopify_product_id,canonical_name,status,template_header),product_variants(shopify_variant_id,size_label,sku)),imports(id,file_name,imported_at)&sheet_date=eq.${date}&order=created_at.asc`);
    return Response.json({ orders });
  } catch (e) { const message = String(e); return Response.json({ error: message }, { status: message.includes("Unauthorized") ? 401 : 503 }); }
}

export async function DELETE(req: Request) {
  try {
    requireAdmin(req);
    const params = new URL(req.url).searchParams;
    const date = params.get("date") || "";
    const importId = params.get("importId") || "";
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(importId)) {
      return Response.json({ error: "A valid sheet date and upload are required." }, { status: 400 });
    }
    const imports = await db<{ id: string; status: string }[]>(`imports?select=id,status&sheet_date=eq.${date}&id=eq.${encodeURIComponent(importId)}`);
    if (!imports.length) return Response.json({ error: "This upload was not found on the selected sheet." }, { status: 404 });
    if (imports[0].status !== "complete") return Response.json({ error: "This upload is still being processed. Try again shortly." }, { status: 409 });

    const removed = await db<{ id: string }[]>(`orders?select=id&import_id=eq.${encodeURIComponent(importId)}`, {
      method: "DELETE", headers: { Prefer: "return=representation" },
    });
    await db(`imports?id=eq.${encodeURIComponent(importId)}`, { method: "DELETE", headers: { Prefer: "return=minimal" } });
    return Response.json({ removed: removed.length });
  } catch (e) { const message = String(e); return Response.json({ error: message }, { status: message.includes("Unauthorized") ? 401 : 503 }); }
}

export async function POST(req: Request) {
  try {
    requireAdmin(req);
    const { fileName, sheetDate, orders } = await req.json();
    if (!fileName || !/^\d{4}-\d{2}-\d{2}$/.test(sheetDate) || !Array.isArray(orders)) return Response.json({ error: "Invalid upload payload" }, { status: 400 });
    const hash = createHash("sha256").update(JSON.stringify({ sheetDate, orders })).digest("hex");
    const [catalog, imports] = await Promise.all([
      db<CatalogProduct[]>("products?select=id,shopify_product_id,canonical_name,normalized_name,status,product_variants(*),product_aliases(*)"),
      db<any[]>(`imports?select=id,status&content_hash=eq.${hash}`),
    ]);
    if (imports[0]?.status === "complete") return Response.json({ added: 0, skipped: orders.length, duplicate: true });
    const nameMap = new Map<string, CatalogProduct>();
    const idMap = new Map<string, CatalogProduct>();
    const skuMap = new Map<string, { product: CatalogProduct; variant: any }>();
    for (const p of catalog) {
      nameMap.set(p.normalized_name, p);
      if (p.shopify_product_id) idMap.set(p.shopify_product_id, p);
      for (const a of p.product_aliases || []) nameMap.set(a.normalized_alias, p);
      for (const v of p.product_variants || []) {
        if (v.shopify_variant_id) idMap.set(v.shopify_variant_id, p);
        if (v.sku) skuMap.set(v.sku.toLowerCase(), { product: p, variant: v });
      }
    }
    let importId = imports[0]?.id;
    if (importId) {
      await db(`orders?import_id=eq.${encodeURIComponent(importId)}`, { method: "DELETE", headers: { Prefer: "return=minimal" } });
      await db(`imports?id=eq.${encodeURIComponent(importId)}`, { method: "PATCH", headers: { Prefer: "return=minimal" }, body: JSON.stringify({ status: "processing", file_name: fileName }) });
    } else {
      const importRows = await db<any[]>("imports?select=id", {
        method: "POST", headers: { Prefer: "return=representation" },
        body: JSON.stringify({ content_hash: hash, file_name: fileName, sheet_date: sheetDate, order_count: orders.length, line_count: orders.reduce((n: number, o: any) => n + (o.items?.length || 0), 0), status: "processing" }),
      });
      importId = importRows[0].id;
    }
    let added = 0, skipped = 0;
    for (const order of orders) {
      const existing = await db<any[]>(`orders?select=id&sheet_date=eq.${sheetDate}&order_number=eq.${encodeURIComponent(order.order)}`);
      if (existing.length) { skipped++; continue; }
      const orderRows = await db<any[]>("orders?select=id", {
        method: "POST", headers: { Prefer: "return=representation" },
        body: JSON.stringify({ shopify_order_id: order.shopifyOrderId || null, order_number: order.order, import_id: importId, sheet_date: sheetDate, collection: order.collection, shipping: { area: order.area, street: order.street, suburb: order.suburb, city: order.city, province: order.province, zip: order.zip, customer: order.customer, mapsUrl: order.mapsUrl, method: order.method } }),
      });
      for (const [index, item] of (order.items || []).entries()) {
        const title = String(item.title || "").trim();
        const normalized = norm(title);
        let product = (item.productId && idMap.get(String(item.productId))) || (item.variantId && idMap.get(String(item.variantId))) || (item.sku && skuMap.get(String(item.sku).toLowerCase())?.product) || nameMap.get(normalized);
        let variant = item.variantId ? product?.product_variants?.find((v: any) => v.shopify_variant_id === String(item.variantId)) : undefined;
        if (!product && isNonProductTitle(title)) continue;
        if (!product && title) {
          const productRows = await db<CatalogProduct[]>("products?select=id,shopify_product_id,canonical_name,normalized_name,status,product_variants(*),product_aliases(*)&on_conflict=normalized_name", {
            method: "POST", headers: { Prefer: "resolution=merge-duplicates,return=representation" },
            body: JSON.stringify({ shopify_product_id: item.productId || null, handle: null, canonical_name: title, normalized_name: normalized, status: "unmapped", active: true }),
          });
          product = productRows[0];
          if (product) nameMap.set(normalized, product);
        }
        if (!product) continue;
        if (product.status === "excluded") continue;
        if (item.productId && !product.shopify_product_id) {
          await db(`products?id=eq.${encodeURIComponent(product.id)}`, { method: "PATCH", headers: { Prefer: "return=minimal" }, body: JSON.stringify({ shopify_product_id: String(item.productId), updated_at: new Date().toISOString() }) });
          product.shopify_product_id = String(item.productId);
          idMap.set(String(item.productId), product);
        }
        variant ||= (item.sku && product.product_variants?.find((v: any) => String(v.sku || "").toLowerCase() === String(item.sku).toLowerCase()));
        if (!variant && (item.variantId || item.sku)) {
          const conflict = item.variantId ? "shopify_variant_id" : "product_id,sku";
          const rows = await db<any[]>(`product_variants?on_conflict=${conflict}&select=*`, {
            method: "POST",
            headers: { Prefer: item.variantId ? "resolution=merge-duplicates,return=representation" : "resolution=merge-duplicates,return=representation" },
            body: JSON.stringify({ shopify_variant_id: item.variantId || null, product_id: product.id, size_label: item.variant || null, sku: item.sku || null }),
          });
          variant = rows[0];
        }
        await db("order_lines", {
          method: "POST", headers: { Prefer: "return=minimal" },
          body: JSON.stringify({ order_id: orderRows[0].id, shopify_line_id: item.lineId || null, product_id: product.id, variant_id: variant?.id || null, original_title: title, variant_label: item.variant || variant?.size_label || null, quantity: item.qty, position: index }),
        });
      }
      added++;
    }
    await db(`imports?id=eq.${encodeURIComponent(importId)}`, { method: "PATCH", headers: { Prefer: "return=minimal" }, body: JSON.stringify({ status: "complete" }) });
    return Response.json({ added, skipped, duplicate: false });
  } catch (e) { const message = String(e); return Response.json({ error: message }, { status: message.includes("Unauthorized") ? 401 : 503 }); }
}
