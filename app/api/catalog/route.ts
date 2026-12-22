import { db, requireAdmin } from "@/lib/server/supabase";

export const runtime = "nodejs";

export async function GET() {
  try {
    const products = await db<any[]>("products?select=*,product_variants(*),product_aliases(*)&order=canonical_name.asc");
    return Response.json({
      products,
      counts: {
        total: products.length,
        mapped: products.filter(p => p.status === "mapped").length,
        unmapped: products.filter(p => p.status === "unmapped").length,
        excluded: products.filter(p => p.status === "excluded").length,
      },
    });
  } catch (e) { return Response.json({ error: String(e) }, { status: 503 }); }
}

export async function PATCH(req: Request) {
  try {
    requireAdmin(req);
    const { id, status, header, active } = await req.json();
    if (!id || !["mapped", "unmapped", "excluded"].includes(status)) return Response.json({ error: "Invalid product mapping" }, { status: 400 });
    if (status === "mapped" && !header) return Response.json({ error: "A mapped product needs a template header" }, { status: 400 });
    await db(`products?id=eq.${encodeURIComponent(id)}`, {
      method: "PATCH",
      headers: { Prefer: "return=minimal" },
      body: JSON.stringify({ status, template_header: status === "mapped" ? header : null, active: active ?? true, updated_at: new Date().toISOString() }),
    });
    return Response.json({ ok: true });
  } catch (e) { const message = String(e); return Response.json({ error: message }, { status: message.includes("Unauthorized") ? 401 : 400 }); }
}
