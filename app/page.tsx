"use client";
import { useEffect, useMemo, useRef, useState } from "react";
import { Template, Batch, AreaMode, readExport, groupOrders, readTemplate, place, paginate, fillWorkbook, assignSpare, compactTable, norm } from "@/lib/greenfish";

const today = () => new Date().toISOString().slice(0, 10);
const hhmm = (iso: string) => new Date(iso).toLocaleTimeString("en-ZA", { hour: "2-digit", minute: "2-digit" });
type CatalogProduct = { id: string; shopify_product_id?: string | null; canonical_name: string; normalized_name: string; template_header: string | null; status: "mapped" | "unmapped" | "excluded"; active: boolean; product_aliases?: { normalized_alias: string }[]; product_variants?: { id: string; shopify_variant_id?: string | null; sku?: string | null }[] };

export default function Home() {
  const [tpl, setTpl] = useState<Template | null>(null);
  const [batches, setBatches] = useState<Batch[]>([]);
  const [date, setDate] = useState(today());
  const [catalog, setCatalog] = useState<CatalogProduct[]>([]);
  const [catalogLoaded, setCatalogLoaded] = useState(false);
  const [counts, setCounts] = useState({ total: 0, mapped: 0, unmapped: 0, excluded: 0 });
  const [adminToken, setAdminToken] = useState("");
  const [tokenDraft, setTokenDraft] = useState("");
  const [connecting, setConnecting] = useState(false);
  const [areaMode, setAreaMode] = useState<AreaMode>("zip");
  const [uploading, setUploading] = useState(false);
  const [uploadStage, setUploadStage] = useState("");
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");
  const [over, setOver] = useState(false);
  const [view, setView] = useState<"table" | "cards" | "unmapped">("table");
  const [previewPage, setPreviewPage] = useState(0);
  const [onlyPopulated, setOnlyPopulated] = useState(false);
  const [unmappedSearch, setUnmappedSearch] = useState("");
  const [dismissStale, setDismissStale] = useState(false);
  const [copied, setCopied] = useState("");
  const [removingBatchId, setRemovingBatchId] = useState("");
  const [deletingBatchId, setDeletingBatchId] = useState("");
  const previousPageCount = useRef(1);

  async function connectAdmin(token: string, remember = true) {
    const cleaned = token.trim();
    if (!cleaned) return;
    setConnecting(true); setError("");
    try {
      const response = await fetch(`/api/orders?date=${date}`, { headers: { "x-greenfish-admin": cleaned }, cache: "no-store" });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || "Could not connect. Check the access token and database setup.");
      if (remember) sessionStorage.setItem("greenfish-admin-token", cleaned);
      setAdminToken(cleaned); setTokenDraft(""); setMessage("");
    } catch (e) {
      sessionStorage.removeItem("greenfish-admin-token");
      setAdminToken(""); setError(e instanceof Error ? e.message : "Could not connect");
    } finally { setConnecting(false); }
  }

  useEffect(() => {
    fetch("/template.xlsx").then(r => r.arrayBuffer()).then(b => setTpl(readTemplate(b)))
      .catch(() => setError("The sheet template could not be loaded. Check that public/template.xlsx exists."));
  }, []);

  useEffect(() => {
    const stored = sessionStorage.getItem("greenfish-admin-token");
    if (stored) void connectAdmin(stored, false);
  }, []);

  const authHeaders: Record<string, string> = adminToken ? { "x-greenfish-admin": adminToken } : {};
  async function refreshCatalog() {
    const response = await fetch("/api/catalog", { cache: "no-store" });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Catalog could not be loaded");
    setCatalog(data.products); setCounts(data.counts); setCatalogLoaded(true);
  }
  async function refreshOrders(day: string) {
    if (!adminToken) return;
    const response = await fetch(`/api/orders?date=${day}`, { headers: authHeaders, cache: "no-store" });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Orders could not be loaded");
    const grouped = new Map<string, Batch>();
    for (const raw of data.orders || []) {
      const imp = raw.imports || {};
      const key = raw.import_id || raw.id;
      let batch = grouped.get(key);
      if (!batch) { batch = { id: key, importId: raw.import_id || undefined, at: imp.imported_at || raw.created_at, fileName: imp.file_name || "Database orders", orders: [], skipped: 0 }; grouped.set(key, batch); }
      const ship = raw.shipping || {};
      batch.orders.push({ order: raw.order_number, area: ship.area || "", items: (raw.order_lines || []).map((line: any) => ({ title: line.original_title, qty: Number(line.quantity), variant: line.variant_label || undefined, productId: line.products?.shopify_product_id || line.product_id, variantId: line.product_variants?.shopify_variant_id || line.variant_id, sku: line.product_variants?.sku })), collection: raw.collection, collectionReason: raw.collection ? "method" : "", method: ship.method || "", street: ship.street || "", suburb: ship.suburb || "", city: ship.city || "", province: ship.province || "", zip: ship.zip || "", customer: ship.customer || "", mapsUrl: ship.mapsUrl || "" });
    }
    setBatches([...grouped.values()]);
  }
  useEffect(() => { refreshCatalog().catch(e => setError(e.message)); }, []);
  useEffect(() => { if (adminToken) refreshOrders(date).catch(e => setError(e.message)); }, [adminToken, date]);
  useEffect(() => {
    if (!adminToken || !catalogLoaded || catalog.length === 0) return;
    const dayRaw = localStorage.getItem("greenfish-day-v1");
    const savedRaw = localStorage.getItem("greenfish-extra-mapping");
    if (!dayRaw && !savedRaw) return;
    void (async () => {
      try {
        const day = dayRaw ? JSON.parse(dayRaw) : null;
        const oldDate = day?.date || date;
        for (const batch of day?.batches || []) {
          const response = await fetch("/api/orders", { method: "POST", headers: { "Content-Type": "application/json", ...authHeaders }, body: JSON.stringify({ fileName: `Legacy browser data: ${batch.fileName || "orders"}`, sheetDate: oldDate, orders: batch.orders || [] }) });
          if (!response.ok) throw new Error((await response.json()).error || "Legacy order migration failed");
        }
        if (savedRaw) {
          const oldSaved = JSON.parse(savedRaw) as Record<string, string>;
          for (const [name, header] of Object.entries(oldSaved)) {
            const product = catalog.find(p => p.normalized_name === norm(name));
            if (!product) continue;
            const status = header.toUpperCase() === "IGNORE" ? "excluded" : "mapped";
            await fetch("/api/catalog", { method: "PATCH", headers: { "Content-Type": "application/json", ...authHeaders }, body: JSON.stringify({ id: product.id, status, header: status === "mapped" ? header : null }) });
          }
        }
        localStorage.removeItem("greenfish-day-v1"); localStorage.removeItem("greenfish-extra-mapping");
        if (day?.date) setDate(day.date);
        await refreshCatalog(); await refreshOrders(oldDate);
      } catch (e) { setError(`Browser data migration stopped: ${e instanceof Error ? e.message : String(e)}`); }
    })();
  }, [adminToken, catalogLoaded, catalog.length]);

  const saved = useMemo(() => {
    const result: Record<string, string> = {};
    for (const p of catalog) {
      const value = !p.active || p.status === "excluded" ? "IGNORE" : p.status === "unmapped" ? "ADD" : p.template_header || "ADD";
      result[p.normalized_name] = value;
      for (const a of p.product_aliases || []) result[a.normalized_alias] = value;
    }
    return result;
  }, [catalog]);
  const identifierRules = useMemo(() => {
    const result: Record<string, string> = {};
    for (const p of catalog) {
      const value = !p.active || p.status === "excluded" ? "IGNORE" : p.status === "unmapped" ? "ADD" : p.template_header || "ADD";
      for (const id of [p.id, p.shopify_product_id]) if (id) result[id] = value;
      for (const v of p.product_variants || []) for (const id of [v.id, v.shopify_variant_id, v.sku?.toLowerCase()]) if (id) result[id] = value;
    }
    return result;
  }, [catalog]);

  const orders = useMemo(() => batches.flatMap(b => b.orders), [batches]);
  const batchOf = useMemo(() => { const m = new Map<string, Batch>(); batches.forEach(b => b.orders.forEach(o => m.set(o.order, b))); return m; }, [batches]);
  const placed = useMemo(() => (tpl ? place(orders, tpl, saved, areaMode, identifierRules) : []), [orders, tpl, saved, areaMode, identifierRules]);
  const pages = useMemo(() => paginate(placed), [placed]);
  useEffect(() => {
    setPreviewPage(current => pages.length > previousPageCount.current ? pages.length - 1 : Math.min(current, pages.length - 1));
    previousPageCount.current = pages.length;
  }, [pages.length]);
  useEffect(() => { setPreviewPage(0); previousPageCount.current = 1; }, [date]);
  const tables = useMemo(() => (tpl ? pages.map(pg => compactTable(tpl, pg)) : []), [tpl, pages]);
  const spares = useMemo(() => pages.map(assignSpare), [pages]);
  const unlisted = useMemo(() => [...new Set(placed.flatMap(p => p.unlisted.map(l => l.title)))], [placed]);
  const options = useMemo(() => tpl ? ["IGNORE", ...Array.from(new Set(Object.values(tpl.headers))).filter(h => !["DELIVERED", "ORDER#", "AREA"].includes(h.toUpperCase()))] : [], [tpl]);
  const collections = placed.filter(p => p.order.collection).length;
  const staleDay = batches.length > 0 && date < today();
  const unmappedProducts = useMemo(() => catalog.filter(p => p.status === "unmapped" && p.active), [catalog]);
  const filteredUnmapped = useMemo(() => {
    const q = norm(unmappedSearch);
    return q ? unmappedProducts.filter(p => norm(p.canonical_name).includes(q)) : unmappedProducts;
  }, [unmappedProducts, unmappedSearch]);

  async function load(f?: File) {
    if (!f || uploading) return;
    setUploading(true); setUploadStage("Reading the order file…");
    setError(""); setMessage("");
    try {
      const incoming = groupOrders(await readExport(f));
      if (!incoming.length) throw new Error("empty");
      if (!adminToken) throw new Error("Enter the admin token to save orders.");
      setUploadStage(`Saving ${incoming.length} orders to the sheet…`);
      const response = await fetch("/api/orders", { method: "POST", headers: { "Content-Type": "application/json", ...authHeaders }, body: JSON.stringify({ fileName: f.name, sheetDate: date, orders: incoming }) });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error || "Upload could not be saved");
      setUploadStage("Loading the updated sheet…");
      await refreshOrders(date); await refreshCatalog();
      setMessage(result.duplicate ? "This exact file was already imported." : `${result.added} new order${result.added === 1 ? "" : "s"} saved${result.skipped ? `; ${result.skipped} already existed` : ""}.`);
    } catch (e) { setError(e instanceof Error ? e.message : "Use a Shopify orders export (CSV or Excel)."); }
    finally { setUploading(false); setUploadStage(""); }
  }
  async function removeBatch(batch: Batch) {
    if (!batch.importId || deletingBatchId) return;
    setDeletingBatchId(batch.id); setError(""); setMessage("");
    try {
      const response = await fetch(`/api/orders?date=${encodeURIComponent(date)}&importId=${encodeURIComponent(batch.importId)}`, { method: "DELETE", headers: authHeaders });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error || "This upload could not be removed.");
      setRemovingBatchId("");
      setMessage(`${result.removed} order${result.removed === 1 ? "" : "s"} from ${batch.fileName} removed from this sheet.`);
      await refreshOrders(date);
    } catch (e) { setError(e instanceof Error ? e.message : "This upload could not be removed."); }
    finally { setDeletingBatchId(""); }
  }
  function newDay() {
    setDate(today()); setMessage("");
  }
  async function assign(title: string, col: string) {
    const product = catalog.find(p => p.normalized_name === norm(title) || (p.product_aliases || []).some(a => a.normalized_alias === norm(title)));
    if (!product) { setError("This product is not in the database yet. Upload its Shopify catalog first."); return; }
    try {
      const status = col.toUpperCase() === "IGNORE" ? "excluded" : col.toUpperCase() === "ADD" ? "unmapped" : "mapped";
      const response = await fetch("/api/catalog", { method: "PATCH", headers: { "Content-Type": "application/json", ...authHeaders }, body: JSON.stringify({ id: product.id, status, header: status === "mapped" ? col : null }) });
      const data = await response.json(); if (!response.ok) throw new Error(data.error || "Mapping could not be saved");
      await refreshCatalog();
    } catch (e) { setError(e instanceof Error ? e.message : "Mapping could not be saved"); }
  }
  const unassign = (k: string) => { const p = catalog.find(x => x.normalized_name === k); if (p) void assign(p.canonical_name, "ADD"); };
  async function copy(url: string, id: string) {
    try { await navigator.clipboard.writeText(url); setCopied(id); setTimeout(() => setCopied(""), 1600); } catch {}
  }
  async function download() {
    if (!tpl || !placed.length) return;
    setError("");
    try {
      const [y, m, d] = date.split("-");
      const file = await fillWorkbook(tpl, pages, `${d}/${m}/${y}`);

      const downloadBlob = (blob: Blob, name: string) => {
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = name;
        document.body.appendChild(a);
        a.click();
        a.remove();
        window.setTimeout(() => URL.revokeObjectURL(url), 60000);
      };

      downloadBlob(
        new Blob([file as BlobPart], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
        `Greenfish daily sales ${date}.xlsx`
      );
    } catch (err) {
      console.error("Greenfish sheet download failed:", err);
      setError("Your orders are saved, but the Excel sheet could not be created. Refresh the page and try Download again. If it still fails, contact your Greenfish admin.");
    }
  }
  return (
    <>
      <header className="appbar">
        <div className="appbar-inner">
          <a className="brand" href="/" aria-label="Greenfish Home">Greenfish Home</a>
          {adminToken && <>
            <label className="top-date">Sheet date<input type="date" value={date} onChange={e => setDate(e.target.value)} /></label>
            <span className={`connection-pill${catalogLoaded ? " connected" : ""}`}><i />{catalogLoaded ? "Catalog connected" : "Connecting"}</span>
            <div className="top-actions">
              <button className="btn" onClick={newDay}>Start a new day</button>
              <button className="btn primary" onClick={download} disabled={!placed.length}>Download filled sheet</button>
              <button className="signout" onClick={() => { sessionStorage.removeItem("greenfish-admin-token"); setAdminToken(""); setBatches([]); }}>Sign out</button>
            </div>
          </>}
        </div>
      </header>

      <main className="wrap">
        {!adminToken ? (
          <section className="auth-card">
            <div className="auth-mark">G</div>
            <div className="auth-content">
              <span className="eyebrow">PRIVATE TEAM ACCESS</span>
              <h2>Open the delivery sheet</h2>
              <p>Enter the simple team access code shared by your Greenfish admin.</p>
              <form className="auth-form" onSubmit={e => { e.preventDefault(); void connectAdmin(tokenDraft); }}>
                <label className="field" htmlFor="admin-token">Team access code
                  <input id="admin-token" type="password" autoComplete="current-password" value={tokenDraft} onChange={e => setTokenDraft(e.target.value)} placeholder="Enter access code" />
                </label>
                <button className="btn primary" type="submit" disabled={connecting || !tokenDraft.trim()}>{connecting ? "Connecting…" : "Continue"}</button>
              </form>
              {error && <div className="error" role="alert">{error}</div>}
              <span className="auth-note">This code is separate from the Supabase credentials and stays in this browser tab.</span>
            </div>
          </section>
        ) : (
        <div className="workspace">
        <section className="toolbar-card">
          <label className={`drop${over ? " over" : ""}${uploading ? " busy" : ""}`} aria-disabled={uploading}
            onDragOver={e => { e.preventDefault(); if (!uploading) setOver(true); }} onDragLeave={() => setOver(false)}
            onDrop={e => { e.preventDefault(); setOver(false); if (!uploading) void load(e.dataTransfer.files[0]); }}>
            <input type="file" accept=".csv,.xlsx,.xls" disabled={uploading} onChange={e => { void load(e.target.files?.[0]); e.target.value = ""; }} />
            <span className={`drop-icon${uploading ? " busy-icon" : ""}`} aria-hidden>{uploading ? "" : "↑"}</span>
            <span className="drop-copy" role={uploading ? "status" : undefined} aria-live="polite"><strong>{uploading ? "Uploading orders…" : batches.length ? "Add the next export" : "Upload Shopify export"}</strong><small>{uploading ? uploadStage : "CSV or Excel · click or drop file"}</small></span>
          </label>
          <label className="field area-field">Area column shows
              <select value={areaMode} onChange={e => setAreaMode(e.target.value as AreaMode)}>
                <option value="zip">Postal code</option>
                <option value="suburb">Suburb (address line 2)</option>
                <option value="city">City</option>
                <option value="street">Street address</option>
              </select>
          </label>
        </section>
        <section className="guide" aria-label="How to use the daily sheet">
          <span className="guide-title">Daily steps</span>
          <span><b>1</b> Upload each Shopify export</span>
          <span><b>2</b> Check Unmapped review if products need a column</span>
          <span><b>3</b> Download the filled sheet when ready</span>
        </section>
        {message && <div className="ok" role="status">{message}</div>}
        {error && <div className="error" role="alert">{error}</div>}

        <section className="kpi-strip" aria-label="Daily and catalog summary">
          <div className="kpi-group"><span className="kpi-label">TODAY&apos;S SHEET</span>
            <div className="kpi-values">
              <div className="kpi"><b>{placed.length}</b><span>orders</span></div>
              <div className="kpi"><b>{placed.length - collections}</b><span>deliveries</span></div>
              <div className="kpi"><b>{collections}</b><span>collections</span></div>
              <div className="kpi"><b>{placed.length ? pages.length : 0}</b><span>sheet{pages.length === 1 ? "" : "s"} · 29 each</span></div>
            </div>
          </div>
          <div className="kpi-group catalog-group"><span className="kpi-label">PRODUCT CATALOG</span>
            <div className="kpi-values">
              <div className="kpi"><b>{catalogLoaded ? counts.total : "—"}</b><span>products</span></div>
              <div className="kpi"><b>{catalogLoaded ? counts.mapped : "—"}</b><span>mapped</span></div>
              <div className={`kpi${counts.unmapped > 0 ? " needs-review" : ""}`}><b>{catalogLoaded ? counts.unmapped : "—"}</b><span>unmapped</span></div>
              <div className="kpi"><b>{catalogLoaded ? counts.excluded : "—"}</b><span>excluded</span></div>
            </div>
          </div>
        </section>

        {staleDay && !dismissStale && <div className="stale-banner"><span><b>Previous sheet:</b> {date.split("-").reverse().join("/")}</span><button className="btn" onClick={newDay}>Start today</button><button className="icon-btn" aria-label="Dismiss previous sheet notice" onClick={() => setDismissStale(true)}>×</button></div>}

        <section className="workspace-card">
          <div className="workspace-head">
            <nav className="tabs" role="tablist" aria-label="Workspace views">
              <button role="tab" aria-selected={view === "table"} className={view === "table" ? "active" : ""} onClick={() => setView("table")}>Sheet view</button>
              <button role="tab" aria-selected={view === "cards"} className={view === "cards" ? "active" : ""} onClick={() => setView("cards")}>Order cards</button>
              <button role="tab" aria-selected={view === "unmapped"} className={view === "unmapped" ? "active" : ""} onClick={() => setView("unmapped")}>Unmapped review <span className={`tab-count${unmappedProducts.length ? " warning" : ""}`}>{catalogLoaded ? unmappedProducts.length : "—"}</span></button>
            </nav>
            {Object.keys(saved).length > 0 && <details className="saved-menu"><summary>Saved column choices <span>{Object.keys(saved).length}</span></summary><div className="saved-list">{Object.entries(saved).map(([k, v]) => <div className="saved-row" key={k}><span title={k}>{k}</span><b>{v}</b><button className="btn link" onClick={() => unassign(k)}>Remove</button></div>)}</div></details>}
          </div>

          {view === "unmapped" && <section className="review-view">
            <div className="review-heading"><div><h2>Unmapped products</h2><p>Assign a sheet header once and future orders will use it.</p></div><label className="search-field"><span aria-hidden>⌕</span><input type="search" value={unmappedSearch} onChange={e => setUnmappedSearch(e.target.value)} placeholder="Search products" aria-label="Search unmapped products" /></label></div>
            <div className="review-list"><div className="review-row review-header"><span>PRODUCT</span><span>ROUTE TO</span></div>
              {filteredUnmapped.map(p => { const parts = p.canonical_name.split("|").map(x => x.trim()).filter(Boolean); return <div className="review-row" key={p.id}><div className="product-cell"><b>{parts[0]}</b><div className="product-tags">{parts.slice(1).map((part, i) => <span key={`${part}-${i}`}>{part}</span>)}</div></div><select className="route-select" value="ADD" aria-label={`Column for ${p.canonical_name}`} onChange={e => assign(p.canonical_name, e.target.value)}><option value="ADD">Leave in ADD</option><option value="IGNORE">Exclude product</option>{options.filter(x => x !== "IGNORE").map(x => <option key={x}>{x}</option>)}</select></div>; })}
              {catalogLoaded && filteredUnmapped.length === 0 && <div className="empty-state">{unmappedProducts.length ? "No products match that search." : "All active catalog products are mapped or excluded."}</div>}
            </div>
          </section>}

          {view === "table" && <section className="sheet-view">
            <div className="sheet-tools"><div className="uploads" aria-label="Upload history">{batches.length ? batches.map(b => <span className="upload-pill" key={b.id}><i />{hhmm(b.at)} <b>{b.orders.length}</b> order{b.orders.length === 1 ? "" : "s"}<span className="upload-name" title={b.fileName}>· {b.fileName}</span>{b.importId && (removingBatchId === b.id ? <span className="remove-confirm"><span>Remove {b.orders.length} order{b.orders.length === 1 ? "" : "s"}?</span><button type="button" disabled={deletingBatchId === b.id} onClick={() => void removeBatch(b)}>{deletingBatchId === b.id ? "Removing…" : "Remove"}</button><button type="button" className="keep-upload" onClick={() => setRemovingBatchId("")}>Keep</button></span> : <button type="button" className="remove-upload" title={`Remove ${b.fileName} from this sheet`} aria-label={`Remove ${b.fileName} from this sheet`} onClick={() => setRemovingBatchId(b.id)}>×</button>)}</span>) : <span className="muted">Upload history will appear here</span>}</div><label className="toggle"><input type="checkbox" checked={onlyPopulated} onChange={e => setOnlyPopulated(e.target.checked)} /><span className="toggle-ui" />Only show populated columns</label></div>
            {pages.length > 1 && <nav className="preview-tabs" aria-label="Delivery sheet previews">{pages.map((page, i) => <button type="button" key={i} className={previewPage === i ? "active" : ""} aria-pressed={previewPage === i} onClick={() => setPreviewPage(i)}><b>Sheet {i + 1}</b><span>{page.length} order{page.length === 1 ? "" : "s"}</span></button>)}</nav>}
            {spares.some(x => Object.keys(x.map).length > 0) && <section className="spare"><h3>Products in ADD columns</h3>{spares.map((x, i) => Object.keys(x.map).length > 0 && <p key={i}>{pages.length > 1 && <b>Sheet {i + 1}: </b>}{Object.entries(x.map).map(([label, col]) => <span className="chip" key={label}>{col} · {label}</span>)}{x.overflow.length > 0 && <span className="chip other">{x.overflow.length} more in column BI</span>}</p>)}</section>}
            {unlisted.length > 0 && <div className="inline-alert"><b>{unlisted.length} unlisted order products</b><span>These lines are preserved in ADD. Use Unmapped review to set a route for future orders.</span></div>}
            {tables.map((tb, i) => { if (i !== previewPage) return null; const letters = tb.letters.filter(l => !onlyPopulated || tb.rows.some(r => r.values[l] !== undefined && r.values[l] !== "")); return <section key={i} className="tablewrap">{pages.length > 1 && <h3>Sheet {i + 1} preview · {tb.rows.length} orders</h3>}<div className="scroll"><table className="sheet"><thead><tr><th title="Order number">Order</th><th title="Delivery area">Area</th>{letters.map(l => <th key={l} title={tb.names.get(l)}><span>{tb.names.get(l)}</span></th>)}{tb.hasOver && <th title="Other products">Other</th>}<th>Map</th></tr></thead><tbody>{tb.rows.map(r => <tr key={r.placed.order.order} className={r.placed.order.collection ? "collect" : ""}><td><b>{r.placed.order.order}</b></td><td>{r.placed.order.area}</td>{letters.map(l => <td key={l} className="q">{r.values[l] ?? ""}</td>)}{tb.hasOver && <td>{r.over.join("; ")}</td>}<td>{r.placed.order.mapsUrl && <a href={r.placed.order.mapsUrl} target="_blank" rel="noreferrer">Open</a>}</td></tr>)}</tbody><tfoot><tr><td><b>{tb.rows.length} orders</b></td><td>Total</td>{letters.map(l => <td key={l} className="q">{tb.rows.reduce((sum, r) => { const value = r.values[l]; if (typeof value === "number") return sum + value; return sum + (String(value ?? "").match(/\d+(?:\.\d+)?/g) || []).reduce((n, x) => n + Number(x), 0); }, 0) || ""}</td>)}{tb.hasOver && <td /> }<td /></tr></tfoot></table></div></section>; })}
          </section>}

          {view === "cards" && <section className="cards-view">{placed.length ? <div className="orders">{placed.map(({ order: o, lines }) => <article key={o.order} className={`card${o.collection ? " collect" : ""}`}><div className="card-top"><h3>{o.order}</h3>{o.customer && <span className="who">{o.customer}</span>}<span className="who">{hhmm(batchOf.get(o.order)!.at)} upload</span><span className={`badge${o.collection ? " collect" : ""}`}>{o.collection ? "Collection" : "Delivery"}</span></div><div className="where">{o.collection ? <b>Collection<small>{o.collectionReason === "no-address" ? "No street address in the export" : o.method}</small></b> : <><b>{o.area}</b><a className="btn" href={o.mapsUrl} target="_blank" rel="noreferrer">Open in Maps</a><button className="btn" onClick={() => copy(o.mapsUrl, o.order)}>{copied === o.order ? "Copied" : "Copy link"}</button></>}</div><div className="chips">{lines.map((l, i) => l.ignored ? <span className="chip skip" key={i}>{l.title.split(" | ")[0]} <b>× {l.qty}</b> not on sheet</span> : l.how === "automatic" ? <span className="chip" key={i}>{l.header}{l.size ? ` · ${l.size}` : ""} <b>{l.entree ? `${l.qty}e` : `× ${l.qty}`}</b></span> : l.spare ? <span className="chip other" key={i}>{l.spare} <b>{l.entree ? `${l.qty}e` : `× ${l.qty}`}</b> in ADD</span> : <span className="chip" key={i}>{l.header}{l.size ? ` · ${l.size}` : ""} <b>{l.entree ? `${l.qty}e` : `× ${l.qty}`}</b></span>)}</div></article>)}</div> : <div className="empty-state">No orders for this sheet date yet.</div>}</section>}
        </section>
        </div>
        )}
      </main>
    </>
  );
}


