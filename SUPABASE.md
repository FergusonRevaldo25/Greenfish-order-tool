# Supabase setup

1. Create a Supabase project and run `supabase/migrations/202612220001_initial_schema.sql` in its SQL editor.
2. Copy `.env.example` to `.env.local` and set `SUPABASE_URL`, the server-only `SUPABASE_SECRET_KEY`, and a private `GREENFISH_ACCESS_CODE` for the tool's simple team sign-in. Add the values to Vercel project Environment Variables and redeploy. Clients only enter the access code; never give them the Supabase secret key. Never use the secret key in a `NEXT_PUBLIC_` variable. Existing `GREENFISH_ADMIN_TOKEN` and legacy `SUPABASE_SERVICE_ROLE_KEY` values are also accepted.
3. Seed the catalog from the Shopify CSV: `npm run catalog:import -- "C:/path/to/products_export_1.csv"`. The script uses the `mapping` sheet in `public/template.xlsx`, imports products once per handle, and imports SKU/options as variants. Current product export rows do not supply numeric Shopify product/variant IDs, so these columns stay empty until order imports provide them.
4. Open the app and enter the admin token when prompted. Catalog reads are public to the app, while order reads, uploads, and mapping changes require the token.

The server uses Supabase's PostgREST API directly, so no client-side service credentials or database package are needed. RLS is enabled on every table and no anon policies are created. Server routes use the service-role key and check the admin token before exposing order/customer details or allowing changes.

## Tables

- `products`: one catalog row per Shopify product handle; mapping status and destination header live here.
- `product_variants`: SKU, Shopify variant ID when known, size label, and option values.
- `product_aliases`: optional alternate normalized titles.
- `imports`: file hash and import summary for duplicate upload detection.
- `orders` and `order_lines`: durable daily order details and the resolved product/variant references.

The browser's old `greenfish-day-v1` and `greenfish-extra-mapping` values can be migrated on first admin login. Order/product data is then read from Supabase; browser storage is no longer used as its primary store.
