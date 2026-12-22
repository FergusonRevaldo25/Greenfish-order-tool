create extension if not exists pgcrypto;

create table if not exists public.products (
  id uuid primary key default gen_random_uuid(),
  shopify_product_id text unique,
  handle text unique,
  canonical_name text not null,
  normalized_name text not null unique,
  template_header text,
  category text,
  status text not null default 'unmapped' check (status in ('mapped','unmapped','excluded')),
  active boolean not null default true,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  check ((status = 'mapped' and template_header is not null) or status <> 'mapped')
);

create table if not exists public.product_variants (
  id uuid primary key default gen_random_uuid(),
  shopify_variant_id text unique,
  product_id uuid not null references public.products(id) on delete cascade,
  size_label text,
  option_values jsonb not null default '{}'::jsonb,
  sku text,
  unique (product_id, sku)
);
create index if not exists product_variants_sku_idx on public.product_variants (sku) where sku is not null;

create table if not exists public.product_aliases (
  id uuid primary key default gen_random_uuid(),
  product_id uuid not null references public.products(id) on delete cascade,
  alias text not null,
  normalized_alias text not null unique,
  created_at timestamptz not null default now()
);

create table if not exists public.imports (
  id uuid primary key default gen_random_uuid(),
  content_hash text not null unique,
  file_name text not null,
  sheet_date date not null,
  imported_at timestamptz not null default now(),
  order_count integer not null default 0,
  line_count integer not null default 0,
  status text not null default 'processing' check (status in ('processing','complete','failed'))
);

create table if not exists public.orders (
  id uuid primary key default gen_random_uuid(),
  shopify_order_id text,
  order_number text not null,
  import_id uuid references public.imports(id) on delete set null,
  sheet_date date not null,
  shipping jsonb not null default '{}'::jsonb,
  collection boolean not null default false,
  created_at timestamptz not null default now(),
  unique (sheet_date, order_number)
);

create table if not exists public.order_lines (
  id uuid primary key default gen_random_uuid(),
  order_id uuid not null references public.orders(id) on delete cascade,
  shopify_line_id text,
  product_id uuid references public.products(id) on delete set null,
  variant_id uuid references public.product_variants(id) on delete set null,
  original_title text not null,
  variant_label text,
  quantity numeric not null,
  position integer not null default 0,
  created_at timestamptz not null default now()
);
create unique index if not exists order_lines_shopify_line_idx on public.order_lines(order_id, shopify_line_id) where shopify_line_id is not null;

alter table public.products enable row level security;
alter table public.product_variants enable row level security;
alter table public.product_aliases enable row level security;
alter table public.imports enable row level security;
alter table public.orders enable row level security;
alter table public.order_lines enable row level security;
