grant usage on schema public to service_role;
grant select, insert, update, delete on table
  public.products,
  public.product_variants,
  public.product_aliases,
  public.imports,
  public.orders,
  public.order_lines
to service_role;
