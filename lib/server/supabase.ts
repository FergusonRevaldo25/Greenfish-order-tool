import "server-only";

const base = () => {
  const url = process.env.SUPABASE_URL;
  const key = process.env.SUPABASE_SECRET_KEY || process.env.SUPABASE_SERVICE_ROLE_KEY;
  if (!url || !key) throw new Error("Supabase is not configured. Set SUPABASE_URL and SUPABASE_SECRET_KEY.");
  return { url: url.replace(/\/$/, ""), key };
};

export async function db<T>(path: string, init: RequestInit = {}): Promise<T> {
  const { url, key } = base();
  const res = await fetch(`${url}/rest/v1/${path}`, {
    ...init,
    headers: {
      apikey: key,
      ...(key.startsWith("sb_secret_") ? {} : { Authorization: `Bearer ${key}` }),
      "Content-Type": "application/json",
      ...(init.headers || {}),
    },
    cache: "no-store",
  });
  const body = await res.text();
  if (!res.ok) throw new Error(`Supabase ${res.status}: ${body}`);
  return (body ? JSON.parse(body) : null) as T;
}

export function requireAdmin(req: Request) {
  const expected = process.env.GREENFISH_ACCESS_CODE || process.env.GREENFISH_ADMIN_TOKEN;
  if (!expected) throw new Error("GREENFISH_ACCESS_CODE is not configured.");
  if (req.headers.get("x-greenfish-admin") !== expected) throw new Error("Unauthorized");
}
