/** Cloudflare Access signed JWT based admin role; denies role if API cannot check. */
import { env } from "cloudflare:workers";
import { getVerifiedAccessEmail } from "../_lib/accessAuth";
export const dynamic = "force-dynamic";
type Fetcher = { fetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response> };
export async function GET(request: Request): Promise<Response> {
  const headers = { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" };
  const email = await getVerifiedAccessEmail(request);
  if (!email) return new Response(JSON.stringify({isAdmin:false,email:""}), {headers});
  const apiKey = process.env.D1_API_KEY?.trim();
  const api = (env as unknown as { SALES_API?: Fetcher }).SALES_API;
  if (!apiKey || !api) return new Response(JSON.stringify({isAdmin:false,email:""}), {headers});
  try {
    const result = await api.fetch(`https://ablab-sales-api.internal/admin-users/check?email=${encodeURIComponent(email)}`, {headers:{"X-ABL-API-Key":apiKey}});
    if (!result.ok) return new Response(JSON.stringify({isAdmin:false,email:""}), {headers});
    const data = await result.json() as {isAdmin?:boolean};
    return new Response(JSON.stringify({isAdmin:data.isAdmin === true,email:data.isAdmin === true ? email : ""}), {headers});
  } catch { return new Response(JSON.stringify({isAdmin:false,email:""}), {headers}); }
}
