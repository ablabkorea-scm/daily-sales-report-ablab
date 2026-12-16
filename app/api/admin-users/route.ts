/** Only Microsoft Access-verified admins may manage admin membership. */
import { env } from "cloudflare:workers";
import { getVerifiedAccessEmail } from "../_lib/accessAuth";
export const dynamic = "force-dynamic";
type Fetcher = { fetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response> };
function fail(message: string, status: number): Response {
  return new Response(JSON.stringify({error:message}), {status, headers:{"Content-Type":"application/json; charset=utf-8","Cache-Control":"no-store"}});
}
async function handle(request: Request): Promise<Response> {
  if (request.method !== "GET" && request.method !== "POST") return fail("Method not allowed",405);
  if (request.method === "POST") {
    const origin = request.headers.get("origin");
    if (!origin || origin !== new URL(request.url).origin) return fail("Invalid origin",403);
  }
  const email = await getVerifiedAccessEmail(request);
  if (!email) return fail("Microsoft login required",401);
  const api = (env as unknown as { SALES_API?: Fetcher }).SALES_API;
  const apiKey = process.env.D1_API_KEY?.trim();
  if (!api || !apiKey) return fail("Service unavailable",503);
  const upstream = await api.fetch("https://ablab-sales-api.internal/admin-users", {
    method:request.method,
    headers:{"X-ABL-API-Key":apiKey,"X-ABL-Authenticated-Actor":email,"Content-Type":"application/json"},
    body:request.method === "POST" ? await request.text() : undefined,
  });
  return new Response(upstream.body, {status:upstream.status, headers:{"Content-Type":"application/json; charset=utf-8","Cache-Control":"no-store"}});
}
export const GET = handle;
export const POST = handle;
