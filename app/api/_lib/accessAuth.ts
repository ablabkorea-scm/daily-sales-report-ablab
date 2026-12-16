type AccessHeader = { alg?: string; kid?: string };
type AccessClaims = { iss?: string; aud?: string | string[]; exp?: number; nbf?: number; email?: string };
type AccessJwk = JsonWebKey & { kid?: string; kty?: string; alg?: string; use?: string };

function decodePart<T>(part: string): T {
  const text = atob(part.replace(/-/g, "+").replace(/_/g, "/"));
  const bytes = Uint8Array.from(text, (ch) => ch.charCodeAt(0));
  return JSON.parse(new TextDecoder().decode(bytes)) as T;
}
function decodeBytes(part: string): Uint8Array {
  const text = atob(part.replace(/-/g, "+").replace(/_/g, "/"));
  return Uint8Array.from(text, (ch) => ch.charCodeAt(0));
}

let cachedKeys: { origin: string; until: number; keys: AccessJwk[] } | null = null;
async function getPublicKeys(teamDomain: string): Promise<AccessJwk[]> {
  if (cachedKeys && cachedKeys.origin === teamDomain && Date.now() < cachedKeys.until) return cachedKeys.keys;
  const res = await fetch(`${teamDomain}/cdn-cgi/access/certs`, { cache: "no-store" });
  if (!res.ok) throw new Error("Access public key unavailable");
  const body = (await res.json()) as { keys?: AccessJwk[] };
  if (!Array.isArray(body.keys) || !body.keys.length) throw new Error("Access public keys missing");
  cachedKeys = { origin: teamDomain, until: Date.now() + 5 * 60_000, keys: body.keys };
  return body.keys;
}

async function validateAccessJwt(token: string, teamDomain: string, audience: string): Promise<string> {
  const parts = token.split(".");
  if (parts.length !== 3) throw new Error("Invalid JWT shape");
  const [headerPart, payloadPart, signaturePart] = parts;
  const header = decodePart<AccessHeader>(headerPart);
  const claims = decodePart<AccessClaims>(payloadPart);
  const now = Math.floor(Date.now() / 1000);
  if (header.alg !== "RS256" || !header.kid) throw new Error("Unexpected JWT algorithm");
  if (claims.iss !== teamDomain) throw new Error("Wrong issuer");
  if (!(Array.isArray(claims.aud) ? claims.aud.includes(audience) : claims.aud === audience)) throw new Error("Wrong audience");
  if (!claims.exp || claims.exp <= now || (typeof claims.nbf === "number" && claims.nbf > now)) throw new Error("Expired or premature token");
  const keys = await getPublicKeys(teamDomain);
  const jwk = keys.find((item) => item.kid === header.kid && item.kty === "RSA");
  if (!jwk) throw new Error("Unknown JWT key");
  const key = await crypto.subtle.importKey("jwk", jwk, { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" }, false, ["verify"]);
  const message = new TextEncoder().encode(`${headerPart}.${payloadPart}`);
  const signature = decodeBytes(signaturePart);
  const valid = await crypto.subtle.verify("RSASSA-PKCS1-v1_5", key, signature, message);
  if (!valid) throw new Error("Invalid JWT signature");
  return typeof claims.email === "string" ? claims.email.trim().toLowerCase() : "";
}


export async function getVerifiedAccessEmail(request: Request): Promise<string> {
  const domainInput = (process.env.CF_ACCESS_TEAM_DOMAIN || "").trim().replace(/\/$/, "");
  const audience = (process.env.CF_ACCESS_AUD || "").trim();
  if (!domainInput || !audience) return "";
  let teamDomain = "";
  try {
    const parsed = new URL(domainInput.startsWith("https://") ? domainInput : `https://${domainInput}`);
    if (parsed.protocol !== "https:" || !parsed.hostname.endsWith(".cloudflareaccess.com") || parsed.pathname !== "/") return "";
    teamDomain = parsed.origin;
  } catch { return ""; }
  const headerToken = request.headers.get("cf-access-jwt-assertion") || "";
  const cookieToken = (request.headers.get("cookie") || "").split(";").map(x=>x.trim()).find(x=>x.startsWith("CF_Authorization="))?.slice("CF_Authorization=".length) || "";
  const token = headerToken || cookieToken;
  if (!token) return "";
  try { return await validateAccessJwt(token, teamDomain, audience); } catch { return ""; }
}
