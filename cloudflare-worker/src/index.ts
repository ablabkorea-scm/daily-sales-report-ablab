import webpush from "web-push";

interface Env {
  DB: D1Database;
  CACHE: R2Bucket;
  ABL_API_KEY: string;
  VAPID_PUBLIC_KEY: string;
  VAPID_PRIVATE_KEY: string;
  VAPID_SUBJECT?: string;
}

type PeriodType = "current" | "prevMonth" | "prevYear";
type SalesRow = {
  id: string;
  period: PeriodType;
  refMonth: string;
  saleDate: string;
  storeCode: string;
  storeName: string;
  channel: string;
  manager: string;
  storeType: string;
  brand: string;
  itemCode: string;
  itemName: string;
  quantity: number;
  saleUnitPrice: number;
  costUnitPrice: number;
  salesAmount: number;
  costAmount: number;
  profitAmount: number;
  profitRate: number;
};

type ReplacePayload = {
  period: PeriodType;
  refMonth: string;
  fileName: string;
  uploadedDates: string[];
  rows: SalesRow[];
};

type CachePurgePayload = {
  baseMonth: string;
};

const jsonHeaders = { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" };
const json = (data: unknown, status = 200) => new Response(JSON.stringify(data), { status, headers: jsonHeaders });

const SALES_EDGE_TTL_SECONDS = 60 * 60 * 24;
const SALES_R2_PREFIX = "sales-cache/v1";
const STORE_HISTORY_R2_PREFIX = "store-history-cache/v1";

function salesR2Key(baseMonth: string, requestedPeriod: string) {
  return `${SALES_R2_PREFIX}/${baseMonth}/${requestedPeriod || "all"}.json`;
}

function salesCacheTag(baseMonth: string) {
  return `sales-${baseMonth}`;
}

function storeHistoryR2Key(baseMonth: string) {
  return `${STORE_HISTORY_R2_PREFIX}/${baseMonth}.json`;
}

function storeHistoryCacheTag(baseMonth: string) {
  return `store-history-${baseMonth}`;
}

function cachedStoreHistoryResponse(body: string, source: "R2" | "D1", baseMonth: string) {
  return new Response(body, {
    status: 200,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      "Cache-Control": `public, max-age=${SALES_EDGE_TTL_SECONDS}`,
      "Cache-Tag": storeHistoryCacheTag(baseMonth),
      "X-ABL-History-Cache": source,
    },
  });
}

function cachedSalesResponse(body: string, source: "R2" | "D1", baseMonth: string) {
  return new Response(body, {
    status: 200,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      "Cache-Control": `public, max-age=${SALES_EDGE_TTL_SECONDS}`,
      "Cache-Tag": salesCacheTag(baseMonth),
      "X-ABL-Cache": source,
    },
  });
}

async function deleteR2SalesMonth(env: Env, baseMonth: string) {
  let cursor: string | undefined;
  do {
    const listed = await env.CACHE.list({
      prefix: `${SALES_R2_PREFIX}/${baseMonth}/`,
      cursor,
    });
    if (listed.objects.length) {
      await env.CACHE.delete(listed.objects.map((object) => object.key));
    }
    cursor = listed.truncated ? listed.cursor : undefined;
  } while (cursor);
}

async function deleteDependentStoreHistoryCaches(env: Env, changedBaseMonth: string) {
  const [yearText, monthText] = changedBaseMonth.split("-");
  const monthNumber = Number(monthText);
  if (!/^\d{4}$/.test(yearText) || monthNumber < 1 || monthNumber > 12) return [];

  // A history request for YYYY-MM reads Jan 1 through the first day of YYYY-MM.
  // Therefore, changing YYYY-MM affects only later months in the same year.
  const affected: string[] = [];
  for (let month = monthNumber + 1; month <= 12; month += 1) {
    const baseMonth = `${yearText}-${String(month).padStart(2, "0")}`;
    affected.push(baseMonth);
  }

  if (affected.length) {
    await env.CACHE.delete(affected.map((baseMonth) => storeHistoryR2Key(baseMonth)));
  }
  return affected;
}

async function invalidateStoreHistoryCaches(
  env: Env,
  ctx: ExecutionContext,
  changedBaseMonth: string,
) {
  const affected = await deleteDependentStoreHistoryCaches(env, changedBaseMonth);
  const workersCache = ctx.cache;
  if (!workersCache || !affected.length) {
    return { r2: true, edge: !affected.length, affected };
  }

  const purgeResult = await workersCache.purge({
    tags: affected.map((baseMonth) => storeHistoryCacheTag(baseMonth)),
  });

  if (!purgeResult.success) {
    console.error("Store history cache purge failed", purgeResult.errors);
  }

  return { r2: true, edge: purgeResult.success, affected };
}

async function invalidateSalesCaches(
  env: Env,
  ctx: ExecutionContext,
  baseMonth: string,
) {
  if (!/^\d{4}-\d{2}$/.test(baseMonth)) {
    return { r2: false, edge: false };
  }

  await deleteR2SalesMonth(env, baseMonth);

  const workersCache = ctx.cache;

  if (!workersCache) {
    console.warn("Workers Cache is not available.");
    return {
      r2: true,
      edge: false,
    };
  }

  const purgeResult = await workersCache.purge({
    tags: [salesCacheTag(baseMonth)],
  });

  if (!purgeResult.success) {
    console.error("Workers Cache purge failed", purgeResult.errors);
  }

  return {
    r2: true,
    edge: purgeResult.success,
  };
}

let salesIndexesReady: Promise<void> | null = null;

function ensureSalesIndexes(env: Env) {
  if (!salesIndexesReady) {
    salesIndexesReady = env.DB.batch([
      env.DB.prepare(
        `CREATE INDEX IF NOT EXISTS idx_sales_records_month_period_batch_date
           ON sales_records (base_month, period_type, batch_id, sales_date, id)`,
      ),
      env.DB.prepare(
        `CREATE INDEX IF NOT EXISTS idx_sales_records_month_period_date_id_batch
           ON sales_records (base_month, period_type, sales_date, id, batch_id)`,
      ),
      env.DB.prepare(
        `CREATE INDEX IF NOT EXISTS idx_sales_records_history
           ON sales_records (period_type, sales_date, customer_code, batch_id)`,
      ),
      env.DB.prepare(
        `CREATE INDEX IF NOT EXISTS idx_sales_batches_month_status_period
           ON sales_upload_batches (base_month, status, period_type, id)`,
      ),
    ]).then(() => undefined).catch((error) => {
      salesIndexesReady = null;
      throw error;
    });
  }
  return salesIndexesReady;
}

function authorized(request: Request, env: Env) {
  const supplied = request.headers.get("X-ABL-API-Key") || "";
  return Boolean(env.ABL_API_KEY) && supplied === env.ABL_API_KEY;
}

function batchId() {
  return `batch_${Date.now()}_${crypto.randomUUID()}`;
}

function chunks<T>(items: T[], size: number) {
  const result: T[][] = [];
  for (let i = 0; i < items.length; i += size) result.push(items.slice(i, i + size));
  return result;
}

async function ensureExactUnitPriceColumns(env: Env) {
  try {
    await env.DB.prepare(
      "ALTER TABLE sales_records ADD COLUMN sales_unit_price REAL NOT NULL DEFAULT 0",
    ).run();
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (!/duplicate column|already exists/i.test(message)) throw error;
  }

  try {
    await env.DB.prepare(
      "ALTER TABLE sales_records ADD COLUMN purchase_unit_price REAL NOT NULL DEFAULT 0",
    ).run();
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (!/duplicate column|already exists/i.test(message)) throw error;
  }
}

async function getSetting(env: Env, key: string) {
  const row = await env.DB.prepare("SELECT key, data, updated_at FROM app_settings WHERE key = ? LIMIT 1").bind(key).first<{ key: string; data: string; updated_at: string }>();
  if (!row) return json(null, 404);
  let data: unknown = null;
  try { data = JSON.parse(row.data); } catch { data = row.data; }
  return json({ id: row.key, data, updated_at: row.updated_at });
}

async function putSetting(request: Request, env: Env, key: string) {
  const payload = await request.json<{ data: unknown }>();
  const updatedAt = new Date().toISOString();
  await env.DB.prepare(
    `INSERT INTO app_settings (key, data, updated_at) VALUES (?, ?, ?)
     ON CONFLICT(key) DO UPDATE SET data = excluded.data, updated_at = excluded.updated_at`,
  ).bind(key, JSON.stringify(payload.data ?? null), updatedAt).run();
  return json({ id: key, updated_at: updatedAt });
}

// EST safe patch: only changed (month, code) records are written.
// The legacy app_settings JSON is retained to avoid a risky production migration.
type EstPatchRow = {month: string; storeCode: string; storeName: string; amount: number};
type EstPatchChange = {baseAmount: number; row: EstPatchRow; aliases?: string[]};
const EST_SETTING_KEY = "ablab_ests_v14";
const estIdentity = (month: string, code: string) => `${month}\u0000${code.replace(/[\s-]/g, "")}`;

async function patchEsts(request: Request, env: Env) {
  const body = await request.json<{ changes?: EstPatchChange[]; actor?: string }>();
  const changes = body.changes;
  if (!Array.isArray(changes) || !changes.length || changes.length > 2500) {
    return json({error: "EST patch must have 1-2500 changes"}, 400);
  }
  const requested = new Set<string>();
  for (const change of changes) {
    const row = change?.row;
    if (!row || !/^\d{4}-\d{2}$/.test(row.month) || !row.storeCode ||
        !Number.isFinite(row.amount) || !Number.isFinite(change.baseAmount) ||
        !Array.isArray(change.aliases ?? []) || (change.aliases?.length ?? 0) > 50) {
      return json({error: "Invalid EST change"}, 400);
    }
    const id = estIdentity(row.month, row.storeCode);
    if (requested.has(id)) return json({error: "Duplicate EST change", id}, 400);
    requested.add(id);
  }
  // Optimistic concurrency in one SQLite atomic UPDATE. If another save won the
  // race we re-read, preserving unrelated changes rather than replacing them.
  for (let attempt = 0; attempt < 8; attempt++) {
    const stored = await env.DB.prepare("SELECT data FROM app_settings WHERE key = ?")
      .bind(EST_SETTING_KEY).first<{data: string}>();
    if (!stored) return json({error: "EST base data missing; no writes performed"}, 503);
    let current: EstPatchRow[];
    try {
      current = JSON.parse(stored.data);
      if (!Array.isArray(current)) throw new Error("EST data is not an array");
    } catch { return json({error: "Invalid stored EST data; no writes performed"}, 500); }
    const conflicts: Array<{month: string; storeCode: string; serverAmount: number; myAmount: number}> = [];
    const replacement = new Map<string, {row: EstPatchRow; keys: Set<string>}>();
    const occupied = new Set<string>();
    for (const change of changes) {
      const row = change.row;
      const codeKeys = new Set([row.storeCode, ...(change.aliases || [])]
        .filter(Boolean).map((code) => estIdentity(row.month, code)));
      for (const key of codeKeys) {
        if (occupied.has(key)) return json({error: "Overlapping EST aliases"}, 400);
        occupied.add(key);
      }
      const serverAmount = current.reduce((total, existing) =>
        codeKeys.has(estIdentity(existing.month, existing.storeCode))
          ? total + Number(existing.amount || 0) : total, 0);
      // Idempotency: a repeated save that already reached D1 is a success.
      if (serverAmount !== change.baseAmount && serverAmount !== row.amount) {
        conflicts.push({month: row.month, storeCode: row.storeCode, serverAmount, myAmount: row.amount});
      }
      replacement.set(estIdentity(row.month, row.storeCode), {row, keys: codeKeys});
    }
    if (conflicts.length) return json({error: "EST_CONFLICT", conflicts, records: current}, 409);
    const remove = new Set<string>();
    for (const r of replacement.values()) for (const key of r.keys) remove.add(key);
    const next = current.filter((row) => !remove.has(estIdentity(row.month, row.storeCode)));
    for (const change of changes) next.push(change.row);
    const updated = new Date().toISOString();
    const result = await env.DB.prepare(
      "UPDATE app_settings SET data = ?, updated_at = ? WHERE key = ? AND data = ?"
    ).bind(JSON.stringify(next), updated, EST_SETTING_KEY, stored.data).run();
    if ((result.meta?.changes ?? 0) === 1) {
      return json({ok: true, records: next, updated_at: updated, changed: changes.length});
    }
  }
  return json({error: "EST_BUSY", detail: "Concurrent saves; please retry"}, 409);
}

async function getSales(url: URL, env: Env, ctx: ExecutionContext) {
  const baseMonth = url.searchParams.get("baseMonth") || "";
  if (!/^\d{4}-\d{2}$/.test(baseMonth)) return json({ error: "Invalid baseMonth" }, 400);
  const requestedPeriod = url.searchParams.get("period") || "";
  if (requestedPeriod && !["current", "prevMonth", "prevYear"].includes(requestedPeriod)) {
    return json({ error: "Invalid period" }, 400);
  }

  // Workers Caching HIT이면 이 함수 자체가 실행되지 않습니다.
  // 여기까지 왔다는 것은 Edge MISS이므로 R2 -> D1 순서로 조회합니다.
  const r2Key = salesR2Key(baseMonth, requestedPeriod);
  const r2Hit = await env.CACHE.get(r2Key);
  if (r2Hit) {
    const body = await r2Hit.text();
    return cachedSalesResponse(body, "R2", baseMonth);
  }

  await ensureSalesIndexes(env);

  const recordsSql =
    `SELECT r.id AS row_key, r.period_type AS period, r.base_month AS ref_month,
      r.sales_date AS sale_date, r.customer_code AS store_code, r.customer_name AS store_name,
      r.manager, r.store_type, r.brand, r.item_code, r.item_name, r.category,
      r.quantity,
      COALESCE(r.sales_unit_price, 0) AS sale_unit_price,
      COALESCE(r.purchase_unit_price, 0) AS cost_unit_price,
      r.sales_amount, r.purchase_amount AS cost_amount,
      r.profit_amount,
      CASE WHEN r.sales_amount != 0 THEN (r.profit_amount / r.sales_amount) * 100 ELSE 0 END AS profit_rate,
      '' AS channel
     FROM sales_records r
     JOIN sales_upload_batches b ON b.id = r.batch_id
     WHERE r.base_month = ? AND b.status = 'success'
       ${requestedPeriod ? "AND r.period_type = ?" : ""}
     ORDER BY r.sales_date, r.id`;
  const recordsStatement = env.DB.prepare(recordsSql);
  const result = requestedPeriod
    ? await recordsStatement.bind(baseMonth, requestedPeriod).all()
    : await recordsStatement.bind(baseMonth).all();

  const batchesSql =
    `SELECT period_type AS period, MAX(completed_at) AS updated_at
     FROM sales_upload_batches
     WHERE base_month = ? AND status = 'success'
       ${requestedPeriod ? "AND period_type = ?" : ""}
     GROUP BY period_type`;
  const batchesStatement = env.DB.prepare(batchesSql);
  const batches = requestedPeriod
    ? await batchesStatement.bind(baseMonth, requestedPeriod).all()
    : await batchesStatement.bind(baseMonth).all();

  const body = JSON.stringify({
    available: true,
    records: result.results || [],
    batches: batches.results || [],
  });

  await env.CACHE.put(r2Key, body, {
    httpMetadata: { contentType: "application/json; charset=utf-8" },
    customMetadata: {
      baseMonth,
      period: requestedPeriod || "all",
      createdAt: new Date().toISOString(),
    },
  });

  return cachedSalesResponse(body, "D1", baseMonth);
}

async function getPriorYearStoreHistory(url: URL, env: Env) {
  await ensureSalesIndexes(env);
  const baseMonth = url.searchParams.get("baseMonth") || "";
  if (!/^\d{4}-\d{2}$/.test(baseMonth)) return json({ error: "Invalid baseMonth" }, 400);

  const [yearText, monthText] = baseMonth.split("-");
  const monthNumber = Number(monthText);
  if (monthNumber < 1 || monthNumber > 12) return json({ error: "Invalid baseMonth" }, 400);

  const rangeStart = `${yearText}-01-01`;
  const rangeEnd = `${baseMonth}-01`;
  if (monthNumber === 1) {
    const body = JSON.stringify({
      available: true,
      baseMonth,
      rangeStart,
      rangeEnd,
      stores: [],
    });
    return cachedStoreHistoryResponse(body, "D1", baseMonth);
  }

  // This result is stable unless a prior month in the same year is corrected.
  // Cache it in R2 so repeated dashboard/page loads do not re-run the expensive
  // MIN(sales_date) + GROUP BY query against D1.
  const r2Key = storeHistoryR2Key(baseMonth);
  const r2Hit = await env.CACHE.get(r2Key);
  if (r2Hit) {
    const body = await r2Hit.text();
    return cachedStoreHistoryResponse(body, "R2", baseMonth);
  }

  const result = await env.DB.prepare(
    `SELECT r.customer_code AS store_code,
            MAX(r.customer_name) AS store_name,
            MIN(r.sales_date) AS first_sale_date
       FROM sales_records r
       JOIN sales_upload_batches b ON b.id = r.batch_id
      WHERE r.period_type = 'current'
        AND b.status = 'success'
        AND r.sales_date >= ?
        AND r.sales_date < ?
      GROUP BY r.customer_code`,
  ).bind(rangeStart, rangeEnd).all();

  const body = JSON.stringify({
    available: true,
    baseMonth,
    rangeStart,
    rangeEnd,
    stores: result.results || [],
  });

  await env.CACHE.put(r2Key, body, {
    httpMetadata: { contentType: "application/json; charset=utf-8" },
    customMetadata: {
      baseMonth,
      rangeStart,
      rangeEnd,
      createdAt: new Date().toISOString(),
    },
  });

  return cachedStoreHistoryResponse(body, "D1", baseMonth);
}

// Verify a newly written batch in D1 before making it visible or replacing older rows.
async function verifyIncomingSalesBatch(env: Env, batchId: string, rows: SalesRow[]) {
  const expectedCount = rows.length;
  const expectedSales = rows.reduce((sum, row) => sum + Number(row.salesAmount || 0), 0);
  const expectedCost = rows.reduce((sum, row) => sum + Number(row.costAmount || 0), 0);
  const expectedProfit = rows.reduce((sum, row) => sum + Number(row.profitAmount || 0), 0);
  const result = await env.DB.prepare(
    `SELECT COUNT(*) AS row_count, COALESCE(SUM(sales_amount), 0) AS sales_amount,
            COALESCE(SUM(purchase_amount), 0) AS cost_amount,
            COALESCE(SUM(profit_amount), 0) AS profit_amount
       FROM sales_records WHERE batch_id = ?`
  ).bind(batchId).first<{row_count: number; sales_amount: number; cost_amount: number; profit_amount: number}>();
  if (!result) throw new Error("D1 upload verification returned no result");
  const close = (actual: number, expected: number) =>
    Math.abs(actual - expected) <= Math.max(0.02, Math.abs(expected) * 1e-10);
  if (Number(result.row_count) !== expectedCount ||
      !close(Number(result.sales_amount), expectedSales) ||
      !close(Number(result.cost_amount), expectedCost) ||
      !close(Number(result.profit_amount), expectedProfit)) {
    throw new Error(`D1 upload verification mismatch: expected ${expectedCount} rows / ${expectedSales} sales; actual ${result.row_count} rows / ${result.sales_amount} sales`);
  }
  return { rowCount: expectedCount, salesAmount: expectedSales, costAmount: expectedCost, profitAmount: expectedProfit };
}

async function replaceSales(request: Request, env: Env, ctx: ExecutionContext) {
  await ensureExactUnitPriceColumns(env);
  const payload = await request.json<ReplacePayload>();
  if (!payload || !["current", "prevMonth", "prevYear"].includes(payload.period) || !/^\d{4}-\d{2}$/.test(payload.refMonth) || !Array.isArray(payload.rows)) {
    return json({ error: "Invalid upload payload" }, 400);
  }

  // Never let a malformed or truncated file erase a previously saved sales date.
  if (!payload.rows.length) return json({error: "EMPTY_UPLOAD", detail: "No rows to save; existing sales were not changed"}, 400);
  if (payload.rows.some((row) =>
    !/^\d{4}-\d{2}-\d{2}$/.test(row.saleDate || "") ||
    !Number.isFinite(Date.parse(`${row.saleDate}T00:00:00Z`)) ||
    !row.storeCode || [row.salesAmount, row.costAmount, row.profitAmount, row.quantity].some((n) => !Number.isFinite(Number(n)))
  )) return json({error: "INVALID_UPLOAD_ROWS", detail: "Invalid date, customer code or amount; existing data was not changed"}, 400);
  if (payload.period === "current") {
    const actualDates = new Set(payload.rows.map((row) => row.saleDate));
    const requestedDates = new Set(payload.uploadedDates || []);
    if (!actualDates.size || actualDates.size !== requestedDates.size ||
      [...actualDates].some((date) => date.slice(0, 7) !== payload.refMonth || !requestedDates.has(date))) {
      return json({error: "UPLOAD_DATES_MISMATCH", detail: "Uploaded dates must exactly match rows and base month; existing data was not changed"}, 400);
    }
  }

  const newBatchId = batchId();
  const createdAt = new Date().toISOString();
  await env.DB.prepare(
    `INSERT INTO sales_upload_batches
     (id, period_type, base_month, file_name, row_count, status, created_at)
     VALUES (?, ?, ?, ?, ?, 'uploading', ?)`,
  ).bind(newBatchId, payload.period, payload.refMonth, payload.fileName || "", payload.rows.length, createdAt).run();

  try {
    const insertSql = `INSERT INTO sales_records
      (batch_id, period_type, base_month, sales_date, customer_code, customer_name,
       manager, store_type, brand, item_code, item_name, category, quantity,
       sales_unit_price, sales_amount, purchase_unit_price, purchase_amount,
       profit_amount, created_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`;

    for (const group of chunks(payload.rows, 75)) {
      const statements = group.map((row) => {
        const quantity = Number(row.quantity || 0);
        const costAmount = Number(row.costAmount || 0);
        return env.DB.prepare(insertSql).bind(
          newBatchId, payload.period, payload.refMonth, row.saleDate || "",
          row.storeCode || "", row.storeName || "", row.manager || "",
          row.storeType || "", row.brand || "", row.itemCode || "",
          row.itemName || "", "", quantity,
          Number(row.saleUnitPrice || 0),
          Number(row.salesAmount || 0),
          Number(row.costUnitPrice || 0),
          costAmount,
          Number(row.profitAmount || 0), createdAt,
        );
      });
      if (statements.length) await env.DB.batch(statements);
    }

    // This check happens BEFORE old records are deleted/replaced.
    const verified = await verifyIncomingSalesBatch(env, newBatchId, payload.rows);
    const completedAt = new Date().toISOString();
    const finalStatements: D1PreparedStatement[] = [
      env.DB.prepare("UPDATE sales_upload_batches SET status = 'success', completed_at = ? WHERE id = ?").bind(completedAt, newBatchId),
    ];

    if (payload.period === "current") {
      // 당월 데이터는 매일 누적됩니다. 이번 파일에 포함된 날짜만 이전 데이터에서 교체합니다.
      const uploadedDates = Array.from(new Set((payload.uploadedDates || []).filter(Boolean)));
      for (const saleDate of uploadedDates) {
        finalStatements.push(
          env.DB.prepare(
            `DELETE FROM sales_records
             WHERE period_type = 'current' AND base_month = ? AND sales_date = ? AND batch_id != ?`,
          ).bind(payload.refMonth, saleDate, newBatchId),
        );
      }
    } else {
      // 전월/전년동월 비교 자료는 기준월 단위로 전체 교체합니다.
      const oldBatchRows = await env.DB.prepare(
        `SELECT id FROM sales_upload_batches
         WHERE period_type = ? AND base_month = ? AND status = 'success' AND id != ?`,
      ).bind(payload.period, payload.refMonth, newBatchId).all<{ id: string }>();
      for (const row of oldBatchRows.results || []) {
        finalStatements.push(env.DB.prepare("DELETE FROM sales_records WHERE batch_id = ?").bind(row.id));
        finalStatements.push(env.DB.prepare("UPDATE sales_upload_batches SET status = 'replaced' WHERE id = ?").bind(row.id));
      }
    }
    await env.DB.batch(finalStatements);
    // Check the visible, successful records after replacement. In the current
    // period only the uploaded dates may change; other dates must be preserved.
    const verificationDates = Array.from(new Set(payload.rows.map((row) => row.saleDate)));
    const matchDates = verificationDates.map(() => "?").join(",");
    let visibleVerification: {row_count: number; sales_amount: number; cost_amount: number; profit_amount: number} | null = null;
    let verificationError = "";
    try {
      visibleVerification = await env.DB.prepare(
        `SELECT COUNT(*) AS row_count, COALESCE(SUM(r.sales_amount),0) AS sales_amount,
                COALESCE(SUM(r.purchase_amount),0) AS cost_amount,
                COALESCE(SUM(r.profit_amount),0) AS profit_amount
           FROM sales_records r
           JOIN sales_upload_batches b ON b.id = r.batch_id
          WHERE r.base_month = ? AND r.period_type = ? AND b.status = 'success'
            ${payload.period === "current" ? `AND r.sales_date IN (${matchDates})` : ""}`
      ).bind(payload.refMonth, payload.period,
        ...(payload.period === "current" ? verificationDates : [])).first<{
        row_count: number; sales_amount: number; cost_amount: number; profit_amount: number
      }>();
      const matches = (actual: number, expected: number) =>
        Math.abs(actual - expected) <= Math.max(0.02, Math.abs(expected) * 1e-10);
      if (!visibleVerification || Number(visibleVerification.row_count) !== verified.rowCount ||
        !matches(Number(visibleVerification.sales_amount), verified.salesAmount) ||
        !matches(Number(visibleVerification.cost_amount), verified.costAmount) ||
        !matches(Number(visibleVerification.profit_amount), verified.profitAmount)) {
        verificationError = "D1_ACTIVE_RECORD_MISMATCH";
      }
    } catch (error) {
      verificationError = `D1_ACTIVE_VERIFICATION_FAILED: ${error instanceof Error ? error.message : String(error)}`;
    }
    // The transaction has now committed. Cache maintenance must not turn a
    // successful write into a misleading "upload failed" response.
    let cacheInvalidation = {r2: false, edge: false};
    let historyCacheInvalidation: {r2: boolean; edge: boolean; affected: string[]} =
      {r2: true, edge: true, affected: []};
    const warnings: string[] = [];
    if (verificationError) warnings.push("D1 저장 이후 실제 조회 대상의 건수/금액 검증에 실패했습니다. 운영 데이터를 확인하세요.");
    try {
      cacheInvalidation = await invalidateSalesCaches(env, ctx, payload.refMonth);
    } catch (error) {
      warnings.push("매출 캐시 갱신 실패: 재조회 시 이전 값이 표시될 수 있습니다.");
      console.error("Sales cache invalidation after committed upload failed", error);
    }
    if (payload.period === "current") {
      try {
        historyCacheInvalidation = await invalidateStoreHistoryCaches(env, ctx, payload.refMonth);
      } catch (error) {
        warnings.push("거래처 이력 캐시 갱신 실패: 이력 정보가 늦게 반영될 수 있습니다.");
        console.error("Store history cache invalidation after committed upload failed", error);
      }
    }
    if (!cacheInvalidation.r2 || !cacheInvalidation.edge) {
      warnings.push("매출 캐시가 일부 남아 있을 수 있습니다. 재조회 결과를 확인하세요.");
    }
    return json({
      ok: !verificationError,
      verified: !verificationError,
      committed: true,
      verificationError: verificationError || undefined,
      verification: verified,
      visibleVerification,
      batchId: newBatchId,
      rowCount: payload.rows.length,
      completedAt,
      warnings,
      cacheInvalidated: cacheInvalidation.r2 && cacheInvalidation.edge,
      r2CacheInvalidated: cacheInvalidation.r2,
      edgeCacheInvalidated: cacheInvalidation.edge,
      historyCacheInvalidated: historyCacheInvalidation.r2 && historyCacheInvalidation.edge,
      historyCacheAffectedMonths: historyCacheInvalidation.affected,
    });
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    await env.DB.prepare("UPDATE sales_upload_batches SET status = 'failed', error_message = ? WHERE id = ?").bind(message.slice(0, 1000), newBatchId).run();
    return json({ error: "Upload failed", detail: message }, 500);
  }
}

async function deleteSalesDate(request: Request, env: Env, ctx: ExecutionContext) {
  const payload = await request.json<{ refMonth: string; saleDate: string }>();
  if (!payload?.refMonth || !payload?.saleDate) return json({ error: "Invalid payload" }, 400);
  const batchRows = await env.DB.prepare(
    `SELECT id FROM sales_upload_batches WHERE period_type = 'current' AND base_month = ? AND status = 'success'`,
  ).bind(payload.refMonth).all<{ id: string }>();
  const statements: D1PreparedStatement[] = [];
  for (const row of batchRows.results || []) {
    statements.push(env.DB.prepare("DELETE FROM sales_records WHERE batch_id = ? AND sales_date = ?").bind(row.id, payload.saleDate));
  }
  if (statements.length) await env.DB.batch(statements);
  const cacheInvalidation = await invalidateSalesCaches(env, ctx, payload.refMonth);
  const historyCacheInvalidation = await invalidateStoreHistoryCaches(env, ctx, payload.refMonth);
  return json({
    ok: true,
    deletedDate: payload.saleDate,
    cacheInvalidated: cacheInvalidation.r2 && cacheInvalidation.edge,
    r2CacheInvalidated: cacheInvalidation.r2,
    edgeCacheInvalidated: cacheInvalidation.edge,
    historyCacheInvalidated: historyCacheInvalidation.r2 && historyCacheInvalidation.edge,
    historyCacheAffectedMonths: historyCacheInvalidation.affected,
  });
}

async function purgeSalesCache(
  request: Request,
  env: Env,
  ctx: ExecutionContext,
) {
  const payload = await request.json<CachePurgePayload>();
  const baseMonth = String(payload?.baseMonth || "").trim();

  if (!/^\d{4}-\d{2}$/.test(baseMonth)) {
    return json({ error: "Invalid baseMonth" }, 400);
  }

  const cacheInvalidation = await invalidateSalesCaches(env, ctx, baseMonth);

  return json({
    ok: true,
    baseMonth,
    cacheInvalidated: cacheInvalidation.r2 && cacheInvalidation.edge,
    r2CacheInvalidated: cacheInvalidation.r2,
    edgeCacheInvalidated: cacheInvalidation.edge,
    note: "Sales source data in D1 was not changed.",
  });
}

async function ensurePushTables(env: Env) {
  await env.DB.batch([
    env.DB.prepare(
      `CREATE TABLE IF NOT EXISTS push_subscriptions (
        endpoint TEXT PRIMARY KEY,
        p256dh TEXT NOT NULL,
        auth TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      )`,
    ),
    env.DB.prepare(
      `CREATE TABLE IF NOT EXISTS push_notifications (
        report_date TEXT PRIMARY KEY,
        base_month TEXT NOT NULL,
        sent_count INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL
      )`,
    ),
    env.DB.prepare(
      `CREATE TABLE IF NOT EXISTS push_notifications_v2 (
        notification_key TEXT PRIMARY KEY,
        report_date TEXT NOT NULL,
        base_month TEXT NOT NULL,
        sync_slot TEXT NOT NULL,
        sent_count INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL
      )`,
    ),
  ]);
}

async function savePushSubscription(request: Request, env: Env) {
  const payload = await request.json<{
    subscription?: { endpoint?: string; keys?: { p256dh?: string; auth?: string } };
  }>();
  const endpoint = payload.subscription?.endpoint || "";
  const p256dh = payload.subscription?.keys?.p256dh || "";
  const auth = payload.subscription?.keys?.auth || "";
  if (!endpoint || !p256dh || !auth) return json({ error: "Invalid push subscription" }, 400);
  await ensurePushTables(env);
  const now = new Date().toISOString();
  await env.DB.prepare(
    `INSERT INTO push_subscriptions (endpoint, p256dh, auth, created_at, updated_at)
     VALUES (?, ?, ?, ?, ?)
     ON CONFLICT(endpoint) DO UPDATE SET
       p256dh = excluded.p256dh,
       auth = excluded.auth,
       updated_at = excluded.updated_at`,
  ).bind(endpoint, p256dh, auth, now, now).run();
  return json({ ok: true });
}

async function deletePushSubscription(request: Request, env: Env) {
  const payload = await request.json<{ endpoint?: string }>();
  if (!payload.endpoint) return json({ error: "Missing endpoint" }, 400);
  await ensurePushTables(env);
  await env.DB.prepare("DELETE FROM push_subscriptions WHERE endpoint = ?").bind(payload.endpoint).run();
  return json({ ok: true });
}

async function sendUpdatePush(request: Request, env: Env) {
  const payload = await request.json<{
    baseMonth?: string;
    reportDate?: string;
    syncSlot?: string;
    changedRanges?: string[];
  }>();

  const baseMonth = payload.baseMonth || "";
  const reportDate = payload.reportDate || "";
  const syncSlot = String(payload.syncSlot || "manual").trim();
  const changedRanges = Array.isArray(payload.changedRanges)
    ? payload.changedRanges.map((value) => String(value || "").trim()).filter(Boolean)
    : [];

  if (
    !/^\d{4}-\d{2}$/.test(baseMonth) ||
    !/^\d{4}-\d{2}-\d{2}$/.test(reportDate) ||
    !/^[A-Za-z0-9_-]{1,32}$/.test(syncSlot)
  ) {
    return json({ error: "Invalid update notification payload" }, 400);
  }

  if (!env.VAPID_PUBLIC_KEY || !env.VAPID_PRIVATE_KEY) {
    return json({ error: "VAPID secrets are not configured" }, 503);
  }

  await ensurePushTables(env);

  // 같은 날짜라도 08:00 / 16:30 / manual은 각각 별개의 알림입니다.
  const notificationKey = `${reportDate}:${syncSlot}`;
  const existing = await env.DB.prepare(
    "SELECT notification_key FROM push_notifications_v2 WHERE notification_key = ? LIMIT 1",
  ).bind(notificationKey).first();

  if (existing) {
    return json({ ok: true, duplicate: true, sent: 0, notificationKey });
  }

  const subscriptions = await env.DB.prepare(
    "SELECT endpoint, p256dh, auth FROM push_subscriptions ORDER BY created_at",
  ).all<{ endpoint: string; p256dh: string; auth: string }>();

  webpush.setVapidDetails(
    env.VAPID_SUBJECT || "mailto:admin@ablab.co.kr",
    env.VAPID_PUBLIC_KEY,
    env.VAPID_PRIVATE_KEY,
  );

  const slotLabel =
    syncSlot === "0800"
      ? "오전 8시"
      : syncSlot === "1630"
        ? "오후 4시 30분"
        : "수동";

  const rangeText = changedRanges.length
    ? ` 변경 범위: ${changedRanges.join(", ")}`
    : "";

  const notification = JSON.stringify({
    title: "Sales Report 업데이트 완료",
    body: `${slotLabel} 매출 데이터가 최신 정보로 반영되었습니다.${rangeText}`,
    tag: `sales-report-${reportDate}-${syncSlot}`,
    url: "/",
    syncSlot,
    reportDate,
  });

  let sent = 0;
  const expired: string[] = [];

  for (const row of subscriptions.results || []) {
    try {
      await webpush.sendNotification(
        { endpoint: row.endpoint, keys: { p256dh: row.p256dh, auth: row.auth } },
        notification,
        { TTL: 60 * 60 * 24 },
      );
      sent += 1;
    } catch (error) {
      const statusCode = Number((error as { statusCode?: number }).statusCode || 0);
      if (statusCode === 404 || statusCode === 410) expired.push(row.endpoint);
    }
  }

  if (expired.length) {
    await env.DB.batch(
      expired.map((endpoint) =>
        env.DB.prepare("DELETE FROM push_subscriptions WHERE endpoint = ?").bind(endpoint),
      ),
    );
  }

  await env.DB.prepare(
    `INSERT INTO push_notifications_v2
     (notification_key, report_date, base_month, sync_slot, sent_count, created_at)
     VALUES (?, ?, ?, ?, ?, ?)`,
  ).bind(
    notificationKey,
    reportDate,
    baseMonth,
    syncSlot,
    sent,
    new Date().toISOString(),
  ).run();

  return json({
    ok: true,
    duplicate: false,
    sent,
    removed: expired.length,
    notificationKey,
  });
}

// Administrator membership in separate D1 tables (never in shared sales settings).
const ADMIN_BOOTSTRAP = ["sjyu@ablabkorea.com", "scm@ablabkorea.com"];
const normalizeAdminEmail = (value: unknown): string => typeof value === "string" ? value.trim().toLowerCase() : "";
async function ensureAdminTables(env: Env) {
  await env.DB.prepare(`CREATE TABLE IF NOT EXISTS ablab_admin_users (
    email TEXT PRIMARY KEY, created_at TEXT NOT NULL, created_by TEXT NOT NULL
  )`).run();
  await env.DB.prepare(`CREATE TABLE IF NOT EXISTS ablab_admin_audit (
    id INTEGER PRIMARY KEY AUTOINCREMENT, email TEXT NOT NULL, action TEXT NOT NULL,
    actor TEXT NOT NULL, created_at TEXT NOT NULL
  )`).run();
  // Initial bootstrap only. Once a row exists, additions/removals are persistent.
  const count = await env.DB.prepare("SELECT COUNT(*) AS n FROM ablab_admin_users").first<{n:number}>();
  const history = await env.DB.prepare("SELECT COUNT(*) AS n FROM ablab_admin_audit").first<{n:number}>();
  if (Number(count?.n || 0) === 0 && Number(history?.n || 0) === 0) {
    const now = new Date().toISOString();
    for (const email of ADMIN_BOOTSTRAP) {
      await env.DB.prepare("INSERT OR IGNORE INTO ablab_admin_users (email, created_at, created_by) VALUES (?,?,?)")
        .bind(email,now,"bootstrap").run();
    }
  }
}
async function adminUserRequest(request: Request, env: Env, path: string, url: URL): Promise<Response> {
  await ensureAdminTables(env);
  if (path === "/admin-users/check" && request.method === "GET") {
    const email = normalizeAdminEmail(url.searchParams.get("email"));
    if (!email) return json({isAdmin:false});
    const row = await env.DB.prepare("SELECT email FROM ablab_admin_users WHERE email=?").bind(email).first();
    return json({isAdmin:!!row});
  }
  const actor = normalizeAdminEmail(request.headers.get("X-ABL-Authenticated-Actor"));
  if (!actor) return json({error:"Verified Microsoft identity required"},403);
  const auth = await env.DB.prepare("SELECT email FROM ablab_admin_users WHERE email=?").bind(actor).first();
  if (!auth) return json({error:"Administrator required"},403);
  if (request.method === "GET") {
    const users = await env.DB.prepare("SELECT email,created_at,created_by FROM ablab_admin_users ORDER BY email").all();
    const audit = await env.DB.prepare("SELECT email,action,actor,created_at FROM ablab_admin_audit ORDER BY id DESC LIMIT 50").all();
    return json({users:users.results || [],audit:audit.results || []});
  }
  if (request.method !== "POST") return json({error:"Method not allowed"},405);
  const body = await request.json<{email?:string;action?:string}>();
  const email = normalizeAdminEmail(body.email);
  if (!/^[a-z0-9._%+-]+@ablabkorea\.com$/.test(email) || email.length > 254) return json({error:"Only company Microsoft emails are allowed"},400);
  if (body.action !== "add" && body.action !== "remove") return json({error:"Invalid action"},400);
  if (body.action === "remove") {
  }
  const now = new Date().toISOString();
  if (body.action === "add") {
    const result = await env.DB.prepare("INSERT OR IGNORE INTO ablab_admin_users(email,created_at,created_by) VALUES(?,?,?)")
      .bind(email,now,actor).run();
    if (!result.meta?.changes) return json({ok:true,changed:false});
  } else {
    // SQLite checks the last-admin invariant atomically with DELETE.
    const result = await env.DB.prepare("DELETE FROM ablab_admin_users WHERE email=? AND (SELECT COUNT(*) FROM ablab_admin_users)>1").bind(email).run();
    if (!result.meta?.changes) {
      const stillAdmin = await env.DB.prepare("SELECT 1 AS ok FROM ablab_admin_users WHERE email=?").bind(email).first();
      if (stillAdmin) return json({error:"Last administrator cannot be removed"},409);
      return json({ok:true,changed:false});
    }
  }
  await env.DB.prepare("INSERT INTO ablab_admin_audit(email,action,actor,created_at) VALUES(?,?,?,?)")
    .bind(email,body.action,actor,now).run();
  return json({ok:true,changed:true});
}


// Monthly EST notes are separate from amount/lock records. All writes use a
// per-record revision, so one coworker cannot overwrite another's changes.
async function ensureEstNoteTables(env: Env) {
  await env.DB.batch([
    env.DB.prepare(`CREATE TABLE IF NOT EXISTS ablab_est_notes (
      month TEXT NOT NULL, store_code TEXT NOT NULL, content TEXT NOT NULL,
      revision INTEGER NOT NULL DEFAULT 1, updated_by TEXT NOT NULL,
      updated_at TEXT NOT NULL, PRIMARY KEY(month,store_code))`),
    env.DB.prepare(`CREATE TABLE IF NOT EXISTS ablab_est_note_history (
      id INTEGER PRIMARY KEY AUTOINCREMENT, month TEXT NOT NULL,
      store_code TEXT NOT NULL, old_content TEXT NOT NULL,
      new_content TEXT NOT NULL, actor TEXT NOT NULL, changed_at TEXT NOT NULL)`),
    env.DB.prepare(`CREATE INDEX IF NOT EXISTS idx_ablab_est_note_history_lookup
      ON ablab_est_note_history(month,store_code,id)`),
  ]);
}
type EstNoteRow = {month:string;store_code:string;content:string;revision:number;updated_by:string;updated_at:string};
async function estNoteRequest(request: Request, env: Env, url: URL): Promise<Response> {
  const actor = (request.headers.get('X-ABL-Authenticated-Actor') || '').trim().toLowerCase();
  if (!/^[a-z0-9._%+-]+@ablabkorea\.com$/.test(actor)) return json({error:'Verified company login required'},403);
  await ensureEstNoteTables(env);
  if (request.method === 'GET') {
    const month = url.searchParams.get('month') || '';
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) return json({error:'Invalid month'},400);
    const rows = await env.DB.prepare('SELECT month,store_code,content,revision,updated_by,updated_at FROM ablab_est_notes WHERE month=?').bind(month).all();
    return json({notes:rows.results || []});
  }
  if (request.method !== 'PUT') return json({error:'Method not allowed'},405);
  let input: {month?:unknown;storeCode?:unknown;content?:unknown;revision?:unknown};
  try { input = await request.json(); } catch { return json({error:'Invalid JSON'},400); }
  const month = String(input.month || '');
  const storeCode = String(input.storeCode || '').trim();
  const content = String(input.content ?? '').trim();
  const expectedRevision = Number(input.revision);
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month) || !storeCode || storeCode.length > 100 ||
      typeof input.content !== 'string' || content.length > 3000 ||
      !Number.isSafeInteger(expectedRevision) || expectedRevision < 0)
    return json({error:'Invalid note data'},400);
  const current = await env.DB.prepare('SELECT month,store_code,content,revision,updated_by,updated_at FROM ablab_est_notes WHERE month=? AND store_code=?')
    .bind(month,storeCode).first<EstNoteRow>();
  if ((current?.revision || 0) !== expectedRevision)
    return json({error:'NOTE_CONFLICT',current:current || null},409);
  const now = new Date().toISOString();
  if (!current) {
    // Revision zero must only insert, never replace a coworker's concurrent insert.
    const inserted = await env.DB.prepare('INSERT OR IGNORE INTO ablab_est_notes(month,store_code,content,revision,updated_by,updated_at) VALUES(?,?,?,1,?,?)')
      .bind(month,storeCode,content,actor,now).run();
    if (!inserted.meta?.changes) return json({error:'NOTE_CONFLICT'},409);
  } else {
    const updated = await env.DB.prepare('UPDATE ablab_est_notes SET content=?,revision=revision+1,updated_by=?,updated_at=? WHERE month=? AND store_code=? AND revision=?')
      .bind(content,actor,now,month,storeCode,expectedRevision).run();
    if (!updated.meta?.changes) return json({error:'NOTE_CONFLICT'},409);
  }
  await env.DB.prepare('INSERT INTO ablab_est_note_history(month,store_code,old_content,new_content,actor,changed_at) VALUES(?,?,?,?,?,?)')
    .bind(month,storeCode,current?.content || '',content,actor,now).run();
  const saved = await env.DB.prepare('SELECT month,store_code,content,revision,updated_by,updated_at FROM ablab_est_notes WHERE month=? AND store_code=?')
    .bind(month,storeCode).first<EstNoteRow>();
  return json({note:saved});
}

export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    if (!authorized(request, env)) return json({ error: "Unauthorized" }, 401);
    const url = new URL(request.url);
    const path = url.pathname.replace(/\/+$/, "") || "/";
    try {
      if (path === "/est-notes") return estNoteRequest(request, env, url);
      if (path === "/admin-users" || path === "/admin-users/check") {
        return adminUserRequest(request, env, path, url);
      }
      if (request.method === "GET" && path === "/health") {
        const row = await env.DB.prepare("SELECT 1 AS ok").first();
        return json({ ok: true, database: "ablab-sales-db", result: row });
      }
      if (request.method === "POST" && path === "/ests/patch") return patchEsts(request, env);
      if (path.startsWith("/settings/")) {
        const key = decodeURIComponent(path.slice("/settings/".length));
        if (!key) return json({ error: "Missing key" }, 400);
        if (request.method === "GET") return getSetting(env, key);
        // Prevent legacy whole-list writers from silently overwriting newer EST edits.
        if (request.method === "PUT" && key === EST_SETTING_KEY) {
          return json({error: "EST_SAFE_PATCH_REQUIRED"}, 409);
        }
        if (request.method === "PUT") return putSetting(request, env, key);
      }
      if (request.method === "GET" && path === "/sales") return getSales(url, env, ctx);
      if (request.method === "GET" && path === "/sales/prior-year-store-history") return getPriorYearStoreHistory(url, env);
      if (request.method === "POST" && path === "/sales/replace") return replaceSales(request, env, ctx);
      if (request.method === "POST" && path === "/sales/delete-date") return deleteSalesDate(request, env, ctx);
      if (request.method === "POST" && path === "/sales/cache-purge") return purgeSalesCache(request, env, ctx);
      if (request.method === "GET" && path === "/push/public-key") {
        if (!env.VAPID_PUBLIC_KEY) return json({ error: "VAPID public key is not configured" }, 503);
        return json({ publicKey: env.VAPID_PUBLIC_KEY });
      }
      if (request.method === "POST" && path === "/push/subscribe") return savePushSubscription(request, env);
      if (request.method === "DELETE" && path === "/push/subscribe") return deletePushSubscription(request, env);
      if (request.method === "POST" && path === "/push/notify") return sendUpdatePush(request, env);
      return json({ error: "Not found" }, 404);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      return json({ error: "Internal error", detail: message }, 500);
    }
  },
};
