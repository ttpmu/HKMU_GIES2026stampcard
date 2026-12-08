/**
 * Cloudflare Pages Function — /api/sync-record
 * Server-side secure proxy between the HKMU GIES 2026 web app and Google Apps Script.
 *
 * Security controls:
 * - Keeps GOOGLE_SCRIPT_WEBHOOK_URL and SYNC_SECRET strictly in Cloudflare encrypted env vars
 *   (never exposed in client HTML/JS).
 * - Enforces same-origin checks on POST requests.
 * - Rejects oversized payloads (> 32 KB) and enforces strict action/field allowlists.
 * - Verifies staff PIN server-side (timing-safe) for "verify" actions.
 */

const MAX_BODY_BYTES = 32768;
const ALLOWED_POST_ACTIONS = new Set(["register", "submit_survey", "verify", "logout"]);

const SECURITY_HEADERS = {
  "Cache-Control": "no-store",
  "X-Content-Type-Options": "nosniff"
};

function jsonResponse(data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      ...SECURITY_HEADERS
    }
  });
}

function timingSafeEqual(a, b) {
  const sa = String(a ?? "");
  const sb = String(b ?? "");
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

function isAllowedOrigin(request) {
  const origin = request.headers.get("Origin");
  if (!origin) return true; // Same-origin non-CORS or server check without Origin header
  try {
    const reqOrigin = new URL(request.url).origin;
    return origin === reqOrigin;
  } catch {
    return false;
  }
}

export async function onRequestGet(context) {
  const { request, env } = context;
  const webhookUrl = String(env.GOOGLE_SCRIPT_WEBHOOK_URL || "").trim();
  const syncSecret = String(env.SYNC_SECRET || "").trim();

  if (!webhookUrl) {
    return jsonResponse(
      { ok: false, configured: false, error: "Backend webhook is not configured" },
      503
    );
  }

  try {
    const reqUrl = new URL(request.url);
    const action = String(reqUrl.searchParams.get("action") || "questions").trim().toLowerCase();
    if (action !== "questions") {
      return jsonResponse({ ok: false, error: "Unsupported GET action" }, 400);
    }

    const upstream = new URL(webhookUrl);
    upstream.searchParams.set("action", "questions");
    if (syncSecret) {
      upstream.searchParams.set("secret", syncSecret);
    }

    const upstreamRes = await fetch(upstream.toString(), {
      method: "GET",
      redirect: "follow"
    });
    const rawText = await upstreamRes.text();

    let parsed;
    try {
      parsed = JSON.parse(rawText);
    } catch {
      parsed = { ok: false, error: "Invalid JSON from Google Sheets" };
    }

    if (!upstreamRes.ok || parsed.ok === false) {
      return jsonResponse(
        { ok: false, error: parsed.error || `Upstream error (${upstreamRes.status})` },
        502
      );
    }

    return jsonResponse(parsed, 200);
  } catch {
    return jsonResponse({ ok: false, error: "Failed to fetch survey questions" }, 502);
  }
}

export async function onRequestPost(context) {
  const { request, env } = context;

  if (!isAllowedOrigin(request)) {
    return jsonResponse({ ok: false, error: "Forbidden origin" }, 403);
  }

  const webhookUrl = String(env.GOOGLE_SCRIPT_WEBHOOK_URL || "").trim();
  const syncSecret = String(env.SYNC_SECRET || "").trim();

  if (!webhookUrl) {
    return jsonResponse(
      { ok: false, configured: false, error: "Backend webhook is not configured" },
      503
    );
  }

  const contentLength = Number(request.headers.get("Content-Length") || "0");
  if (contentLength > MAX_BODY_BYTES) {
    return jsonResponse({ ok: false, error: "Payload too large" }, 413);
  }

  let rawBody;
  try {
    rawBody = await request.text();
  } catch {
    return jsonResponse({ ok: false, error: "Failed to read request body" }, 400);
  }

  if (!rawBody || rawBody.length > MAX_BODY_BYTES) {
    return jsonResponse({ ok: false, error: "Invalid or oversized payload" }, 400);
  }

  let body;
  try {
    body = JSON.parse(rawBody);
  } catch {
    return jsonResponse({ ok: false, error: "Invalid JSON payload" }, 400);
  }

  if (!body || typeof body !== "object" || Array.isArray(body)) {
    return jsonResponse({ ok: false, error: "Payload must be a JSON object" }, 400);
  }

  const action = String(body.action || "verify").trim().toLowerCase();
  if (!ALLOWED_POST_ACTIONS.has(action)) {
    return jsonResponse({ ok: false, error: "Invalid action" }, 400);
  }

  // Staff verification requires server-side PIN validation
  if (action === "verify") {
    const expectedPin = String(env.STAFF_PIN || "1234").trim();
    if (!timingSafeEqual(String(body.staffPin || ""), expectedPin)) {
      return jsonResponse({ ok: false, error: "Unauthorized staff PIN" }, 401);
    }
  }

  const record = (body.record && typeof body.record === "object" && !Array.isArray(body.record))
    ? body.record
    : {};

  if (action === "register" && !String(record.name || "").trim()) {
    return jsonResponse({ ok: false, error: "Missing required field (name)" }, 400);
  }
  if (action === "verify" && (!String(record.name || "").trim() || !String(record.userId || "").trim())) {
    return jsonResponse({ ok: false, error: "Missing required fields" }, 400);
  }

  let forwardPayload;
  if (action === "register") {
    forwardPayload = {
      secret: syncSecret,
      action: "register",
      record: {
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name || "").slice(0, 50),
        gender: String(record.gender || "").slice(0, 32),
        age: String(record.age || "").slice(0, 16)
      }
    };
  } else if (action === "submit_survey") {
    const answers = Array.isArray(record.answers)
      ? record.answers.slice(0, 50).map((item) => ({
          qNo: item && item.qNo !== undefined ? String(item.qNo).slice(0, 10) : "",
          question: item ? String(item.question || "").slice(0, 300) : "",
          answer: item ? String(item.answer || "").slice(0, 500) : ""
        }))
      : [];

    forwardPayload = {
      secret: syncSecret,
      action: "submit_survey",
      record: {
        userId: String(record.userId || record.serial || "").slice(0, 32),
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name || "").slice(0, 50),
        gender: String(record.gender || "").slice(0, 32),
        age: String(record.age || "").slice(0, 16),
        progress: String(record.progress || "").slice(0, 16),
        station: String(record.station || "").slice(0, 32),
        stampedAt: String(record.stampedAt || "").slice(0, 32),
        summary: String(record.summary || "").slice(0, 1000),
        stamp1_taichi_time: String(record.stamp1_taichi_time || "").slice(0, 32),
        stamp2_survey1_time: String(record.stamp2_survey1_time || "").slice(0, 32),
        survey1_answer: String(record.survey1_answer || "").slice(0, 1000),
        stamp3_survey2_time: String(record.stamp3_survey2_time || "").slice(0, 32),
        survey2_answer: String(record.survey2_answer || "").slice(0, 1000),
        answers
      }
    };
  } else if (action === "logout") {
    forwardPayload = {
      secret: syncSecret,
      action: "logout",
      record: {
        userId: String(record.userId || record.serial || "").slice(0, 32),
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name || "").slice(0, 50),
        gender: String(record.gender || "").slice(0, 32),
        age: String(record.age || "").slice(0, 16),
        progress: String(record.progress || "").slice(0, 16),
        stamp1_taichi_time: String(record.stamp1_taichi_time || "").slice(0, 32),
        stamp2_survey1_time: String(record.stamp2_survey1_time || "").slice(0, 32),
        survey1_answer: String(record.survey1_answer || "").slice(0, 1000),
        stamp3_survey2_time: String(record.stamp3_survey2_time || "").slice(0, 32),
        survey2_answer: String(record.survey2_answer || "").slice(0, 1000),
        status: "未完成(用戶已登出)"
      }
    };
  } else {
    forwardPayload = {
      secret: syncSecret,
      action: "verify",
      record: {
        userId: String(record.userId || "").slice(0, 32),
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name || "").slice(0, 50),
        gender: String(record.gender || "").slice(0, 32),
        age: String(record.age || "").slice(0, 16),
        progress: String(record.progress || "").slice(0, 16),
        stamp1_taichi_time: String(record.stamp1_taichi_time || "").slice(0, 32),
        stamp2_survey1_time: String(record.stamp2_survey1_time || "").slice(0, 32),
        survey1_answer: String(record.survey1_answer || "").slice(0, 1000),
        stamp3_survey2_time: String(record.stamp3_survey2_time || "").slice(0, 32),
        survey2_answer: String(record.survey2_answer || "").slice(0, 1000),
        verifiedAt: String(record.verifiedAt || "").slice(0, 32),
        status: String(record.status || "").slice(0, 64),
        note: String(record.note || "").slice(0, 200)
      }
    };
  }

  try {
    const upstreamRes = await fetch(webhookUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(forwardPayload),
      redirect: "follow"
    });

    const respText = await upstreamRes.text();
    let parsed;
    try {
      parsed = JSON.parse(respText);
    } catch {
      parsed = { ok: false, error: "Invalid JSON from Google Sheets" };
    }

    if (!upstreamRes.ok || parsed.ok === false) {
      return jsonResponse(
        { ok: false, error: parsed.error || `Upstream error (${upstreamRes.status})` },
        502
      );
    }

    return jsonResponse({
      ok: true,
      action,
      serial: parsed.serial || "",
      row: parsed.row || null,
      syncedAt: new Date().toISOString()
    });
  } catch {
    return jsonResponse({ ok: false, error: "Failed to reach Google Sheets backend" }, 502);
  }
}

export async function onRequest() {
  return jsonResponse({ ok: false, error: "Method Not Allowed" }, 405);
}
