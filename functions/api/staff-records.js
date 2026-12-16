/**
 * Cloudflare Pages Function — /api/staff-records
 * Password-protected read-only staff dashboard API for HKMU GIES 2026 Booth A418.
 *
 * Security controls:
 * - POST-only (password is never placed in URL query strings or access logs).
 * - Same-origin check blocks third-party cross-site requests.
 * - Timing-safe verification against Cloudflare encrypted STAFF_VIEWER_PASSWORD secret.
 * - Forwards server-side SYNC_SECRET to Google Apps Script (never exposed to browser).
 * - Strict no-store & noindex response headers.
 */

const SECURITY_HEADERS = {
  "Cache-Control": "no-store, no-cache, must-revalidate",
  "Pragma": "no-cache",
  "X-Content-Type-Options": "nosniff",
  "X-Robots-Tag": "noindex, nofollow"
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
  if (!origin) return true;
  try {
    return origin === new URL(request.url).origin;
  } catch {
    return false;
  }
}

export async function onRequestPost(context) {
  const { request, env } = context;

  if (!isAllowedOrigin(request)) {
    return jsonResponse({ ok: false, error: "Forbidden origin" }, 403);
  }

  const webhookUrl = String(env.GOOGLE_SCRIPT_WEBHOOK_URL || "").trim();
  const syncSecret = String(env.SYNC_SECRET || "").trim();
  const expectedPassword = String(env.STAFF_VIEWER_PASSWORD || "").trim();

  if (!webhookUrl || !expectedPassword) {
    return jsonResponse({ ok: false, error: "Staff viewer is not configured" }, 503);
  }

  let body;
  try {
    const raw = await request.text();
    if (!raw || raw.length > 2048) {
      return jsonResponse({ ok: false, error: "Invalid payload" }, 400);
    }
    body = JSON.parse(raw);
  } catch {
    return jsonResponse({ ok: false, error: "Malformed JSON" }, 400);
  }

  const providedPassword = String(body && body.password ? body.password : "").trim();
  if (!providedPassword || !timingSafeEqual(providedPassword, expectedPassword)) {
    // Small delay on invalid password to slow brute-force attempts
    await new Promise((r) => setTimeout(r, 450));
    return jsonResponse({ ok: false, error: "密碼錯誤，請重新輸入" }, 401);
  }

  try {
    const upstreamRes = await fetch(webhookUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        secret: syncSecret,
        action: "list_records"
      }),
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

    const sheetUrl = String(env.GOOGLE_SHEET_VIEW_URL || "").trim();
    const rawRows = Array.isArray(parsed.rows) ? parsed.rows : [];
    const normalizedRows = rawRows.map((row) => {
      const st = String(row && row.status ? row.status : "").trim();
      return {
        ...row,
        status: (!st || st === "進行中") ? "未完成" : st
      };
    });

    return jsonResponse({
      ok: true,
      updatedAt: parsed.updatedAt || "",
      sheetUrl,
      stats: parsed.stats || { total: 0, completed: 0, partialGift: 0, loggedOut: 0, inProgress: 0 },
      rows: normalizedRows
    });
  } catch {
    return jsonResponse({ ok: false, error: "Failed to load records from Google Sheets" }, 502);
  }
}

export async function onRequest() {
  return jsonResponse({ ok: false, error: "Method Not Allowed" }, 405);
}
