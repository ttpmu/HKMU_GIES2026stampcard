/**
 * Netlify Serverless Function (v2) — /api/sync-record
 * 1. GET ?action=questions        ：從 Google Sheets「問卷題目」分頁動態讀取最新問卷題目。
 * 2. POST action === "register"   ：新用戶首頁註冊，寫入 Google Sheets 新列並回傳 3 位數順排流水號（001, 002...）。
 * 3. POST action === "submit_survey"：參加者送出問卷，即時更新「參加者紀錄」同一列並寫入「問卷回覆明細」。
 * 4. POST action === "verify"（預設）：驗證工作人員 PIN 後，更新 Google Sheets 核銷資料。
 */

export default async (req) => {
  const webhookUrl = Netlify.env.get("GOOGLE_SCRIPT_WEBHOOK_URL");

  // GET: Fetch dynamic survey questions from Google Sheets "問卷題目" tab
  if (req.method === "GET") {
    if (!webhookUrl) {
      return Response.json(
        { ok: false, configured: false, error: "GOOGLE_SCRIPT_WEBHOOK_URL is not configured" },
        { status: 503 }
      );
    }
    try {
      const reqUrl = new URL(req.url);
      const action = reqUrl.searchParams.get("action") || "questions";
      const syncSecret = Netlify.env.get("SYNC_SECRET") || "";
      const upstream = new URL(webhookUrl);
      upstream.searchParams.set("action", action);
      if (syncSecret) {
        upstream.searchParams.set("secret", syncSecret);
      }
      const upstreamRes = await fetch(upstream.toString(), { method: "GET", redirect: "follow" });
      const rawText = await upstreamRes.text();
      let parsed;
      try {
        parsed = JSON.parse(rawText);
      } catch {
        parsed = { ok: false, error: "Invalid JSON from Google Sheets" };
      }
      if (!upstreamRes.ok || parsed.ok === false) {
        return Response.json(
          { ok: false, error: parsed.error || `Upstream error (${upstreamRes.status})` },
          { status: 502 }
        );
      }
      return Response.json(parsed, {
        headers: { "Cache-Control": "no-store" }
      });
    } catch (err) {
      return Response.json(
        { ok: false, error: err?.message || "Failed to fetch survey questions" },
        { status: 502 }
      );
    }
  }

  if (req.method !== "POST") {
    return Response.json(
      { ok: false, error: "Method Not Allowed" },
      { status: 405 }
    );
  }

  let body;
  try {
    body = await req.json();
  } catch {
    return Response.json(
      { ok: false, error: "Invalid JSON payload" },
      { status: 400 }
    );
  }

  const action = String(body.action || "verify").trim().toLowerCase();

  // 僅工作人員核銷需要驗證 PIN；註冊、送出問卷與登出紀錄無需工作人員 PIN
  if (action !== "register" && action !== "submit_survey" && action !== "logout") {
    const expectedPin = Netlify.env.get("STAFF_PIN") || "1234";
    if (String(body.staffPin || "") !== expectedPin) {
      return Response.json(
        { ok: false, error: "Unauthorized staff PIN" },
        { status: 401 }
      );
    }
  }

  if (!webhookUrl) {
    return Response.json(
      {
        ok: false,
        configured: false,
        error: "GOOGLE_SCRIPT_WEBHOOK_URL is not configured in Netlify environment variables"
      },
      { status: 503 }
    );
  }

  const record = body.record || {};
  if (action === "register" && !record.name) {
    return Response.json({ ok: false, error: "Missing required field (name)" }, { status: 400 });
  }
  if (action === "verify" && (!record.name || !record.userId)) {
    return Response.json({ ok: false, error: "Missing required fields" }, { status: 400 });
  }

  const syncSecret = Netlify.env.get("SYNC_SECRET") || "";
  let forwardPayload;

  if (action === "register") {
    forwardPayload = {
      secret: syncSecret,
      action: "register",
      record: {
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name).slice(0, 64),
        gender: String(record.gender || "").slice(0, 32),
        age: String(record.age || "").slice(0, 16)
      }
    };
  } else if (action === "submit_survey") {
    forwardPayload = {
      secret: syncSecret,
      action: "submit_survey",
      record: {
        userId: String(record.userId || record.serial || "").slice(0, 32),
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name || "").slice(0, 64),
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
        answers: Array.isArray(record.answers) ? record.answers.slice(0, 50) : []
      }
    };
  } else if (action === "logout") {
    forwardPayload = {
      secret: syncSecret,
      action: "logout",
      record: {
        userId: String(record.userId || record.serial || "").slice(0, 32),
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name || "").slice(0, 64),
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
        userId: String(record.userId).slice(0, 64),
        registeredAt: String(record.registeredAt || "").slice(0, 32),
        name: String(record.name).slice(0, 64),
        gender: String(record.gender || "").slice(0, 32),
        age: String(record.age || "").slice(0, 16),
        progress: String(record.progress || "").slice(0, 16),
        stamp1_taichi_time: String(record.stamp1_taichi_time || "").slice(0, 32),
        stamp2_survey1_time: String(record.stamp2_survey1_time || "").slice(0, 32),
        survey1_answer: String(record.survey1_answer || "").slice(0, 1000),
        stamp3_survey2_time: String(record.stamp3_survey2_time || "").slice(0, 32),
        survey2_answer: String(record.survey2_answer || "").slice(0, 1000),
        verifiedAt: String(record.verifiedAt || new Date().toISOString()).slice(0, 32),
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

    const rawText = await upstreamRes.text();
    let parsed;
    try {
      parsed = JSON.parse(rawText);
    } catch {
      parsed = { ok: upstreamRes.ok, raw: rawText.slice(0, 300) };
    }

    if (!upstreamRes.ok || parsed.ok === false) {
      return Response.json(
        {
          ok: false,
          error: parsed.error || `Upstream error (${upstreamRes.status})`
        },
        { status: 502 }
      );
    }

    return Response.json({
      ok: true,
      action,
      serial: parsed.serial || "",
      row: parsed.row || null,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return Response.json(
      { ok: false, error: err?.message || "Failed to reach Google Sheets backend" },
      { status: 502 }
    );
  }
};

export const config = {
  path: "/api/sync-record",
  method: ["GET", "POST"]
};
