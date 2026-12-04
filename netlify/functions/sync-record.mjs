/**
 * Netlify Serverless Function (v2) — /api/sync-record
 * 接收前端「認證完成」的核銷資料，驗證工作人員密碼後，
 * 安全轉發至 Google Apps Script Web App，寫入 Google Drive 的 CSV 檔案。
 *
 * 需要在 Netlify 設定的環境變數（Scope 勾選 Functions）：
 *   1. GOOGLE_SCRIPT_WEBHOOK_URL : Google Apps Script 部署後的 Web App URL (https://script.google.com/macros/s/.../exec)
 *   2. SYNC_SECRET               : （選填）與 Google Apps Script 約定的密鑰，防止未授權寫入
 *   3. STAFF_PIN                 : （選填）人員核算密碼，預設為 "1234"
 */

export default async (req) => {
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

  const expectedPin = Netlify.env.get("STAFF_PIN") || "1234";
  if (String(body.staffPin || "") !== expectedPin) {
    return Response.json(
      { ok: false, error: "Unauthorized staff PIN" },
      { status: 401 }
    );
  }

  const webhookUrl = Netlify.env.get("GOOGLE_SCRIPT_WEBHOOK_URL");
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
  if (!record.userId || !record.name) {
    return Response.json(
      { ok: false, error: "Missing required fields (userId, name)" },
      { status: 400 }
    );
  }

  const syncSecret = Netlify.env.get("SYNC_SECRET") || "";
  const forwardPayload = {
    secret: syncSecret,
    record: {
      userId: String(record.userId).slice(0, 64),
      name: String(record.name).slice(0, 64),
      gender: String(record.gender || "").slice(0, 32),
      age: String(record.age || "").slice(0, 16),
      progress: String(record.progress || "").slice(0, 16),
      stamp1_taichi_time: String(record.stamp1_taichi_time || "").slice(0, 32),
      stamp2_survey1_time: String(record.stamp2_survey1_time || "").slice(0, 32),
      survey1_answer: String(record.survey1_answer || "").slice(0, 200),
      stamp3_survey2_time: String(record.stamp3_survey2_time || "").slice(0, 32),
      survey2_answer: String(record.survey2_answer || "").slice(0, 200),
      verifiedAt: String(record.verifiedAt || new Date().toISOString()).slice(0, 32),
      note: String(record.note || "感謝參與本次活動！").slice(0, 200)
    }
  };

  try {
    // Google Apps Script Web App returns 302 redirect to script.googleusercontent.com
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
      fileName: parsed.fileName || "ERC_gies2026_Records.csv",
      fileUrl: parsed.fileUrl || "",
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return Response.json(
      { ok: false, error: err?.message || "Failed to reach Google Drive backend" },
      { status: 502 }
    );
  }
};

export const config = {
  path: "/api/sync-record",
  method: ["POST"]
};
