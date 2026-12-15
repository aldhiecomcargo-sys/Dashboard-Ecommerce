// Netlify Function: netlify/functions/sync-feishu-sheets.js
// Memicu workflow GitHub Actions secara instan (<1 detik, bebas timeout 10 detik Netlify)
// ATAU jika dataset masih kecil / pakai server sendiri, dapat diarahkan ke webhook.
//
// Environment Variables di Netlify:
//   GH_TOKEN       = GitHub Personal Access Token (izin: repo & workflow)
//   GH_REPO        = "username/nama-repo" (contoh: "jtcargo-id/ecommerce-dashboard")
//   GH_WORKFLOW_ID = "sync-feishu.yml" (opsional, default sync-feishu.yml)
//   GH_REF         = "main" (opsional, default main)

exports.handler = async (event) => {
  if (event.httpMethod !== "POST") {
    return {
      statusCode: 405,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ok: false, error: "Method Not Allowed" }),
    };
  }

  let body = {};
  try {
    body = JSON.parse(event.body || "{}");
  } catch {}

  const spreadsheetToken = String(body.spreadsheetToken || process.env.FEISHU_SPREADSHEET_TOKEN || "Oi4vsCckDhxQbDtrlCLlSBnHgjA").trim();
  const ghToken = process.env.GH_TOKEN || "";
  const ghRepo = process.env.GH_REPO || "";
  const workflowId = process.env.GH_WORKFLOW_ID || "sync-feishu.yml";
  const ghRef = process.env.GH_REF || "main";

  if (!ghToken || !ghRepo) {
    return {
      statusCode: 500,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        ok: false,
        error: "Environment variable GH_TOKEN / GH_REPO belum diatur di Netlify Site Settings.",
      }),
    };
  }

  try {
    const apiUrl = `https://api.github.com/repos/${ghRepo}/actions/workflows/${encodeURIComponent(workflowId)}/dispatches`;
    const resp = await fetch(apiUrl, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${ghToken}`,
        Accept: "application/vnd.github+json",
        "Content-Type": "application/json",
        "User-Agent": "JT-Cargo-Dashboard-Sync",
      },
      body: JSON.stringify({
        ref: ghRef,
        inputs: {
          spreadsheet_token: spreadsheetToken,
          requested_at: String(body.requestedAt || new Date().toISOString()),
        },
      }),
    });

    if (!resp.ok) {
      const errTxt = await resp.text().catch(() => "");
      return {
        statusCode: resp.status,
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          ok: false,
          error: `GitHub dispatch gagal (HTTP ${resp.status}): ${errTxt.slice(0, 180)}`,
        }),
      };
    }

    return {
      statusCode: 200,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        ok: true,
        mode: "dispatched",
        spreadsheetToken,
        requestedAt: body.requestedAt || new Date().toISOString(),
      }),
    };
  } catch (err) {
    return {
      statusCode: 500,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ok: false, error: err.message || String(err) }),
    };
  }
};
