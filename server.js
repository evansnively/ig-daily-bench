import express from "express";
import fetch from "node-fetch";
import msal from "@azure/msal-node";

const app = express();
app.use(express.json());

// ====== CONFIG ======
const {
  TENANT_ID, CLIENT_ID, CLIENT_SECRET,
  IG_USER_ID, PAGE_TOKEN,
  BASE_URL
} = process.env;

const REDIRECT_URI = `${BASE_URL}/auth/redirect`;
const GRAPH_SCOPES = ["User.Read", "Files.ReadWrite", "offline_access"];

const msalConfig = {
  auth: {
    clientId: CLIENT_ID,
    authority: `https://login.microsoftonline.com/${TENANT_ID}`,
    clientSecret: CLIENT_SECRET
  }
};
const cca = new msal.ConfidentialClientApplication(msalConfig);
let cachedAccount = null;

// ====== AUTH ======
app.get("/auth/login", async (req, res) => {
  const authUrl = await cca.getAuthCodeUrl({ scopes: GRAPH_SCOPES, redirectUri: REDIRECT_URI });
  res.redirect(authUrl);
});
app.get("/auth/redirect", async (req, res) => {
  const tokenRequest = { code: req.query.code, scopes: GRAPH_SCOPES, redirectUri: REDIRECT_URI };
  const resp = await cca.acquireTokenByCode(tokenRequest);
  cachedAccount = resp.account;
  res.send("Microsoft Graph connected. You can close this tab.");
});
async function getGraphToken() {
  if (!cachedAccount) throw new Error("Not signed in. Visit /auth/login first.");
  const resp = await cca.acquireTokenSilent({ account: cachedAccount, scopes: GRAPH_SCOPES });
  return resp.accessToken;
}

// ====== IG PUBLIC BUSINESS DISCOVERY ======
app.get("/ig/businessDiscovery", async (req, res) => {
  try {
    const { handle, limit = 5 } = req.query;
    const fields = `business_discovery.username(${handle}){followers_count,media_count,media.limit(${limit}){id,media_type,like_count,comments_count,caption,timestamp,permalink}}`;
    const url = `https://graph.facebook.com/v23.0/${IG_USER_ID}?fields=${encodeURIComponent(fields)}&access_token=${PAGE_TOKEN}`;
    const r = await fetch(url);
    const j = await r.json();
    const bd = j.business_discovery || {};
    res.json({
      handle,
      followers: bd.followers_count ?? null,
      media: (bd.media?.data || []).map(m => ({
        id: m.id,
        media_type: m.media_type,
        like_count: m.like_count ?? null,
        comments_count: m.comments_count ?? null,
        caption: m.caption ?? null,
        timestamp: m.timestamp,
        permalink: m.permalink
      }))
    });
  } catch (e) {
    res.status(500).json({ ok: false, error: String(e) });
  }
});

// ====== EXCEL APPEND ROW ======
app.post("/excel/appendRow", async (req, res) => {
  try {
    const token = await getGraphToken();
    const row = req.body.row || {};
    const values = [[
      row.date || new Date().toISOString().slice(0,10),
      row.handle || "",
      Number(row.posts_checked || 0),
      Number(row.cadence_7d || 0),
      row.format_mix || "",
      Number(row.avg_caption_words || 0),
      Number(row.avg_hashtags || 0),
      Number(row.avg_likes || 0),
      Number(row.avg_comments || 0),
      Number(row.proxy_ER || 0),
      row.top_themes || "",
      row.standout_post_link || "",
      row.notes || "",
      row.next_step || ""
    ]];

    const url = "https://graph.microsoft.com/v1.0/me/drive/root:/IGDailyBench.xlsx:/workbook/tables('logs')/rows/add";
    const r = await fetch(url, {
      method: "POST",
      headers: { "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ values })
    });
    const j = await r.json();
    if (!r.ok) return res.status(r.status).json(j);
    res.json({ ok: true, graphResult: j });
  } catch (e) {
    res.status(500).json({ ok: false, error: String(e) });
  }
});

app.listen(process.env.PORT || 3000);
