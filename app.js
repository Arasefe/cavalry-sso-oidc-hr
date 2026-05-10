require("dotenv").config();
const express = require("express");
const session = require("express-session");
const msal = require("@azure/msal-node");

const app = express();
const PORT = process.env.PORT || 4002;

const msalConfig = {
  auth: {
    clientId: process.env.CLIENT_ID,
    authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
    clientSecret: process.env.CLIENT_SECRET,
  },
  system: { loggerOptions: { loggerCallback: () => {}, piiLoggingEnabled: false, logLevel: msal.LogLevel.Warning } },
};

const pca = new msal.ConfidentialClientApplication(msalConfig);
const cryptoProvider = new msal.CryptoProvider();

app.use(session({
  secret: process.env.SESSION_SECRET || "hr-secret",
  resave: false,
  saveUninitialized: false,
  cookie: { secure: false, maxAge: 8 * 60 * 60 * 1000 },
}));

function isAuthenticated(req, res, next) {
  if (req.session.account) return next();
  res.redirect("/");
}

function decodeToken(token) {
  try { return JSON.parse(Buffer.from(token.split(".")[1], "base64url").toString("utf8")); }
  catch { return {}; }
}

const C = { primary: "#065f46", accent: "#059669", red: "#dc2626" };

const head = `
  <meta charset="UTF-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1"/>
  <link href="https://cdn.jsdelivr.net/npm/tailwindcss@2.2.19/dist/tailwind.min.css" rel="stylesheet"/>
  <style>
    body { background:#020f0a; color:#e2e8f0; font-family:'Segoe UI',sans-serif; }
    .card { background:#0a1f16; border:1px solid #065f46; border-radius:12px; }
    .claim-row:hover { background:#0d2b1d; }
    pre { white-space:pre-wrap; word-break:break-all; }
    .badge { display:inline-block; padding:2px 10px; border-radius:9999px; font-size:11px; font-weight:600; }
  </style>`;

const nav = (user) => `
  <nav style="background:#010c07;border-bottom:1px solid #065f46;" class="px-8 py-4 flex items-center justify-between">
    <div class="flex items-center gap-3">
      <div style="background:${C.accent};border-radius:8px;" class="p-2">
        <span style="font-size:18px;">👥</span>
      </div>
      <div>
        <div class="font-bold text-white text-sm">HR Portal</div>
        <div style="color:#34d399;font-size:11px;">SSO · OIDC · Microsoft Entra ID</div>
      </div>
    </div>
    <div class="flex items-center gap-4">
      ${user
        ? `<span style="color:#9ca3af;font-size:13px;">Signed in as <strong style="color:#34d399;">${user.name || user.username}</strong></span>
           <a href="/dashboard" style="background:#065f46;" class="px-4 py-2 rounded-lg text-sm text-white">Dashboard</a>
           <a href="/auth/logout" style="background:${C.red};" class="px-4 py-2 rounded-lg text-sm text-white font-semibold">Sign Out</a>`
        : `<a href="/auth/login" style="background:${C.accent};" class="px-5 py-2 rounded-lg text-sm font-semibold text-white">Sign In with Microsoft</a>`
      }
    </div>
  </nav>`;

// ── Home ──────────────────────────────────────────────────────────────────────
app.get("/", (req, res) => {
  if (req.session.account) return res.redirect("/dashboard");
  res.send(`<!DOCTYPE html><html><head>${head}<title>HR — SSO OIDC</title></head><body>
    ${nav(null)}
    <div class="max-w-3xl mx-auto px-6 py-16 text-center space-y-8">
      <div>
        <div style="font-size:64px;">👥</div>
        <h1 class="text-3xl font-bold text-white mt-4">HR Portal</h1>
        <p style="color:#34d399;" class="text-lg font-semibold mt-1">cavalry-sso-oidc-hr</p>
        <p style="color:#9ca3af;" class="mt-3 text-sm max-w-xl mx-auto">
          Demonstrates SSO session reuse across multiple OIDC applications.
          After signing into Finance, this app will authenticate you silently — no credentials needed again.
        </p>
      </div>
      <div class="card p-6 text-left space-y-3">
        <h3 class="font-bold text-white text-sm">This app teaches:</h3>
        ${[
          ["🔄", "SSO session reuse", "The same Entra ID browser session authenticates you across all three apps"],
          ["🆔", "Session ID (sid) claim", "Proves the same underlying session was reused — no new login occurred"],
          ["⏱️", "Token timing", "iat (issued at) differs per app — but the Entra ID session is shared"],
          ["🔓", "Local vs global logout", "Logging out here clears this app's session but not Entra ID's session"],
        ].map(([icon, title, desc]) => `
          <div class="flex gap-3 items-start">
            <span>${icon}</span>
            <div><div class="text-sm font-semibold text-white">${title}</div>
            <div style="color:#9ca3af;font-size:12px;">${desc}</div></div>
          </div>`).join("")}
      </div>
      <a href="/auth/login" style="background:linear-gradient(135deg,${C.accent},#065f46);"
         class="inline-flex items-center gap-3 px-8 py-4 rounded-xl text-white font-semibold text-base hover:opacity-90 transition shadow-lg">
        <svg width="20" height="20" viewBox="0 0 21 21" fill="none">
          <rect x="1" y="1" width="9" height="9" fill="#f25022"/>
          <rect x="11" y="1" width="9" height="9" fill="#7fba00"/>
          <rect x="1" y="11" width="9" height="9" fill="#00a4ef"/>
          <rect x="11" y="11" width="9" height="9" fill="#ffb900"/>
        </svg>
        Sign In with Microsoft Entra ID
      </a>
      <p style="color:#1f2937;font-size:12px;">Port 4002 · OIDC · cavalry-sso-oidc-hr</p>
    </div>
  </body></html>`);
});

// ── Auth ──────────────────────────────────────────────────────────────────────
app.get("/auth/login", async (req, res) => {
  try {
    const { verifier, challenge } = await cryptoProvider.generatePkceCodes();
    req.session.pkceCodes = { verifier, challenge };
    req.session.signedInAt = new Date().toISOString();
    const authUrl = await pca.getAuthCodeUrl({
      scopes: ["openid", "profile", "email", "User.Read"],
      redirectUri: process.env.REDIRECT_URI,
      codeChallenge: challenge,
      codeChallengeMethod: "S256",
    });
    res.redirect(authUrl);
  } catch (err) {
    res.send(errorPage("Login Failed", err.message));
  }
});

app.get("/auth/callback", async (req, res) => {
  try {
    const tokenResponse = await pca.acquireTokenByCode({
      code: req.query.code,
      scopes: ["openid", "profile", "email", "User.Read"],
      redirectUri: process.env.REDIRECT_URI,
      codeVerifier: req.session.pkceCodes?.verifier,
    });
    req.session.account = tokenResponse.account;
    req.session.idToken = tokenResponse.idToken;
    req.session.accessToken = tokenResponse.accessToken;
    res.redirect("/dashboard");
  } catch (err) {
    res.send(errorPage("Authentication Failed", err.message));
  }
});

app.get("/auth/logout", (req, res) => {
  req.session.destroy();
  res.redirect(`https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/logout?post_logout_redirect_uri=${encodeURIComponent(`http://localhost:${PORT}`)}`);
});

// ── Dashboard ─────────────────────────────────────────────────────────────────
app.get("/dashboard", isAuthenticated, (req, res) => {
  const account = req.session.account;
  const idClaims = req.session.idToken ? decodeToken(req.session.idToken) : {};
  const signedInAt = req.session.signedInAt
    ? new Date(req.session.signedInAt).toLocaleString("en-GB", { dateStyle: "medium", timeStyle: "medium" })
    : "—";
  const sid  = idClaims.sid  || "—";
  const iat  = idClaims.iat  ? new Date(idClaims.iat * 1000).toLocaleTimeString("en-GB") : "—";
  const exp  = idClaims.exp  ? new Date(idClaims.exp * 1000).toLocaleTimeString("en-GB") : "—";

  res.send(`<!DOCTYPE html><html><head>${head}<title>HR — Dashboard</title></head><body>
    ${nav(account)}

    <!-- Success Banner -->
    <div style="background:linear-gradient(90deg,#010c07,#0a1f16);border-bottom:1px solid #065f46;" class="px-8 py-6 flex items-center gap-5">
      <div style="font-size:40px;">✅</div>
      <div>
        <h2 class="text-xl font-bold text-white">Sign In Successful</h2>
        <p style="color:#34d399;" class="text-sm">Welcome, <strong>${account.name || account.username}</strong> — authenticated via Microsoft Entra ID at ${signedInAt}</p>
        <p style="color:#065f46;font-size:12px;" class="mt-1">OIDC session active · If you were already signed into Finance, no credentials were entered here</p>
      </div>
      <div class="ml-auto">
        <a href="/auth/logout" style="background:${C.red};" class="px-5 py-2 rounded-lg text-sm text-white font-semibold">Sign Out</a>
      </div>
    </div>

    <div class="max-w-4xl mx-auto px-6 py-8 space-y-8">

      <!-- SSO Session focus cards -->
      <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:12px;">
        ${[
          ["User", account.name || "—"],
          ["Session ID (sid)", sid.substring(0, 16) + (sid.length > 16 ? "…" : "")],
          ["Token Issued (iat)", iat],
          ["Token Expires (exp)", exp],
        ].map(([l, v]) => `
          <div class="card p-4" style="border-top:3px solid ${C.accent};">
            <div style="color:#34d399;font-size:11px;text-transform:uppercase;letter-spacing:.5px;margin-bottom:4px;">${l}</div>
            <div class="text-sm font-semibold text-white" style="word-break:break-all;">${v}</div>
          </div>`).join("")}
      </div>

      <!-- SSO teaching panel -->
      <div class="card p-6 space-y-4">
        <h3 class="font-bold text-white">How SSO Worked Here</h3>
        <p style="color:#9ca3af;font-size:13px;line-height:1.7;">
          When you clicked <em>Sign In</em>, this app redirected your browser to Entra ID.
          Because your browser already had an active Entra ID session cookie from signing into
          <strong style="color:#34d399;">Finance (port 4001)</strong>, Entra ID immediately issued
          a new ID Token for <em>this</em> app — without showing a login prompt.
        </p>
        <p style="color:#9ca3af;font-size:13px;line-height:1.7;">
          The <code style="color:#f59e0b;">sid</code> claim above identifies the shared Entra ID session.
          Compare it to the <code style="color:#f59e0b;">sid</code> in Finance — they will match,
          proving both tokens came from the same login event.
        </p>
        <div style="background:#010c07;border:1px solid #065f46;border-radius:8px;" class="p-4 space-y-2">
          ${[
            ["sid", sid, "Same across all apps — the shared Entra ID session"],
            ["iat", idClaims.iat ? `${idClaims.iat} (${iat})` : "—", "Different per app — each app gets a fresh token"],
            ["aud", idClaims.aud || "—", "This app's Client ID — tokens are audience-locked"],
          ].map(([k, v, desc]) => `
            <div style="display:grid;grid-template-columns:60px 1fr 1fr;gap:8px;font-size:12px;">
              <code style="color:#f59e0b;">${k}</code>
              <span style="font-family:monospace;color:#e2e8f0;word-break:break-all;">${v}</span>
              <span style="color:#64748b;">${desc}</span>
            </div>`).join("")}
        </div>
      </div>

      <!-- Full claims -->
      <div class="card overflow-hidden">
        <div style="border-bottom:1px solid #065f46;" class="px-6 py-4 flex justify-between items-center">
          <h3 class="font-bold text-white">Full ID Token Claims</h3>
          <span style="color:#64748b;font-size:12px;">${Object.keys(idClaims).length} claims</span>
        </div>
        <div class="divide-y" style="border-color:#065f46;">
          ${Object.entries(idClaims).map(([k, v]) => `
            <div class="claim-row px-6 py-3" style="display:grid;grid-template-columns:150px 1fr;gap:12px;">
              <code style="color:#f59e0b;font-size:13px;">${k}</code>
              <span style="font-size:12px;font-family:monospace;color:#e2e8f0;word-break:break-all;">${
                ["exp","iat","nbf"].includes(k)
                  ? `${v} <span style="color:#64748b;">(${new Date(v*1000).toLocaleString()})</span>`
                  : String(v)
              }</span>
            </div>`).join("")}
        </div>
      </div>

      <div class="text-center pb-8">
        <a href="/auth/logout" style="background:#1f2937;" class="inline-flex items-center gap-2 px-6 py-3 rounded-lg text-sm text-white">
          Sign Out (local session only)
        </a>
      </div>
    </div>
  </body></html>`);
});

function errorPage(title, msg) {
  return `<!DOCTYPE html><html><head>${head}<title>Error</title></head><body>
    <div class="max-w-xl mx-auto px-6 py-20 text-center space-y-4">
      <div style="font-size:48px;">⚠️</div>
      <h1 class="text-2xl font-bold text-white">${title}</h1>
      <div style="background:#0a1f16;border:1px solid #7f1d1d;border-radius:8px;" class="p-4 text-left">
        <code style="color:#fca5a5;font-size:12px;">${msg}</code>
      </div>
      <a href="/" style="color:#34d399;" class="text-sm underline">← Back to Home</a>
    </div></body></html>`;
}

app.listen(PORT, () => {
  console.log(`cavalry-sso-oidc-hr       →  http://localhost:${PORT}`);
  console.log(`Redirect URI:                http://localhost:${PORT}/auth/callback`);
});
