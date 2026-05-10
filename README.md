# cavalry-sso-oidc-hr

A Microsoft Entra ID OIDC SSO demo app themed around an HR Portal. Part of the Cavalry SSO demo suite.

**Port:** `4002` · **Protocol:** OIDC (OpenID Connect) · **Library:** `@azure/msal-node`

---

## Teaching Focus

This app teaches **SSO session reuse** across multiple OIDC applications.

Students will see:
- That signing into Finance (port 4001) first means this app authenticates **silently** — no login prompt appears
- The `sid` (Session ID) claim — identical across all three apps, proving the same Entra ID session was reused
- That `iat` (issued at) differs per app — each app gets a fresh token — but the underlying session is shared
- The difference between **local logout** (clears this app's session) and **global logout** (clears the Entra ID session for all apps)

---

## Prerequisites

- Node.js 18+
- A Microsoft Entra ID tenant
- An App Registration in Entra ID (see setup below)
- Sign into `cavalry-sso-oidc-finance` (port 4001) **first** to establish the Entra ID session before demonstrating SSO here

---

## Entra ID App Registration Setup

1. Go to **Entra ID → App Registrations → New registration**
2. Name: `cavalry-sso-oidc-hr`
3. Supported account types: **Accounts in this organizational directory only**
4. Platform: **Web** — Redirect URI: `http://localhost:4002/auth/callback`
5. Click **Register**
6. Note the **Application (Client) ID** and **Directory (Tenant) ID** from Overview
7. Go to **Certificates & secrets → New client secret** — copy the secret value immediately

> Each app in the suite needs its own App Registration with its own Client ID and Client Secret.
> They share the same Tenant ID.

---

## Setup

```bash
git clone https://github.com/Arasefe/cavalry-sso-oidc-hr.git
cd cavalry-sso-oidc-hr
npm install
cp .env.example .env
```

Edit `.env`:

```env
TENANT_ID=your-tenant-id
CLIENT_ID=your-client-id
CLIENT_SECRET=your-client-secret
REDIRECT_URI=http://localhost:4002/auth/callback
SESSION_SECRET=any-long-random-string
PORT=4002
```

---

## Run

```bash
npm start
```

Navigate to `http://localhost:4002` and click **Sign in with Microsoft Entra ID**.

---

## Endpoints

| Endpoint | Description |
|---|---|
| `GET /` | Landing page with sign-in button |
| `GET /auth/login` | Initiates OIDC login — redirects to Entra ID |
| `GET /auth/callback` | Receives authorization code, exchanges for tokens |
| `GET /dashboard` | Authenticated view — highlights `sid`, `iat`, SSO session detail |
| `GET /auth/logout` | Destroys local session and redirects to Entra ID logout |

---

## SSO Demo Sequence

```bash
# Tab 1 — Finance (sign in here first to establish the Entra ID session)
cd ~/Desktop/cavalry-sso-oidc-finance && npm start

# Tab 2 — HR (open after signing into Finance — should authenticate silently)
cd ~/Desktop/cavalry-sso-oidc-hr && npm start

# Tab 3 — Marketing
cd ~/Desktop/cavalry-sso-oidc-marketing && npm start
```

**Key teaching point:** After signing into Finance, open this app in a new tab and click Sign In. Entra ID will not show a login prompt — it detects the existing session and immediately issues a new token. Compare the `sid` claim between Finance and HR dashboards — they will be identical.

---

## Part of the Cavalry Demo Suite

| App | Port | Protocol | Focus |
|---|---|---|---|
| `cavalry-sso-oidc-finance` | 4001 | OIDC | ID Token claims & JWT structure |
| `cavalry-sso-oidc-hr` | 4002 | OIDC | SSO session reuse & `sid` claim |
| `cavalry-sso-oidc-marketing` | 4003 | OIDC | Scopes, access token vs ID token |
| `cavalry-sso-saml-hr` | 3001 | SAML | SAML claims table |
| `cavalry-sso-saml-devtools` | 3002 | SAML | Raw SAML assertion payload |
| `cavalry-sso-saml-finance` | 3003 | SAML | User assignment access control |
| `cavalry-sso-saml-portal` | 3004 | SAML | SP-initiated SAML flow walkthrough |
| `cavalry-sso-saml-operations` | 3005 | SAML | Session metadata & continuity |
