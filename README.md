# Meeting Ops — Teams recording → AI summary → Notion

An internal tool that turns a Microsoft Teams meeting recording into a structured, AI‑generated summary filed in Notion, with a Slack notification when it's done.

It has two halves:

1. **Frontend** — a Next.js app (this repo) where a signed‑in teammate pastes a recording link, picks the meeting type, and (optionally) tweaks the AI prompt, then fires a run.
2. **Backend** — an [n8n](https://n8n.io) workflow (hosted on n8n Cloud) that does all the heavy lifting: find the recording, resolve the Teams meeting, download the transcript, summarize it with GPT‑5, and create the Notion page.

The two are decoupled: the frontend authenticates the user and POSTs a small JSON payload to an n8n webhook (signed with a shared JWT). Everything else happens in n8n.

---

## How it works (end to end)

```
┌─────────────────────────── Next.js app (this repo) ───────────────────────────┐
│  /login  ──(Microsoft OAuth, Auth.js v5)──▶  session cookie (user email)       │
│                                                                                │
│  /  (protected)                                                                │
│   ├─ Meeting type   : Sales | Business Analyst | Development | Other            │
│   ├─ System prompt  : editable default per type                                 │
│   └─ Recording link : OneDrive/SharePoint URL of the Teams recording            │
│                                                                                │
│   submit ─▶ Server Action / POST /api/process-recording                        │
│            ├─ auth() → email (from session, never the form)                     │
│            ├─ sign short‑lived HS256 JWT                                         │
│            └─ POST { email, webUrl, meetingType, systemMessage } ──┐            │
└───────────────────────────────────────────────────────────────────┼────────────┘
                                                                     │  Bearer JWT
                                                                     ▼
┌────────────────────────── n8n workflow (backend) ──────────────────────────────┐
│  Webhook ▶ resolve user ▶ find recording in OneDrive ▶ resolve Teams meeting     │
│          ▶ download VTT transcript ▶ clean ▶ route by meetingType                │
│          ▶ GPT‑5 summarizer (structured per type) ▶ Notion page ▶ Slack          │
│                                                                                 │
│  Every dead end (no user / no recording / no transcript / unresolved / AI or     │
│  Notion failure) sends a Slack alert instead of failing silently.               │
└─────────────────────────────────────────────────────────────────────────────────┘
```

---

## Part 1 — Frontend (Next.js)

### Stack
- **Next.js 16** (App Router) · **React 19** · **TypeScript** · **Tailwind CSS v4** (CSS‑first, no `tailwind.config`)
- **Auth.js v5 / NextAuth** (`next-auth@5`) with the **Microsoft Entra ID** provider (Outlook / work accounts only)
- **shadcn/ui** (base‑nova / Base UI primitives), **Geist** + **Geist Mono** fonts
- **jose** (signs the JWT for n8n) · **zod** (input validation)

### Features
- **Microsoft‑only sign‑in.** No passwords; users authenticate with their work Microsoft account. The session email is what the workflow uses to find recordings, so it's taken from the session server‑side and can't be spoofed by the form.
- **Meeting type + editable prompt.** A select drives which structured summary the backend produces; a textarea pre‑fills a sensible default "system prompt" per type that the user can edit before submitting.
- **One protected screen.** Paste the recording link, review the type/prompt, hit **Start processing**. A "pipeline rail" shows the stages (Recording → Transcript → Summary → Notion → Slack).
- **Design — "Signal desk":** graphite/ink UI with a single amber "signal" accent, Geist Mono for data (links, email, pipeline), light + dark (system) themes.

### Project structure
```
auth.ts                              Auth.js config (Microsoft Entra ID, JWT session, structured logging)
app/
  api/auth/[...nextauth]/route.ts    NextAuth catch‑all handler
  api/process-recording/route.ts     Auth‑guarded REST endpoint → lib/n8n
  actions/trigger.ts                 Server Action used by the form → lib/n8n
  login/page.tsx                     Public login (Continue with Microsoft)
  page.tsx                           Protected dispatch page (session check + form)
  components/
    trigger-form.tsx                 Client form: type select + prompt + webUrl (useActionState)
    pipeline-rail.tsx                Signature UI element (the 5 stages)
  globals.css                        Signal‑desk theme tokens (Tailwind v4 @theme)
  layout.tsx                         Root layout, fonts, metadata
components/ui/                        shadcn primitives (button, input, label, card, select, textarea)
lib/
  n8n.ts                             Signs the HS256 JWT and POSTs to the webhook (server‑only)
  meeting-types.ts                   MEETING_TYPES + DEFAULT_PROMPTS (shared by form + schemas)
  utils.ts                           cn() helper
.env.example                         All required env vars
```

### The request the frontend sends
`lib/n8n.ts` signs a short‑lived HS256 JWT (`Authorization: Bearer …`) and POSTs:
```json
{ "email": "<from session>", "webUrl": "<recording link>", "meetingType": "Sales|Business Analyst|Development|Other", "systemMessage": "<the (edited) prompt>" }
```

### Run it locally
```bash
npm install --legacy-peer-deps      # bleeding‑edge peers (Next 16 / React 19)
cp .env.example .env.local          # then fill in the values (see Setup)
npm run dev                         # http://localhost:3000
```
> After editing `.env.local`, **fully restart** `npm run dev` — secrets are read at startup.

### Environment variables (`.env.local`)
| Var | What |
|---|---|
| `AUTH_SECRET` | `npx auth secret` (or `openssl rand -base64 32`) |
| `AUTH_URL` | `http://localhost:3000` (per environment) |
| `AUTH_TRUST_HOST` | `true` (outside Vercel / behind a proxy) |
| `AUTH_MICROSOFT_ENTRA_ID_ID` | Azure **Application (client) ID** |
| `AUTH_MICROSOFT_ENTRA_ID_SECRET` | Azure client secret **value** |
| `AUTH_MICROSOFT_ENTRA_ID_ISSUER` | `https://login.microsoftonline.com/<TENANT_ID>/v2.0` |
| `N8N_WEBHOOK_URL` | the n8n `process-recording` webhook (prod or `/webhook-test/…`) |
| `N8N_JWT_SECRET` | **must equal** the Secret of the n8n "JWT Auth account" credential (HS256) |

All are server‑only (no `NEXT_PUBLIC_`), so nothing reaches the browser.

---

## Part 2 — Backend (n8n workflow)

**Workflow:** *Automated Teams Meeting Recording to Notion with AI Summarization* (n8n Cloud).

### Trigger
- `POST /webhook/process-recording` — **JWT auth** (HS256, `Authorization: Bearer`). Responds immediately with `"Workflow got started."`.
- Body: `{ email, webUrl, meetingType, systemMessage }` (read as `$json.body.*`).

### Pipeline
1. **Resolve the user** — Microsoft Graph lookup by `mail`/`userPrincipalName`. `Prepare User Context` captures `userId`, `targetWebUrl`, `userEmail`, `meetingType`, `systemMessage`.
2. **Find the recording** — list OneDrive `/Recordings`, filter to the Teams recording whose `webUrl` matches the submitted link.
3. **Resolve the Teams meeting** — build the join URL and look up the online meeting; if that fails, fall back to scanning recent **calendar events** and matching by thread id.
4. **Get the transcript** — fetch the transcript list, download the **VTT**, and strip the `WEBVTT`/timestamp lines to plain text.
5. **Summarize** — `Determine Meeting Type` routes on the submitted `meetingType` to one of four GPT‑5 (`gpt-5-mini`) agents:
   - **Sales**, **Business Analyst**, **Development** → **structured** output (per‑type JSON schema)
   - **Other** → freeform summary
   Each agent's **system message is the prompt sent from the frontend** (with a hardcoded fallback).
6. **File it** — format the summary + chunk the transcript, then create a **Notion** database page (properties: Customer, Date, Organizer, Participants, Recording, Status, Type; body: Summary + Transcript).
7. **Notify** — post a Slack message with the meeting, type, requester email, recording link, and Notion page URL.

### Failure notifications (no silent dead ends)
Each failure path sends a Slack alert: **user not found**, **recording not found / not ready**, **no transcript**, **meeting unresolved** (incl. ad‑hoc "Meet now" recordings Graph can't resolve), **AI summarization failed** (agent error output), and **Notion create failed**.

### Meeting types & prompts
The four types and their default prompts live in **`lib/meeting-types.ts`** (frontend) — that's the single source of truth. The backend just routes on the `meetingType` string and uses whatever `systemMessage` arrives.

### Re‑processing
There is **no dedup** — the same recording can be processed multiple times (e.g., with different prompts). Each run creates a **new** Notion page.

### Credentials used in n8n
Microsoft Graph (OAuth2) · Microsoft Teams (OAuth2) · OpenAI · Notion · Slack (OAuth2) · JWT Auth (shared secret with the frontend).

---

## Setup (one‑time)

### 1. Azure app registration (for frontend sign‑in)
- Entra admin center → **App registrations** → New registration → **Single tenant**.
- Platform **Web**, redirect URI: `http://localhost:3000/api/auth/callback/microsoft-entra-id` (+ your prod URL).
- **Certificates & secrets** → new client secret → copy the **Value**.
- **API permissions** (Microsoft Graph, delegated): `openid profile email offline_access User.Read` → grant admin consent.
- Put the client id / secret / tenant issuer into `.env.local`.

### 2. n8n
- Set the **JWT Auth** credential's Secret to the same value as `N8N_JWT_SECRET` (HS256).
- Make sure the Microsoft Graph/Teams, OpenAI, Notion, and Slack credentials are connected.
- Point `N8N_WEBHOOK_URL` at the production webhook (needs the workflow **Active**), or the `/webhook-test/…` URL with **Listen for test event** armed for testing.

---

## Verify / test

- **Frontend:** `npx tsc --noEmit` and `npm run build` should pass. Sign in, pick a type, submit a real recording link.
- **Backend:** in n8n use **Listen for test event** + the test webhook. Confirm the run resolves the meeting, summarizes, creates the Notion page, and posts the Slack message. Trigger each failure branch (bad email, unknown link, no‑transcript meeting) and confirm the matching Slack alert fires.

---

## Known limitations / open items
- **Ad‑hoc "Meet now" recordings** (`@unq.gbl.spaces`) can't be resolved to a Graph online meeting by join URL — they intentionally land on the "could not resolve" Slack alert rather than processing.
- `Download Transcript` currently uses a **static Bearer token** that can expire — prefer an auto‑refreshing OAuth2 credential.
- Graph `onlineMeetings` requires a Teams **Application Access Policy** for app‑only access in some tenants.
- Slack notifications go to a **fixed admin user**; routing them to the requesting user (email → Slack lookup) is a possible enhancement.
