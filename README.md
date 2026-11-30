# Outlook MCP Server

A **Model Context Protocol** server bridging Claude to **Microsoft Outlook + Teams** (email, calendar, contacts, tasks, files, Teams meeting recordings + transcripts), deployed on **Cloudflare Workers**.

Fork this repo, deploy to your own Cloudflare account, register a Microsoft Azure AD app, point Claude.ai at your worker, and Claude can read and write your Microsoft 365 data through natural language.

Built on [`@bashco/mcp-toolkit`](https://github.com/doublebash/mcp-toolkit) — OAuth, per-client bearer tokens, rate limiting, structured logging, typed tool dispatch are all handled by the shared library.

## What Claude gets — 50 tools across 7 domains

- **Mail** (17): list emails, read email, send, reply, forward, delete, move between folders, create draft, update draft, send draft, schedule send, get conversation (full thread), list a received email's attachments, save an attachment to OneDrive, plus threaded reply / reply-all / forward drafts that preserve the conversation for review before sending
- **Calendar** (7): list events, list event occurrences, create, update, delete, cancel, respond to event
- **Contacts** (3): list, create, update
- **Tasks** (7): list task lists, create task list, delete task list, list tasks, create task, complete task, delete task
- **Files** (9): list files, get OneDrive file info, download a file's contents, upload to OneDrive (simple, up to 4 MB), upload a large file (chunked, up to 25 MB), convert a document to PDF, create a folder path, copy a file or folder, share file
- **Teams meetings** (5): list recent recordings (the discovery starting point — finds meetings that have content in the past N days, no inputs needed), find online meeting, list meeting recordings, list meeting transcripts, get transcript content
- **Settings** (2): get mailbox settings, set out-of-office

### Notes on a few of them

**Teams meetings.** Each per-meeting tool accepts any of `meeting_id`, `calendar_event_id`, or `join_url` — so scheduled meetings (resolved via the event), ad-hoc / Meet-now calls (resolved via a join URL pasted from the Teams chat), and direct id lookups all work.

`list_recent_meeting_recordings` also returns a `skipped` breakdown of the meetings it examined but did not return, so an empty result explains itself:

| reason | meaning |
| --- | --- |
| `no_content` | ordinary — nobody recorded the meeting |
| `forbidden` | ordinary — organised in another tenant, so Graph won't serve its artifacts |
| `no_join_url` | worth investigating — no Teams link found on the event |
| `unresolved_meeting` | worth investigating — link found, but no matching online meeting |
| `error` | worth investigating — an unexpected failure |

**Tasks.** `complete_task` and `delete_task` take either a `task_id` or a `title`, matched as a case-insensitive substring against open tasks. A title matching more than one task acts on **none** of them and returns the candidates instead, so a vague phrase can't tick off or destroy the wrong item. Without a `list_id` every list is searched, not just the default — the opposite default to `create_task`, which needs a single destination.

`delete_task_list` deletes every task in the list along with it, so a non-empty list is refused unless you pass `force: true`; the refusal reports how many tasks would go and how many are still open. The default list can't be deleted at all.

`create_task_list` returns an existing list of the same name rather than creating a duplicate — check the `created` field to tell the two apart.

**Attachments on received email.** `list_email_attachments` shows what's attached (name, type, size, whether it's inline like a signature logo, and whether it's a file, an attached email, or a cloud link) without returning contents. `save_email_attachment` copies one file straight into OneDrive, so the bytes never pass through the conversation. It picks the attachment by name or id, or automatically when there's exactly one non-inline file, and refuses to guess between several. The file name is cleaned of characters OneDrive rejects, executables are refused, and it renames rather than overwrites by default. From OneDrive the agent can read the file with its own tooling, or attach it onward with `onedrive_path`.

**Files and documents.** These tools cover a whole document workflow without a desktop Office install: generate a .docx anywhere, `upload_onedrive_file` it, `convert_to_pdf` it, then attach the PDF to an email draft with `onedrive_path`.

- `convert_to_pdf` uses Microsoft's own renderer (Graph `…/content?format=pdf`), so fonts and layout match Word even when the .docx was produced on a machine without Word or its fonts. The PDF is saved beside the source unless you give an `output_path`.
- `create_folder` works like `mkdir -p`: it creates any missing levels and leaves existing ones alone, so it's safe to call on every run.
- `copy_item` is asynchronous in Graph. The tool waits briefly and normally returns the finished item; a very large copy may come back as `in_progress`. It defaults to `conflict_behavior: "rename"`, so it never overwrites unless you ask it to.
- `download_onedrive_file` returns bytes as base64 (plus decoded `text` for text formats), capped at 5 MB by default and 10 MB at most, because the content lands in the conversation. To send a file to someone, attach it with `onedrive_path` instead.
- Files over 4 MB go through a Graph upload session. `upload_large_file` does this directly, and `convert_to_pdf` switches to it automatically for large PDFs.

Full live catalogue at the `tools/list` MCP endpoint after deploy. Release history in [CHANGELOG.md](CHANGELOG.md).

## How auth works

Two layers:

1. **Claude.ai ↔ your worker** — standard MCP OAuth 2.0 + PKCE flow. Each Claude client gets a unique bearer token; your `MCP_APPROVAL_CODE` is what *you* paste at `/authorize` to sign that client in, and the login then [renews itself](#login-renewal).
2. **Your worker ↔ Microsoft Graph** — proxied OAuth. You authorise Microsoft *once* by visiting `/oauth/start` on your deployed worker; refresh tokens are stored encrypted at rest in Cloudflare KV. Refresh happens automatically.

### Login renewal

This covers the first layer, between a Claude client and your worker.

- **Access token:** lasts 8 hours. A client that supports the OAuth `refresh_token` grant replaces it at `/token` without asking for the approval code again.
- **Refresh token:** lasts 90 days from last use. Each renewal issues a new one and restarts the 90 days.

A client that supports renewal needs the approval code again only if its login goes unused for 90 days, the approval code changes, or a renewal is refused. A client without renewal support must sign in every 8 hours.

Logins created before automatic renewal was added cannot renew. Each needs one new sign-in; until then it keeps working until it expires, up to 30 days from sign-in.

Changing `MCP_APPROVAL_CODE` stops earlier logins from renewing, but access tokens already issued work until they expire. To cut access immediately, see [Ending a login](https://github.com/doublebash/mcp-toolkit#ending-a-login).

## Setup — deploy your own copy

### Prerequisites

- A [Cloudflare account](https://dash.cloudflare.com/sign-up) (free plan works)
- [Wrangler CLI](https://developers.cloudflare.com/workers/wrangler/install-and-update/) installed and logged in (`wrangler login`)
- Node.js 22+
- A Microsoft account (personal, work, or school) with access to register Azure AD apps at [entra.microsoft.com](https://entra.microsoft.com)

### 1. Fork and clone

```bash
git clone https://github.com/<your-username>/outlook-mcp
cd outlook-mcp
npm install
```

### 2. Create the KV namespace

```bash
wrangler kv:namespace create OAUTH_KV
```

Wrangler prints something like:

```
🌀 Creating namespace with title "outlook-mcp-OAUTH_KV"
✨ Success! Add the following to your configuration file:
[[kv_namespaces]]
binding = "OAUTH_KV"
id = "abc123def456..."
```

Edit `wrangler.jsonc` and replace the existing `id` under `kv_namespaces` with what wrangler just printed.

> `wrangler.jsonc` is committed by design — Wrangler and the CI deploy both need
> it, and it holds no secrets (only your KV namespace id, public Azure client id,
> and worker URL). `wrangler.jsonc.example` carries the same structure with
> placeholders if you'd rather start from a clean copy. Real secrets go through
> `wrangler secret put` and never appear in this file.

### 3. Register a Microsoft Azure AD app

1. Go to [entra.microsoft.com → Identity → Applications → App registrations → New registration](https://entra.microsoft.com)
2. **Name**: anything (e.g. "Claude Outlook MCP")
3. **Supported account types**:
   - "Accounts in this organizational directory only" if you want to restrict to one tenant
   - "Accounts in any organizational directory and personal Microsoft accounts" for the broadest support
4. **Redirect URI**: leave blank for now — you'll come back after Step 6
5. Click Register
6. From the app's Overview page, record:
   - **Application (client) ID** → this is your `MICROSOFT_CLIENT_ID`
   - **Directory (tenant) ID** → this is your `MICROSOFT_TENANT_ID` (or use the string `common` for multi-tenant + personal account support)
7. **API permissions** → Add the following Microsoft Graph delegated permissions:
   - `Mail.ReadWrite`, `Mail.Send`
   - `Calendars.ReadWrite`
   - `Contacts.ReadWrite`
   - `Tasks.ReadWrite`
   - `Files.Read.All` (or `Files.ReadWrite.All` if you want write-capable file tools)
   - `User.Read`
   - `offline_access` (required for refresh tokens)
   - `MailboxSettings.ReadWrite`
   - `Sites.Read.All`
   - `OnlineMeetings.Read`
   - `OnlineMeetingRecording.Read.All` — **admin consent required**
   - `OnlineMeetingTranscript.Read.All` — **admin consent required**

   After adding the two `.Read.All` permissions, click **"Grant admin consent for [tenant name]"** on the API permissions page. Without admin consent, the meeting recording / transcript tools will 403.
8. **Certificates & secrets** → New client secret → record the value (in 1Password). This is your `MICROSOFT_CLIENT_SECRET`. You can only see it once — copy immediately.

### 4. Update wrangler.jsonc

Edit `wrangler.jsonc` and replace both:
- `vars.MICROSOFT_CLIENT_ID` — with the Application ID from Step 3.6
- `vars.MICROSOFT_TENANT_ID` — with the Directory ID from Step 3.6 (or `common`)

### 5. Set secrets

Generate a fresh approval code:

```bash
openssl rand -base64 32
```

Store it in a password manager, then push to Cloudflare:

```bash
wrangler secret put MCP_APPROVAL_CODE          # paste the value from above
wrangler secret put MICROSOFT_CLIENT_SECRET    # from Step 3.8
```

| Secret                     | Purpose |
|---|---|
| `MCP_APPROVAL_CODE`        | Code you paste at `/authorize` to sign a Claude client in. Also used as the encryption secret for upstream Microsoft tokens at rest — rotating it invalidates stored tokens, forces clean Microsoft re-auth and stops [login renewal](#login-renewal) for earlier logins. |
| `MICROSOFT_CLIENT_SECRET`  | Your Azure AD app's client secret. |
| `SIGNATURE_HTML`           | Optional. Email signature block appended server-side — see [Email signature](#email-signature). |
| `SIGNATURE_LOGO_URL`       | Optional. Publicly reachable HTTPS URL of the signature logo. |

### 6. First deploy (to learn worker URL)

```bash
npm run deploy
```

Wrangler prints your worker URL — something like `https://outlook-mcp.<your-account>.workers.dev`. Save it.

### 7. Update `WORKER_URL` and the Microsoft redirect URI

Two updates needed:

**a) Edit `wrangler.jsonc`** — under `vars`, replace `WORKER_URL` with the URL from Step 6.

**b) In the Azure AD app** (entra.microsoft.com → your app → Authentication → Add a platform → Web), set the redirect URI to `<your-worker-url>/oauth/callback`. Without this, Microsoft will reject the OAuth flow.

Then redeploy:

```bash
npm run deploy
```

### 8. Connect Microsoft (one time)

In your browser, visit `<your-worker-url>/oauth/start`. Paste your `MCP_APPROVAL_CODE`. You'll be redirected to Microsoft to sign in and grant the scopes from Step 3.7. After consenting, your encrypted upstream tokens land in `OAUTH_KV`. Refresh happens automatically thereafter.

You can confirm the connection by visiting `<your-worker-url>/oauth/status` — should say `connected: true`.

### 9. Connect Claude.ai

1. In Claude.ai, go to **Settings → Integrations → Add MCP server**
2. Server URL: `<your-worker-url>/mcp`
3. Claude.ai redirects you to your worker's `/authorize` page
4. Paste your `MCP_APPROVAL_CODE` and confirm
5. You're connected — Claude now has the 38 Outlook + Teams tools available

## Email signature

Optional. When configured, the Worker appends your signature at send time so
the calling agent never has to reproduce it — it can't be paraphrased,
truncated, or forgotten.

Pass `include_signature: true` to any of `send_email`, `schedule_send`,
`reply_to_email`, `forward_email`, `create_draft`, `update_draft`,
`create_reply_draft`, `create_reply_all_draft`, or `create_forward_draft`. It
defaults to `false`, so existing callers are unaffected.

For drafts, the signature is injected at **draft-creation time**, not at send
time — `send_draft` only takes an id and never touches the body. This means the
signed body is what you review before sending. On `update_draft` the flag only
applies when you also pass a new `body` (otherwise there is nothing to sign, and
it would replace the draft with a signature-only body); that case is reported in
the response `notes` rather than silently wiping the draft.

### Calendar invites

`create_calendar_event` and `update_calendar_event` accept the same
`include_signature` flag, appending the signature to the event **description**.
It reuses the same `SIGNATURE_HTML` block as email — including its marketing
call-to-action buttons — so it suits a client-facing invite more than an
internal meeting; that is why it is opt-in per event. `update_calendar_event`
follows the same guard as `update_draft`: the flag only applies when you also
pass a new `description`.

### Setup

```bash
cp signature-block.example.html signature-block.html   # then edit it
wrangler secret put SIGNATURE_HTML < signature-block.html
wrangler secret put SIGNATURE_LOGO_URL                 # paste your HTTPS logo URL
```

`signature-block.html` is **gitignored on purpose**. The signature is
deployment config, not source: a fork that inherited a committed signature
would send mail carrying someone else's name, phone number, and booking links.
Only the placeholder `signature-block.example.html` is committed.

The `__LOGO_URL__` token inside `SIGNATURE_HTML` is substituted with
`SIGNATURE_LOGO_URL` at runtime.

**The logo must be publicly reachable over HTTPS.** Mail clients fetch it from
the *recipient's* machine — it has no access to your network, your Worker's
bindings, or any credential you hold. A private, authenticated, or
`localhost` URL renders as a broken image for everyone. If
`SIGNATURE_LOGO_URL` is unset the `<img>` is dropped entirely rather than
emitting a broken `src`.

If `SIGNATURE_HTML` is unset the flag is a silent no-op — the mail sends
unsigned. An unconfigured deployment never errors.

### Behaviour

- **Forces HTML.** A signature inside a plain-text body renders as visible raw
  markup, so `body_type` is overridden to `html` whenever the flag is set. When
  you explicitly passed `body_type: "text"` the override is reported back in the
  tool response's `notes`, never applied silently.
- **Plain-text bodies are escaped, then newlines become `<br>`**, so your line
  breaks survive the forced HTML switch and stray `<` characters can't become
  markup.
- **Idempotent.** If the body already carries the signature — recognised by the
  Worker's own marker or by the signature's distinctive text — it is not
  appended twice.
- **Replies and forwards** place the signature above the quoted original, not at
  the bottom of the whole thread.
- **Empty body** sends the signature alone, with no leading blank lines.

### Security note

The signature is concatenated **after** the caller's body has been sanitised.
This is deliberate and load-bearing: `sanitizeOutboundHtml` strips every
`style=` attribute (an attribute-only XSS sink), and the signature is built
entirely from inline styles, so routing it through the sanitiser would strip
the logo sizing, the divider, and the CTA buttons.

The two strings have different trust levels. The body is agent-supplied and
untrusted, so it is still fully sanitised. The signature is operator-supplied
deployment config set via `wrangler secret put` — anyone who can set that
secret can already change the Worker outright. See `src/signature.ts`.

## Local development

```bash
cp .dev.vars.example .dev.vars   # fill in MCP_APPROVAL_CODE + MICROSOFT_CLIENT_SECRET; .dev.vars is gitignored
npm test                          # 171 tests via vitest with workers pool
npm run typecheck                 # tsc --noEmit
npm run dev                       # wrangler dev — local at http://localhost:8787
```

## Endpoints

- `GET /.well-known/oauth-authorization-server` — OAuth metadata (public)
- `GET /.well-known/oauth-protected-resource` — Resource metadata (public)
- `GET /authorize` — Approval-code paste page (public)
- `POST /approve` — Approval-code submission (rate-limited)
- `POST /token` — OAuth token exchange and renewal (rate-limited)
- `POST /register` — Dynamic client registration per RFC 7591 (rate-limited)
- `GET /oauth/start` — Begin Microsoft OAuth flow (gated by MCP_APPROVAL_CODE)
- `GET /oauth/callback` — Microsoft OAuth redirect target
- `GET /oauth/status` — Check connection state (gated by MCP_APPROVAL_CODE)
- `POST /mcp` — JSON-RPC tool dispatch (bearer-protected, rate-limited)

## Stack

- Cloudflare Workers (compatibility_date `2025-04-28`, `nodejs_compat`)
- TypeScript (strict)
- [Hono](https://hono.dev) v4
- [Zod](https://zod.dev) v4
- Vitest with `@cloudflare/vitest-pool-workers` (171 tests)
- [`@bashco/mcp-toolkit`](https://github.com/doublebash/mcp-toolkit) — shared OAuth/crypto/rate-limit/dispatch plumbing

## Security architecture highlights

- **Two-pass HTML sanitiser** with entity normalisation on outbound email previews
- **SSRF guard** with 32-bit-IP normalisation on outbound HTTP
- **Microsoft Graph odata error envelope parsing** for structured error returns
- **Per-domain tool files** under `src/tools/` (mail, calendar, contacts, tasks, files, meetings, settings) for auditability

## Continuous deployment

`.github/workflows/deploy.yml` runs `vitest run` on every push to `main`, then deploys to Cloudflare. To enable on your fork, set two repository secrets:

- `CLOUDFLARE_API_TOKEN` — create at [dash.cloudflare.com/profile/api-tokens](https://dash.cloudflare.com/profile/api-tokens) (use the "Edit Cloudflare Workers" template)
- `CLOUDFLARE_ACCOUNT_ID` — find at the bottom-right of your Cloudflare dashboard

## Releasing

```bash
npm run release 2.7.0
git push origin main v2.7.0   # pushing main deploys
```

`npm run release` does the whole thing in one commit: runs typecheck and tests,
turns the **Unreleased** section of [CHANGELOG.md](CHANGELOG.md) into a dated
heading, bumps `package.json` and `SERVER_VERSION` together, commits, and tags
`vX.Y.Z`. It refuses to run on a dirty tree, off `main`, out of sync with origin,
or with an empty Unreleased section. It deliberately doesn't push — on this repo
a push to `main` is a deploy.

**The version bump is the release commit, and the tag points at it.** That's the
rule, and it's worth stating because breaking it costs real time. Versions used
to be bumped whenever it occurred to someone: 2.4.0 was bumped at the *start* of
its work and then collected two months of fixes under the same number, while
2.5.0 and 2.6.0 were bumped at the *end*. The result is that
`git show <commit>:package.json` can't tell you which release a change is in —
the Teams transcript fix lives in a commit whose `package.json` still reads
2.4.0, but it shipped in 2.5.0. Only `git tag --contains <commit>` is reliable,
and that only works if the tags were placed correctly to begin with.

A `verify-tag` workflow rejects any pushed tag whose commit disagrees with
`package.json`, so a hand-made tag can't reintroduce the drift.

Add to the Unreleased section as you go, rather than reconstructing it later.
Everything before 2.5.0 in the changelog had to be rebuilt from commit subjects
months after the fact, and two fixes sat under the wrong release until their
dates were checked against the release boundaries.

## Contributing

Issues and PRs welcome at [github.com/doublebash/outlook-mcp](https://github.com/doublebash/outlook-mcp).

For changes to the underlying OAuth/crypto/rate-limit code, the toolkit lives at [github.com/doublebash/mcp-toolkit](https://github.com/doublebash/mcp-toolkit) — file issues there.

## Security

Found a vulnerability? Please **don't** open a public issue. Open a [private security advisory](https://github.com/doublebash/outlook-mcp/security/advisories/new) on GitHub.

## License

[MIT](./LICENSE) — Copyright (c) 2026 Bashar Basheer.
