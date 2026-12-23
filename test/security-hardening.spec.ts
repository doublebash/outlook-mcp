import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ToolError } from "@bashco/mcp-toolkit";

// Only the token lookup is stubbed: these tests go through the real Graph
// client and assert on the requests that would leave the Worker.
vi.mock("../src/auth.js", () => ({ getValidAccessToken: vi.fn(async () => "token") }));

import { assertSafeGraphPath } from "../src/graph.js";
import { encodeId, encodeOneDrivePath } from "../src/tools/_shared.js";
import { dispatchToolCall, toolDefinitions } from "../src/tools/index.js";
import { hasAnnotations } from "../src/tools/safety.js";

const env = {} as never;
const OLD = "old-att";
const goodAttachment = { name: "a.pdf", content_type: "application/pdf", content_base64: "JVBERg==" };
const badAttachment = { name: "a.exe", content_type: "application/x-msdownload", content_base64: "AAAA" };

let calls: Array<{ method: string; path: string; body: string }>;
let respond: (method: string, path: string) => Response | undefined;

beforeEach(() => {
	calls = [];
	respond = () => undefined;
	vi.stubGlobal(
		"fetch",
		vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
			const req = new Request(input as RequestInfo, init);
			const url = new URL(req.url);
			const path = url.pathname.replace("/v1.0", "");
			calls.push({ method: req.method, path, body: await req.clone().text() });
			const custom = respond(req.method, path);
			if (custom) return custom;
			if (req.method === "DELETE") return new Response(null, { status: 204 });
			if (req.method === "GET" && path.endsWith("/attachments")) {
				return Response.json({ value: [{ id: OLD }] });
			}
			return Response.json({ id: "new-id", value: [] });
		}),
	);
});
afterEach(() => vi.unstubAllGlobals());

const writes = () => calls.filter((c) => c.method !== "GET").map((c) => `${c.method} ${c.path}`);

describe("crafted ids and paths", () => {
	it("cannot make delete_email delete a OneDrive folder", async () => {
		await expect(
			dispatchToolCall(env, "delete_email", { id: "../drive/root:/Clients" }),
		).rejects.toBeInstanceOf(ToolError);
		expect(calls).toEqual([]);
	});

	it.each([
		["read_email", { id: "../drive/root" }],
		["send_draft", { id: "../events/E1/cancel?x=" }],
		["delete_calendar_event", { id: "../messages/M1" }],
		["update_contact", { id: "../messages/M1", job_title: "x" }],
		["list_meeting_recordings", { meeting_id: "../messages/M1" }],
	])("%s refuses an id that climbs", async (tool, args) => {
		await expect(dispatchToolCall(env, tool, args)).rejects.toBeInstanceOf(ToolError);
		expect(calls).toEqual([]);
	});

	it("an id can't add a path segment or a query", async () => {
		await dispatchToolCall(env, "delete_email", { id: "M1/attachments/A1?x=1" });
		expect(calls.map((c) => c.path)).toEqual(["/me/messages/M1%2Fattachments%2FA1%3Fx=1"]);
	});

	it.each(["..", "."])("refuses the id %s", async (id) => {
		await expect(dispatchToolCall(env, "delete_email", { id })).rejects.toBeInstanceOf(ToolError);
		expect(calls).toEqual([]);
	});

	it("refuses climbing OneDrive paths, including in attachments", async () => {
		expect(() => encodeOneDrivePath("a/../../messages")).toThrow(ToolError);
		await expect(
			dispatchToolCall(env, "create_draft", {
				to: "a@example.com",
				subject: "s",
				body: "b",
				attachments: [{ name: "x.pdf", content_type: "application/pdf", onedrive_path: "../../messages/M1/$value?x=" }],
			}),
		).rejects.toBeInstanceOf(ToolError);
		expect(calls).toEqual([]);
	});

	it("leaves ordinary ids and dotted file names alone", () => {
		expect(encodeId("AAMkAD-x_y=")).toBe("AAMkAD-x_y=");
		expect(encodeId("a/b?c#d")).toBe("a%2Fb%3Fc%23d");
		expect(encodeOneDrivePath("Clients/v1..final.pdf")).toBe("Clients/v1..final.pdf");
	});

	it.each(["/me/messages/../drive", "/me/messages/%2e%2E/drive", "/me/messages/.%2e/x", "/me/a\\..\\b", "/me/x#y"])(
		"graph client refuses %s",
		(path) => expect(() => assertSafeGraphPath(path)).toThrow(ToolError),
	);

	it("graph client does not inspect the query", () => {
		expect(() => assertSafeGraphPath("/me/x?$filter=a/../b")).not.toThrow();
	});
});

describe("share_file defaults", () => {
	const share = async (args: object) => {
		respond = () => Response.json({ link: { webUrl: "u", type: "view", scope: "organization" } });
		const result = await dispatchToolCall(env, "share_file", { item_path: "a.pdf", ...args });
		return { result, body: JSON.parse(calls[0]!.body) as Record<string, string> };
	};
	it("is organisation-only and expires in 30 days", async () => {
		const { body, result } = await share({});
		expect(body.scope).toBe("organization");
		const days = (Date.parse(body.expirationDateTime!) - Date.now()) / 86_400_000;
		expect(days).toBeGreaterThan(29.9);
		expect(days).toBeLessThanOrEqual(30);
		// Graph didn't report an expiry, so we must not claim one.
		expect(result).toMatchObject({ expires_at: null });
	});
	it("still allows an explicit anonymous link", async () => {
		const { body } = await share({ scope: "anonymous", expires_in_days: 1 });
		expect(body.scope).toBe("anonymous");
		expect(Date.parse(body.expirationDateTime!) - Date.now()).toBeLessThanOrEqual(86_400_000);
	});
});

describe("tool safety metadata", () => {
	it("labels every tool explicitly", () => {
		expect(toolDefinitions.filter((t) => !hasAnnotations(t.name)).map((t) => t.name)).toEqual([]);
		const byName = Object.fromEntries(toolDefinitions.map((t) => [t.name, t.annotations]));
		expect(byName.list_emails?.readOnlyHint).toBe(true);
		expect(byName.send_email).toEqual({ readOnlyHint: false, destructiveHint: true, openWorldHint: true });
		expect(byName.delete_email?.destructiveHint).toBe(true);
	});
	it("marks email content as untrusted, ahead of the content", async () => {
		const result = (await dispatchToolCall(env, "read_email", { id: "M1" })) as object;
		expect(Object.keys(result)[0]).toBe("security_notice");
	});
});

describe("attachments are checked before anything changes", () => {
	const mail = { to: "a@example.com", subject: "s", body: "b" };
	it.each([
		["update_draft", { id: "D1", subject: "changed" }],
		["send_email", mail],
		["create_draft", mail],
		["reply_to_email", { id: "M1", body: "b" }],
		["forward_email", { id: "M1", to: "a@example.com" }],
		["schedule_send", { ...mail, send_at: new Date(Date.now() + 86_400_000).toISOString() }],
	])("%s makes no writes when an attachment is rejected", async (tool, args) => {
		await expect(
			dispatchToolCall(env, tool, { ...args, attachments: [badAttachment] }),
		).rejects.toThrow(/MIME type not allowed/);
		expect(writes()).toEqual([]);
	});

	it("update_draft uploads the new attachment before deleting the old one", async () => {
		await dispatchToolCall(env, "update_draft", { id: "D1", attachments: [goodAttachment] });
		expect(writes()).toEqual([
			"POST /me/messages/D1/attachments",
			`DELETE /me/messages/D1/attachments/${OLD}`,
		]);
	});

	it("update_draft keeps the old attachment when the upload fails", async () => {
		respond = (m) => (m === "POST" ? new Response("{}", { status: 400 }) : undefined);
		await expect(
			dispatchToolCall(env, "update_draft", { id: "D1", attachments: [goodAttachment] }),
		).rejects.toThrow();
		expect(writes().filter((w) => w.startsWith("DELETE"))).toEqual([]);
	});

	it("send_email removes its draft when the upload fails, and never sends", async () => {
		respond = (m, p) =>
			m === "POST" && p.endsWith("/attachments") ? new Response("{}", { status: 400 }) : undefined;
		await expect(
			dispatchToolCall(env, "send_email", { ...mail, attachments: [goodAttachment] }),
		).rejects.toThrow();
		expect(writes().at(-1)).toBe("DELETE /me/messages/new-id");
		expect(writes().some((w) => w.endsWith("/send"))).toBe(false);
	});

	it("send_email keeps the draft when the send itself fails", async () => {
		respond = (m, p) => (p.endsWith("/send") ? new Response("{}", { status: 400 }) : undefined);
		await expect(dispatchToolCall(env, "send_email", { ...mail, attachments: [goodAttachment] })).rejects.toThrow();
		expect(writes().some((w) => w.startsWith("DELETE"))).toBe(false);
	});
});
