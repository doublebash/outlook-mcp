import { describe, expect, it } from "vitest";
import app from "../src/index.js";

describe("OAuth metadata", () => {
	it("offers automatic renewal", async () => {
		const res = await app.fetch(
			new Request("https://x.test/.well-known/oauth-authorization-server"),
			{} as never,
		);
		const body = (await res.json()) as Record<string, unknown>;
		expect(body.grant_types_supported).toEqual(["authorization_code", "refresh_token"]);
	});
});

describe("OAuth token lifetime", () => {
	it("issues 8 hour access tokens at sign-in and at renewal", async () => {
		const store = new Map<string, string>();
		const env = {
			MCP_APPROVAL_CODE: "test-approval-code",
			OAUTH_KV: {
				get: async (key: string) => store.get(key) ?? null,
				put: async (key: string, value: string) => void store.set(key, value),
				delete: async (key: string) => void store.delete(key),
			},
		} as never;
		const post = (path: string, fields: Record<string, string>) =>
			app.fetch(
				new Request(`https://x.test${path}`, { method: "POST", body: new URLSearchParams(fields) }),
				env,
			);
		const verifier = "v".repeat(64);
		const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier));
		const challenge = btoa(String.fromCharCode(...new Uint8Array(digest)))
			.replace(/\+/g, "-")
			.replace(/\//g, "_")
			.replace(/=/g, "");
		const redirect_uri = "https://claude.ai/cb";

		const approved = await post("/approve", {
			code: "test-approval-code",
			params: JSON.stringify({ redirect_uri, client_id: "c", code_challenge: challenge }),
		});
		expect(approved.status).toBe(302);
		const code = new URL(approved.headers.get("Location")!).searchParams.get("code")!;

		const signIn = (await (
			await post("/token", { grant_type: "authorization_code", code, code_verifier: verifier, redirect_uri })
		).json()) as { expires_in: number; refresh_token: string };
		expect(signIn.expires_in).toBe(28800);

		const renewed = (await (
			await post("/token", { grant_type: "refresh_token", refresh_token: signIn.refresh_token, client_id: "c" })
		).json()) as { expires_in: number };
		expect(renewed.expires_in).toBe(28800);
	});
});
