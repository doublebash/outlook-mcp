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
