import { ToolError, createUpstreamClient } from "@bashco/mcp-toolkit";
import { getValidAccessToken } from "./auth.js";
import type { Env } from "./types.js";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

interface GraphErrorEnvelope {
	error?: {
		code?: string;
		message?: string;
		innerError?: { "request-id"?: string; date?: string };
	};
}

// Microsoft Graph error parser. Extracts `error.code` (the stable
// machine-readable identifier like `ErrorItemNotFound`, `ErrorAccessDenied`,
// `ErrorMessageSizeExceeded`) and surfaces it to Claude alongside the message,
// so Claude can branch on the failure type.
function parseGraphError(internal: string): { code?: string; message?: string } | null {
	// internal is shaped like `Graph 404: {...json...}`
	const m = internal.match(/Graph \d+: ([\s\S]+)$/);
	if (!m || !m[1]) return null;
	try {
		const parsed = JSON.parse(m[1]) as GraphErrorEnvelope;
		if (!parsed.error) return null;
		const result: { code?: string; message?: string } = {};
		if (parsed.error.code) result.code = parsed.error.code;
		if (parsed.error.message) result.message = parsed.error.message;
		return result;
	} catch {
		return null;
	}
}

type GraphInit = {
	method: "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
	path: string;
	body?: unknown;
	query?: Record<string, string | number | undefined>;
	headers?: Record<string, string>;
};

// Last line of defence for every Graph call. Callers encode ids and paths
// (encodeId, encodeOneDrivePath); this catches one that forgot, because URL
// parsing silently resolves `..` and would send the request to a different
// resource than the one the tool names.
export function assertSafeGraphPath(path: string): void {
	const pathname = path.split("?", 1)[0] ?? "";
	const climbs = pathname.split("/").some((seg) => /^(?:\.|%2e){1,2}$/i.test(seg));
	if (climbs || /[\\\t\r\n]/.test(pathname) || path.includes("#")) {
		throw ToolError.validation("invalid id or path", `Unsafe Graph path: ${path.slice(0, 256)}`);
	}
}

async function graphFetch(env: Env, init: GraphInit): Promise<unknown> {
	assertSafeGraphPath(init.path);
	const token = await getValidAccessToken(env);
	const client = createUpstreamClient({
		upstreamName: "Graph",
		baseUrl: GRAPH_BASE,
		buildHeaders: async () => ({
			Authorization: `Bearer ${token}`,
			Accept: "application/json",
		}),
	});

	try {
		return await client.fetch({
			method: init.method,
			path: init.path,
			...(init.query !== undefined ? { query: init.query } : {}),
			...(init.body !== undefined ? { body: init.body } : {}),
			...(init.headers !== undefined ? { headers: init.headers } : {}),
		});
	} catch (e) {
		// Reshape Graph's odata error envelope into a friendlier userMessage.
		if (e instanceof ToolError && typeof e.internalMessage === "string") {
			const parsed = parseGraphError(e.internalMessage);
			if (parsed?.code || parsed?.message) {
				const detail = parsed.code
					? `${parsed.code}${parsed.message ? `: ${parsed.message}` : ""}`
					: parsed.message ?? "";
				throw new ToolError({
					userMessage: `Outlook error ${e.status ?? "unknown"}: ${detail}`,
					internalMessage: e.internalMessage,
					...(e.status !== undefined ? { status: e.status } : {}),
					upstreamName: "Graph",
				});
			}
		}
		throw e;
	}
}

export async function graphGet(
	env: Env,
	path: string,
	query?: Record<string, string | number | undefined>,
	headers?: Record<string, string>,
): Promise<unknown> {
	return graphFetch(env, {
		method: "GET",
		path,
		...(query !== undefined ? { query } : {}),
		...(headers !== undefined ? { headers } : {}),
	});
}

// ── Paging ────────────────────────────────────────────────────────────────────
// Graph advertises the next page as an absolute `@odata.nextLink`. Microsoft's
// paging guidance is explicit that the whole URL has to be reused as-is:
//
//   "Depending on the API that the query is being performed against, the
//    @odata.nextLink URL value contains either a $skiptoken or a $skip query
//    parameter. Any other query parameters that were present in the original
//    request are also encoded in this URL. Don't try to extract the $skiptoken
//    or $skip value and use it in a different request."
//
// Pulling one named token out of the link and rebuilding the query looks like it
// works — until it meets an endpoint that pages with the other form, where the
// lookup returns null and paging silently stops after page one. /me/events is
// one such endpoint. Silent truncation is worse than an error, so we follow the
// link instead of second-guessing it.
//
// The link still gets validated before it's followed: it arrives inside a
// response body, and a bearer token must never be sent to a host we didn't mean
// to call.
export function resolveNextLinkPath(nextLink: string): string {
	let url: URL;
	try {
		url = new URL(nextLink);
	} catch {
		throw new ToolError({
			userMessage: "Outlook returned a malformed pagination link.",
			internalMessage: `Unparseable @odata.nextLink: ${nextLink}`,
			upstreamName: "Graph",
		});
	}

	const base = new URL(GRAPH_BASE);
	const withinBase =
		url.origin === base.origin &&
		(url.pathname === base.pathname || url.pathname.startsWith(`${base.pathname}/`));
	if (!withinBase) {
		throw new ToolError({
			userMessage: "Outlook returned a pagination link pointing somewhere unexpected.",
			internalMessage: `@odata.nextLink outside ${GRAPH_BASE}: ${url.origin}${url.pathname}`,
			upstreamName: "Graph",
		});
	}

	// The upstream client concatenates baseUrl + path, so hand back everything
	// after the base — query string included, untouched.
	return `${url.pathname.slice(base.pathname.length)}${url.search}`;
}

export async function graphGetNextLink(env: Env, nextLink: string): Promise<unknown> {
	return graphFetch(env, { method: "GET", path: resolveNextLinkPath(nextLink) });
}

export async function graphPost(env: Env, path: string, body?: unknown): Promise<unknown> {
	return graphFetch(env, {
		method: "POST",
		path,
		...(body !== undefined ? { body } : {}),
	});
}

export async function graphPatch(env: Env, path: string, body?: unknown): Promise<unknown> {
	return graphFetch(env, {
		method: "PATCH",
		path,
		...(body !== undefined ? { body } : {}),
	});
}

export async function graphDelete(env: Env, path: string): Promise<unknown> {
	return graphFetch(env, { method: "DELETE", path });
}

// Shape a non-2xx raw response into the same ToolError the JSON client raises.
async function rawGraphError(response: Response): Promise<ToolError> {
	let errMsg = response.statusText;
	let errCode: string | undefined;
	try {
		const data = (await response.clone().json()) as GraphErrorEnvelope;
		errMsg = data.error?.message ?? errMsg;
		errCode = data.error?.code;
	} catch {
		// not JSON
	}
	return new ToolError({
		userMessage: `Outlook error ${response.status}: ${errCode ?? errMsg}`,
		internalMessage: `Graph ${response.status}: ${errCode ?? ""} ${errMsg}`,
		status: response.status,
		upstreamName: "Graph",
	});
}

// ── Raw-response variant ──────────────────────────────────────────────────────
// Used when we need the binary body (OneDrive attachment downloads). The
// toolkit's createUpstreamClient drops non-JSON responses on the floor, so we
// fetch directly here. Caller is responsible for consuming the body.

export async function graphRequestRaw(env: Env, path: string): Promise<Response> {
	assertSafeGraphPath(path);
	const token = await getValidAccessToken(env);
	const url = `${GRAPH_BASE}${path.startsWith("/") ? path : `/${path}`}`;
	const response = await fetch(url, {
		method: "GET",
		headers: { Authorization: `Bearer ${token}` },
		redirect: "follow",
	});

	if (!response.ok) throw await rawGraphError(response);

	return response;
}

// PUT a binary body to a Graph endpoint with an explicit Content-Type — used
// by OneDrive simple upload (`/me/drive/root:/<path>:/content`). The toolkit
// client serialises body as JSON, which is wrong for opaque file bytes.
// Parses the success-case driveItem JSON so callers can return metadata.
export async function graphPutBinary(
	env: Env,
	path: string,
	body: ArrayBuffer | Uint8Array,
	contentType: string,
): Promise<unknown> {
	assertSafeGraphPath(path);
	const token = await getValidAccessToken(env);
	const url = `${GRAPH_BASE}${path.startsWith("/") ? path : `/${path}`}`;
	const response = await fetch(url, {
		method: "PUT",
		headers: {
			Authorization: `Bearer ${token}`,
			"Content-Type": contentType,
		},
		body: body as BodyInit,
		redirect: "follow",
	});

	if (!response.ok) throw await rawGraphError(response);

	return response.json();
}

// POST for Graph's long-running operations (e.g. driveItem copy), which answer
// `202 Accepted` with an empty body and a monitor URL in the Location header.
// The toolkit client expects a JSON body, so this goes direct.
export async function graphPostAccepted(
	env: Env,
	path: string,
	body: unknown,
): Promise<{ status: number; location: string | null }> {
	assertSafeGraphPath(path);
	const token = await getValidAccessToken(env);
	const url = `${GRAPH_BASE}${path.startsWith("/") ? path : `/${path}`}`;
	const response = await fetch(url, {
		method: "POST",
		headers: {
			Authorization: `Bearer ${token}`,
			"Content-Type": "application/json",
		},
		body: JSON.stringify(body),
	});

	if (!response.ok) throw await rawGraphError(response);

	return { status: response.status, location: response.headers.get("Location") };
}
