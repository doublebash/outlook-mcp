import { ToolError } from "@bashco/mcp-toolkit";
import type { Env } from "../types.js";
import { attachmentTools } from "./attachments.js";
import { annotationsFor, markUntrusted, UNTRUSTED_NOTE, UNTRUSTED_TOOLS } from "./safety.js";
import { calendarTools } from "./calendar.js";
import { contactsTools } from "./contacts.js";
import { emailTools } from "./email.js";
import { filesTools } from "./files.js";
import { mailboxTools } from "./mailbox.js";
import { meetingsTools } from "./meetings.js";
import { tasksTools } from "./tasks.js";

const ALL_TOOL_BUNDLES = [
	emailTools,
	attachmentTools,
	calendarTools,
	contactsTools,
	tasksTools,
	mailboxTools,
	filesTools,
	meetingsTools,
] as const;

// Concatenate every per-domain bundle's tool definitions into one array.
// Safety labels and the untrusted-content note are added here so no domain file
// can forget them.
export const toolDefinitions = ALL_TOOL_BUNDLES.flatMap((b) => b.toolDefinitions).map((def) => ({
	...def,
	description: UNTRUSTED_TOOLS.has(def.name)
		? `${def.description} ${UNTRUSTED_NOTE}`
		: def.description,
	annotations: annotationsFor(def.name),
}));

// Build a name -> dispatch function map for O(1) lookup.
const dispatchByName = new Map<string, (env: Env, args: unknown) => Promise<unknown>>();
for (const bundle of ALL_TOOL_BUNDLES) {
	for (const def of bundle.toolDefinitions) {
		dispatchByName.set(def.name, (env, args) => bundle.dispatch(env, def.name, args));
	}
}

export async function dispatchToolCall(
	env: Env,
	name: string,
	args: unknown,
): Promise<unknown> {
	const dispatch = dispatchByName.get(name);
	if (!dispatch) throw ToolError.validation(`unknown tool: ${name}`);
	return markUntrusted(name, await dispatch(env, args));
}
