import { test } from "node:test";
import assert from "node:assert/strict";
import { onRequest } from "./obsidian-stub";
import { GraphClient } from "../src/graph/GraphClient";
import { TodoApi } from "../src/graph/TodoApi";
import type { MicrosoftAuth } from "../src/auth/MicrosoftAuth";
import type { TodoTaskList } from "../src/types/microsoft-todo";

const GRAPH = "https://graph.microsoft.com/v1.0";
const auth = { getAccessToken: async () => "token" } as unknown as MicrosoftAuth;

const list = (displayName: string, isOwner: boolean): TodoTaskList => ({
	id: displayName,
	displayName,
	isOwner,
	isShared: !isOwner,
	wellknownListName: "none",
});

const sharedWithMe = list("Grocery", false);
const owned = [list("Tasks", true), list("Garage", true)];

// Reproduces #7: plain /me/todo/lists drops owned lists; /delta pages through all of them.
function graphWithListsBug(): string[] {
	const requested: string[] = [];
	onRequest(({ url }) => {
		requested.push(url);
		if (url.startsWith(`${GRAPH}/me/todo/lists?`)) return { status: 200, body: { value: [sharedWithMe] } };
		if (url === `${GRAPH}/me/todo/lists/delta`)
			return { status: 200, body: { value: [sharedWithMe, owned[0]], "@odata.nextLink": `${GRAPH}/me/todo/lists/delta?$skiptoken=1` } };
		if (url === `${GRAPH}/me/todo/lists/delta?$skiptoken=1`)
			return { status: 200, body: { value: [owned[1]], "@odata.deltaLink": `${GRAPH}/me/todo/lists/delta?$deltatoken=2` } };
		return { status: 404 };
	});
	return requested;
}

test("getLists returns every list, including ones /me/todo/lists omits", async () => {
	graphWithListsBug();

	const lists = await new TodoApi(new GraphClient(auth)).getLists();

	assert.deepEqual(lists.map((l) => l.displayName), ["Grocery", "Tasks", "Garage"]);
});

test("getLists follows nextLink and stops at the deltaLink page", async () => {
	const requested = graphWithListsBug();

	await new TodoApi(new GraphClient(auth)).getLists();

	assert.deepEqual(requested, [`${GRAPH}/me/todo/lists/delta`, `${GRAPH}/me/todo/lists/delta?$skiptoken=1`]);
});
