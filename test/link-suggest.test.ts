import { test } from "node:test";
import assert from "node:assert/strict";
import { findLinkQuery, linkSuggestions, matchLists, resolveList, splitLinkQuery } from "../src/util/link-suggest";
import type { TaskWithList, TodoTaskList } from "../src/types/microsoft-todo";

const note = (...lines: string[]) => lines;

test("findLinkQuery picks up text typed after 'mstodo:' in the frontmatter", () => {
	const lines = note("---", "tags: home", "mstodo: groc", "---", "body");

	assert.deepEqual(findLinkQuery(lines, 2, 12), { start: 8, query: "groc" });
});

test("findLinkQuery also works on a '- ' item under mstodo, but not under another key", () => {
	const lines = note("---", "mstodo:", "  - AAA=", "  - gar", "tags:", "  - hom", "---");

	assert.deepEqual(findLinkQuery(lines, 3, 7), { start: 4, query: "gar" });
	assert.equal(findLinkQuery(lines, 5, 7), null);
});

test("findLinkQuery ignores the body and other keys", () => {
	const lines = note("---", "title: x", "---", "mstodo: groc");

	assert.equal(findLinkQuery(lines, 1, 8), null);
	assert.equal(findLinkQuery(lines, 3, 12), null);
});

test("findLinkQuery offers every list straight after 'mstodo: '", () => {
	assert.deepEqual(findLinkQuery(note("---", "mstodo: ", "---"), 1, 8), { start: 8, query: "" });
});

test("splitLinkQuery separates 'List; task' at the first semicolon", () => {
	assert.deepEqual(splitLinkQuery("Groc"), { list: "Groc", task: null });
	assert.deepEqual(splitLinkQuery("🛒Grocery; mil"), { list: "🛒Grocery", task: "mil" });
	assert.deepEqual(splitLinkQuery("Grocery;"), { list: "Grocery", task: "" });
});

const list = (id: string, displayName: string): TodoTaskList => ({
	id,
	displayName,
	isOwner: true,
	isShared: false,
	wellknownListName: "none",
});
const lists = [list("g", "🛒Grocery"), list("gar", "🧑‍🔧 Garage"), list("b", "Books")];

test("matchLists filters names case-insensitively, ignoring emoji", () => {
	assert.deepEqual(matchLists(lists, "GAR").map((l) => l.id), ["gar"]);
	assert.deepEqual(matchLists(lists, "").map((l) => l.id), ["g", "gar", "b"]);
});

test("resolveList prefers an exact name, then a single partial match", () => {
	assert.equal(resolveList(lists, "🛒Grocery")?.id, "g");
	assert.equal(resolveList(lists, "books")?.id, "b");
	assert.equal(resolveList(lists, "gar")?.id, "gar");
	assert.equal(resolveList(lists, "g"), null);
});

const taskIn = (id: string, listId: string, title: string, status: TaskWithList["status"] = "notStarted"): TaskWithList => ({
	id,
	title,
	status,
	importance: "normal",
	isReminderOn: false,
	createdDateTime: "2026-12-01T08:00:00Z",
	lastModifiedDateTime: "2026-12-01T08:00:00Z",
	listId,
	listName: lists.find((l) => l.id === listId)?.displayName ?? "",
	source: "todo",
});
const tasks = [taskIn("milk", "g", "Milk"), taskIn("eggs", "g", "Eggs"), taskIn("cable", "gar", "Ethernet cable")];
const loaded = { signedIn: true, loaded: true, lists, allTasks: tasks };

test("linkSuggestions offers lists first, then the chosen list's tasks", () => {
	assert.deepEqual(
		linkSuggestions(loaded, "gro", []).map((s) => (s.kind === "list" ? s.list.id : s.kind)),
		["g"]
	);
	assert.deepEqual(
		linkSuggestions(loaded, "🛒Grocery; mi", []).map((s) => (s.kind === "task" ? s.task.id : s.kind)),
		["milk"]
	);
	assert.deepEqual(
		linkSuggestions(loaded, "Grocery; ", ["eggs"]).map((s) => (s.kind === "task" ? s.task.id : s.kind)),
		["milk"]
	);
});

test("linkSuggestions explains, rather than going blank, when there's nothing to pick", () => {
	const info = (state: Parameters<typeof linkSuggestions>[0], query: string) =>
		linkSuggestions(state, query, []).map((s) => (s.kind === "info" ? s.text : s.kind));

	assert.match(info({ ...loaded, signedIn: false }, "")[0], /Connect your Microsoft account/);
	assert.match(info({ ...loaded, loaded: false }, "")[0], /Loading/);
	assert.match(info(loaded, "zzz")[0], /No list matches "zzz"/);
	assert.match(info(loaded, "g; milk")[0], /doesn't match exactly one list/);
	assert.match(info(loaded, "books; x")[0], /No open task in Books/);
});
