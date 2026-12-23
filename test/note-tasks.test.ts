import { test } from "node:test";
import assert from "node:assert/strict";
import { NOTE_TASKS_KEY, addTaskId, hasLoadedTask, readTaskIds, tasksForNote } from "../src/util/note-tasks";
import { parseQuery, runQuery } from "../src/query/query";
import type { TaskWithList } from "../src/types/microsoft-todo";

const NOTE = "Life/Christmas packing.md";

function task(id: string, overrides: Partial<TaskWithList> = {}): TaskWithList {
	return {
		id,
		title: id,
		status: "notStarted",
		importance: "normal",
		isReminderOn: false,
		createdDateTime: "2026-12-01T08:00:00Z",
		lastModifiedDateTime: "2026-12-01T08:00:00Z",
		listId: "L1",
		listName: "Tasks",
		source: "todo",
		...overrides,
	};
}

const noteLink = (path: string) => ({
	id: `r-${path}`,
	webUrl: `obsidian://open?vault=V&file=${encodeURIComponent(path)}`,
	applicationName: "Obsidian",
	externalId: path,
});

test("readTaskIds accepts a list or a single string and drops junk and duplicates", () => {
	assert.deepEqual(readTaskIds(["a", " b ", "a", "", 5, null]), ["a", "b"]);
	assert.deepEqual(readTaskIds("solo"), ["solo"]);
	assert.deepEqual(readTaskIds(undefined), []);
	assert.deepEqual(readTaskIds({ nope: 1 }), []);
});

test("addTaskId appends, keeps existing IDs and never duplicates", () => {
	const fm: Record<string, unknown> = { title: "Keep me" };
	addTaskId(fm, "T1");
	addTaskId(fm, "T2");
	addTaskId(fm, "T1");
	assert.deepEqual(fm[NOTE_TASKS_KEY], ["T1", "T2"]);
	assert.equal(fm.title, "Keep me");
});

test("addTaskId upgrades a hand-written single string to a list", () => {
	const fm: Record<string, unknown> = { [NOTE_TASKS_KEY]: "T1" };
	addTaskId(fm, "T2");
	assert.deepEqual(fm[NOTE_TASKS_KEY], ["T1", "T2"]);
});

test("tasksForNote finds tasks by recorded ID, by link back, or both - once each", () => {
	const all = [
		task("byId"),
		task("byLink", { linkedResources: [noteLink(NOTE)] }),
		task("both", { linkedResources: [noteLink(NOTE)] }),
		task("other", { linkedResources: [noteLink("Elsewhere.md")] }),
		task("unrelated"),
		task("planner", { source: "planner", linkedResources: [noteLink(NOTE)] }),
	];
	const found = tasksForNote(all, NOTE, ["byId", "both"]).map((t) => t.id);
	assert.deepEqual(found.sort(), ["both", "byId", "byLink"]);
});

test("tasksForNote tolerates a missing .md and a leading slash", () => {
	const all = [task("a", { linkedResources: [noteLink("/Life/Christmas packing")] })];
	assert.deepEqual(tasksForNote(all, NOTE, []).map((t) => t.id), ["a"]);
});

test("linked: this also matches a task whose ID the note records, even with no link on the task", () => {
	const { spec } = parseQuery("linked: this");
	const tasks = [task("recorded"), task("stranger")];
	const shown = runQuery(tasks, spec, { notePath: NOTE, noteTaskIds: ["recorded"] }).map((t) => t.id);
	assert.deepEqual(shown, ["recorded"]);
});

test("recorded IDs do not affect linked: none, or a named note", () => {
	const tasks = [task("recorded")];
	const none = runQuery(tasks, parseQuery("linked: none").spec, { notePath: NOTE, noteTaskIds: ["recorded"] });
	assert.equal(none.length, 1);
	const named = runQuery(tasks, parseQuery("linked: Other").spec, { notePath: NOTE, noteTaskIds: ["recorded"] });
	assert.equal(named.length, 0);
});

test("hasLoadedTask is true only when a recorded ID belongs to a loaded task", () => {
	const all = [task("real")];

	assert.equal(hasLoadedTask(all, ["real"]), true);
	assert.equal(hasLoadedTask(all, ["any text", "real"]), true);
	assert.equal(hasLoadedTask(all, ["any text"]), false);
	assert.equal(hasLoadedTask(all, []), false);
});
