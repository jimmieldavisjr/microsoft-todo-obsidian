import { test } from "node:test";
import assert from "node:assert/strict";
import { parseQuery, runQuery } from "../src/query/query";
import type { TaskWithList } from "../src/types/microsoft-todo";

const TODAY = new Date(2026, 11, 11); // 11 Dec 2026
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

const due = (date: string) => ({ dateTime: `${date}T00:00:00.0000000`, timeZone: "UTC" });
const noteLink = (path: string) => ({
	id: `r-${path}`,
	webUrl: `obsidian://open?vault=V&file=${encodeURIComponent(path)}`,
	applicationName: "Obsidian",
	externalId: path,
});

const ids = (tasks: TaskWithList[]) => tasks.map((t) => t.id);
const run = (source: string, tasks: TaskWithList[]) => {
	const { spec, errors } = parseQuery(source);
	assert.deepEqual(errors, []);
	return ids(runQuery(tasks, spec, { notePath: NOTE, today: TODAY }));
};

test("an empty block shows every open To Do task", () => {
	const tasks = [task("a"), task("b", { status: "completed" })];
	assert.deepEqual(run("", tasks), ["a"]);
});

test("status: all and completed include finished tasks", () => {
	const tasks = [task("a"), task("b", { status: "completed" })];
	assert.deepEqual(run("status: all", tasks).sort(), ["a", "b"]);
	assert.deepEqual(run("status: completed", tasks), ["b"]);
});

test("Planner tasks are never shown", () => {
	assert.deepEqual(run("", [task("a", { source: "planner" })]), []);
});

test("list matches names case-insensitively, comma separated", () => {
	const tasks = [task("a", { listName: "Home" }), task("b", { listName: "Work" }), task("c", { listName: "Tasks" })];
	assert.deepEqual(run("list: home, WORK", tasks).sort(), ["a", "b"]);
});

test("tag matches To Do categories and ignores a leading #", () => {
	const tasks = [task("a", { categories: ["Christmas"] }), task("b", { categories: ["work"] }), task("c")];
	assert.deepEqual(run("tag: #christmas", tasks), ["a"]);
	assert.deepEqual(run("tags: work, christmas", tasks).sort(), ["a", "b"]);
});

test("linked: this matches a linked resource pointing at this note", () => {
	const tasks = [task("a", { linkedResources: [noteLink(NOTE)] }), task("b", { linkedResources: [noteLink("Other.md")] }), task("c")];
	assert.deepEqual(run("linked: this", tasks), ["a"]);
});

test("linked: this also matches the 'Obsidian note:' line in the task's notes", () => {
	const body = { contentType: "text" as const, content: `Buy wrap\nObsidian note: obsidian://open?vault=V&file=${encodeURIComponent(NOTE)}` };
	assert.deepEqual(run("linked: this", [task("a", { body })]), ["a"]);
});

test("linked: tolerates a missing .md and any/none", () => {
	const tasks = [task("a", { linkedResources: [noteLink("Notes/Plan.md")] }), task("b")];
	assert.deepEqual(run("linked: Notes/Plan", tasks), ["a"]);
	assert.deepEqual(run("linked: any", tasks), ["a"]);
	assert.deepEqual(run("linked: none", tasks), ["b"]);
});

test("due filters: today, overdue, upcoming, none, comparisons and dates", () => {
	const tasks = [
		task("past", { dueDateTime: due("2026-12-10") }),
		task("today", { dueDateTime: due("2026-12-11") }),
		task("soon", { dueDateTime: due("2026-12-14") }),
		task("xmas", { dueDateTime: due("2026-12-25") }),
		task("undated"),
	];
	assert.deepEqual(run("due: today", tasks), ["today"]);
	assert.deepEqual(run("due: overdue", tasks), ["past"]);
	assert.deepEqual(run("due: upcoming", tasks).sort(), ["soon", "xmas"]);
	assert.deepEqual(run("due: none", tasks), ["undated"]);
	assert.deepEqual(run("due: any", tasks).length, 4);
	assert.deepEqual(run("due: <= today", tasks).sort(), ["past", "today"]);
	assert.deepEqual(run("due: > today", tasks).sort(), ["soon", "xmas"]);
	assert.deepEqual(run("due: <= +3", tasks).sort(), ["past", "soon", "today"]);
	assert.deepEqual(run("due: 2026-12-25", tasks), ["xmas"]);
	assert.deepEqual(run("due: >= 2026-12-14", tasks).sort(), ["soon", "xmas"]);
});

test("importance, search, sort and limit", () => {
	const tasks = [
		task("b", { title: "Buy wrapping paper", importance: "high", dueDateTime: due("2026-12-20") }),
		task("a", { title: "Pack suitcase", dueDateTime: due("2026-12-15") }),
		task("c", { title: "Wrap gifts", body: { contentType: "text", content: "use the paper" } }),
	];
	assert.deepEqual(run("importance: high", tasks), ["b"]);
	assert.deepEqual(run("search: paper", tasks).sort(), ["b", "c"]);
	assert.deepEqual(run("sort: due", tasks), ["a", "b", "c"]);
	assert.deepEqual(run("sort: due desc", tasks), ["b", "a", "c"]);
	assert.deepEqual(run("sort: title", tasks), ["b", "a", "c"]);
	assert.deepEqual(run("sort: due\nlimit: 2", tasks), ["a", "b"]);
});

test("filters combine, and comments and blank lines are ignored", () => {
	const tasks = [
		task("a", { listName: "Home", categories: ["xmas"], linkedResources: [noteLink(NOTE)] }),
		task("b", { listName: "Home", categories: ["xmas"] }),
		task("c", { listName: "Work", categories: ["xmas"], linkedResources: [noteLink(NOTE)] }),
	];
	assert.deepEqual(run("# packing\n\nlist: Home\ntag: xmas\nlinked: this", tasks), ["a"]);
});

test("mistakes are reported with line numbers, not thrown", () => {
	const { errors } = parseQuery("status: maybe\nbogus: 1\nsort: sideways\nlimit: 0\ndue: someday\nnot a line\nlist:");
	assert.equal(errors.length, 7);
	assert.match(errors[0] ?? "", /^Line 1: status must be/);
	assert.match(errors[1] ?? "", /^Line 2: unknown key "bogus"/);
	assert.match(errors[5] ?? "", /^Line 6: expected "key: value"/);
	assert.match(errors[6] ?? "", /^Line 7: "list" needs a value/);
});
