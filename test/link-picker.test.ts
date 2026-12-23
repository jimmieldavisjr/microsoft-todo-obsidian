import { test } from "node:test";
import assert from "node:assert/strict";
import { linkableLists, linkableTasks, linkedTaskLabel } from "../src/util/note-tasks";
import type { TaskWithList, TodoTaskList } from "../src/types/microsoft-todo";

function task(id: string, overrides: Partial<TaskWithList> = {}): TaskWithList {
	return {
		id,
		title: id,
		status: "notStarted",
		importance: "normal",
		isReminderOn: false,
		createdDateTime: "2026-12-01T08:00:00Z",
		lastModifiedDateTime: "2026-12-01T08:00:00Z",
		listId: "grocery",
		listName: "Grocery",
		source: "todo",
		...overrides,
	};
}

const list = (id: string, displayName: string, wellknownListName: TodoTaskList["wellknownListName"] = "none"): TodoTaskList => ({
	id,
	displayName,
	isOwner: true,
	isShared: false,
	wellknownListName,
});

const lists = [list("grocery", "Grocery"), list("garage", "Garage"), list("flagged", "Flagged Emails", "flaggedEmails")];

test("linkableLists counts each list's open To Do tasks and leaves out Flagged Emails", () => {
	const all = [
		task("milk"),
		task("eggs"),
		task("done", { status: "completed" }),
		task("cable", { listId: "garage", listName: "Garage" }),
		task("planner", { source: "planner" }),
	];

	const choices = linkableLists(lists, all).map(({ list, openCount }) => [list.displayName, openCount]);

	assert.deepEqual(choices, [
		["Grocery", 2],
		["Garage", 1],
	]);
});

test("linkableTasks lists the list's open tasks, minus ones the note already records", () => {
	const all = [
		task("milk"),
		task("eggs"),
		task("done", { status: "completed" }),
		task("cable", { listId: "garage", listName: "Garage" }),
	];

	assert.deepEqual(linkableTasks(all, "grocery", ["eggs"]).map((t) => t.id), ["milk"]);
});

test("linkedTaskLabel names a recorded task by list and title, or null when it isn't loaded", () => {
	const all = [task("milk-id", { title: "Milk" })];

	assert.equal(linkedTaskLabel(all, "milk-id"), "Grocery › Milk");
	assert.equal(linkedTaskLabel(all, "gone-id"), null);
});
