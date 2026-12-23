import type { TaskWithList, TodoTaskList } from "../types/microsoft-todo";
import { NOTE_TASKS_KEY, linkableLists, linkableTasks } from "./note-tasks";

/**
 * Pure helpers for typing a task into the `mstodo` property as text:
 * `mstodo: Grocery; milk` suggests lists, then that list's tasks, and the
 * chosen task is written as its ID.
 */

const KEY_LINE = new RegExp(`^${NOTE_TASKS_KEY}:\\s?(.*)$`);
const KEY_ONLY = new RegExp(`^${NOTE_TASKS_KEY}:\\s*$`);
const ANY_KEY = /^[^\s#-][^:]*:/;
const LIST_ITEM = /^\s*-\s+(.*)$/;

/**
 * What has been typed for `mstodo` up to the cursor, and where it starts on the
 * line - or null when the cursor isn't on an `mstodo` value in the frontmatter.
 * Handles `mstodo: text` and `  - text` items under `mstodo:`.
 */
export function findLinkQuery(lines: string[], line: number, ch: number): { start: number; query: string } | null {
	if (lines[0]?.trim() !== "---") return null;
	const end = lines.findIndex((text, index) => index > 0 && text.trim() === "---");
	if (end === -1 || line <= 0 || line >= end) return null;

	const before = lines[line].slice(0, ch);

	const inline = KEY_LINE.exec(before);
	if (inline) return { start: before.length - inline[1].length, query: inline[1] };

	const item = LIST_ITEM.exec(before);
	if (!item) return null;
	for (let index = line - 1; index > 0; index--) {
		if (!ANY_KEY.test(lines[index])) continue;
		return KEY_ONLY.test(lines[index]) ? { start: before.length - item[1].length, query: item[1] } : null;
	}
	return null;
}

/** `List; task` → the list part and, once a `;` is typed, the task part. */
export function splitLinkQuery(query: string): { list: string; task: string | null } {
	const at = query.indexOf(";");
	if (at === -1) return { list: query.trim(), task: null };
	return { list: query.slice(0, at).trim(), task: query.slice(at + 1).trim() };
}

/** Letters, digits and spaces only, lower-cased: so "groc" finds "🛒Grocery". */
export function searchable(text: string): string {
	return text
		.replace(/[^\p{L}\p{N} ]/gu, "")
		.trim()
		.toLowerCase();
}

export function matchLists(lists: TodoTaskList[], query: string): TodoTaskList[] {
	const wanted = searchable(query);
	return lists.filter((list) => searchable(list.displayName).includes(wanted));
}

/** The list a `List;` prefix means: an exact name first, otherwise the only partial match. */
export function resolveList(lists: TodoTaskList[], query: string): TodoTaskList | null {
	const wanted = searchable(query);
	const exact = lists.find((list) => searchable(list.displayName) === wanted);
	if (exact) return exact;
	const partial = matchLists(lists, query);
	return partial.length === 1 ? partial[0] : null;
}

export type LinkSuggestion =
	| { kind: "list"; list: TodoTaskList; openCount: number }
	| { kind: "task"; task: TaskWithList }
	/** Explains why there's nothing to pick, instead of showing nothing. */
	| { kind: "info"; text: string };

export interface LinkSuggestState {
	signedIn: boolean;
	/** False until lists and tasks have loaded at least once. */
	loaded: boolean;
	lists: TodoTaskList[];
	allTasks: TaskWithList[];
}

/**
 * What to offer for `query`, as typed for the `mstodo` property: lists until a
 * `;` is typed, then that list's open tasks not already in `recordedIds`.
 * Shared by the source-mode autocomplete and the Properties panel.
 */
export function linkSuggestions(state: LinkSuggestState, query: string, recordedIds: string[]): LinkSuggestion[] {
	if (!state.signedIn) return [{ kind: "info", text: "Connect your Microsoft account to pick a To Do task." }];
	if (!state.loaded) return [{ kind: "info", text: "Loading your To Do lists… keep typing." }];

	const choices = linkableLists(state.lists, state.allTasks);
	const { list: listQuery, task: taskQuery } = splitLinkQuery(query);

	if (taskQuery === null) {
		const shown = new Set(matchLists(choices.map((choice) => choice.list), listQuery).map((list) => list.id));
		const matching = choices.filter((choice) => shown.has(choice.list.id));
		if (matching.length === 0) return [{ kind: "info", text: `No list matches "${listQuery}".` }];
		return matching.map((choice) => ({ kind: "list", ...choice }));
	}

	const list = resolveList(
		choices.map((choice) => choice.list),
		listQuery
	);
	if (!list) return [{ kind: "info", text: `"${listQuery}" doesn't match exactly one list.` }];

	const wanted = searchable(taskQuery);
	const tasks = linkableTasks(state.allTasks, list.id, recordedIds).filter((task) => searchable(task.title).includes(wanted));
	if (tasks.length === 0) return [{ kind: "info", text: `No open task in ${list.displayName} matches "${taskQuery}".` }];
	return tasks.map((task) => ({ kind: "task", task }));
}
