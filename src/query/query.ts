import { addDays, daysBetween, fromGraphDate, parseDateInput, startOfToday } from "../util/date";
import { normaliseNotePath, taskNotePaths } from "../util/note-reference";
import { sortTasks, type SortDirection, type SortField } from "../util/task-filters";
import type { Importance, TaskWithList } from "../types/microsoft-todo";

/**
 * The `mstodo` code block: a small `key: value` language that pulls tasks out of
 * Microsoft To Do and shows them in a note.
 *
 *   ```mstodo
 *   linked: this
 *   status: open
 *   due: <= today
 *   sort: due
 *   ```
 *
 * Everything in this file is pure (no Obsidian, no network) so it can be tested.
 */

export type QueryStatus = "open" | "completed" | "all";
export type DueComparator = "<" | "<=" | "=" | ">=" | ">";

export type DueFilter =
	| { kind: "any" }
	| { kind: "none" }
	| { kind: "overdue" }
	| { kind: "upcoming" }
	/** `offset` is whole days from today (0 = today). */
	| { kind: "compare"; op: DueComparator; offset: number | { date: Date } };

export interface QuerySpec {
	title: string | null;
	lists: string[];
	status: QueryStatus;
	due: DueFilter | null;
	tags: string[];
	importance: Importance | null;
	/** `this`, a note path / name, `any` (has a linked note) or `none`. */
	linked: string | null;
	search: string | null;
	sortField: SortField;
	sortDirection: SortDirection;
	limit: number | null;
}

export interface ParsedQuery {
	spec: QuerySpec;
	errors: string[];
}

export interface QueryContext {
	/** Vault path of the note the block sits in. */
	notePath: string;
	/** Task IDs recorded in this note's `mstodo` property, so `linked: this` works without a link on the task. */
	noteTaskIds?: string[];
	/** Defaults to now; injectable for tests. */
	today?: Date;
}

const SORT_ALIASES: Record<string, SortField> = {
	due: "dueDate",
	duedate: "dueDate",
	importance: "importance",
	title: "title",
	name: "title",
	created: "created",
};

const KEYS = ["title", "list", "lists", "status", "due", "tag", "tags", "importance", "linked", "search", "sort", "limit"];

export function defaultSpec(): QuerySpec {
	return {
		title: null,
		lists: [],
		status: "open",
		due: null,
		tags: [],
		importance: null,
		linked: null,
		search: null,
		sortField: "dueDate",
		sortDirection: "asc",
		limit: null,
	};
}

/* -------------------------------------------------------------------------- */
/* Parsing                                                                    */
/* -------------------------------------------------------------------------- */

export function parseQuery(source: string): ParsedQuery {
	const spec = defaultSpec();
	const errors: string[] = [];

	for (const [index, rawLine] of source.split("\n").entries()) {
		const line = rawLine.trim();
		if (!line || line.startsWith("#") || line.startsWith("//")) continue;

		const colon = line.indexOf(":");
		if (colon === -1) {
			errors.push(`Line ${index + 1}: expected "key: value", got "${line}".`);
			continue;
		}

		const key = line.slice(0, colon).trim().toLowerCase();
		const value = line.slice(colon + 1).trim();
		const problem = applyKey(spec, key, value);
		if (problem) errors.push(`Line ${index + 1}: ${problem}`);
	}

	return { spec, errors };
}

function applyKey(spec: QuerySpec, key: string, value: string): string | null {
	if (!value) return `"${key}" needs a value.`;

	switch (key) {
		case "title":
			spec.title = value;
			return null;
		case "list":
		case "lists":
			spec.lists = splitList(value);
			return null;
		case "status": {
			const status = value.toLowerCase();
			if (status !== "open" && status !== "completed" && status !== "all") {
				return `status must be open, completed or all (got "${value}").`;
			}
			spec.status = status;
			return null;
		}
		case "due": {
			const due = parseDue(value);
			if (!due) return `could not understand due: ${value}. Try today, overdue, upcoming, none, <= today, or 2026-12-25.`;
			spec.due = due;
			return null;
		}
		case "tag":
		case "tags":
			spec.tags = splitList(value).map((tag) => tag.replace(/^#/, ""));
			return null;
		case "importance": {
			const importance = value.toLowerCase();
			if (importance !== "high" && importance !== "normal" && importance !== "low") {
				return `importance must be high, normal or low (got "${value}").`;
			}
			spec.importance = importance;
			return null;
		}
		case "linked":
			spec.linked = value.toLowerCase() === "this" ? "this" : value;
			return null;
		case "search":
			spec.search = value;
			return null;
		case "sort": {
			const [field, direction] = value.toLowerCase().split(/\s+/);
			const sortField = SORT_ALIASES[field ?? ""];
			if (!sortField) return `sort must be due, importance, title or created (got "${field}").`;
			if (direction && direction !== "asc" && direction !== "desc") return `sort direction must be asc or desc (got "${direction}").`;
			spec.sortField = sortField;
			spec.sortDirection = direction === "desc" ? "desc" : "asc";
			return null;
		}
		case "limit": {
			const limit = Number(value);
			if (!Number.isInteger(limit) || limit < 1) return `limit must be a whole number above 0 (got "${value}").`;
			spec.limit = limit;
			return null;
		}
		default:
			return `unknown key "${key}". Known keys: ${KEYS.join(", ")}.`;
	}
}

function splitList(value: string): string[] {
	return value
		.split(",")
		.map((part) => part.trim())
		.filter(Boolean);
}

function parseDue(value: string): DueFilter | null {
	const text = value.trim().toLowerCase();
	if (text === "any") return { kind: "any" };
	if (text === "none") return { kind: "none" };
	if (text === "overdue") return { kind: "overdue" };
	if (text === "upcoming") return { kind: "upcoming" };
	if (text === "today") return { kind: "compare", op: "=", offset: 0 };
	if (text === "tomorrow") return { kind: "compare", op: "=", offset: 1 };

	const match = /^(<=|>=|<|>|=)?\s*(.+)$/.exec(text);
	if (!match) return null;
	const op = (match[1] ?? "=") as DueComparator;
	const operand = parseDueOperand(match[2] ?? "");
	return operand === null ? null : { kind: "compare", op, offset: operand };
}

function parseDueOperand(text: string): number | { date: Date } | null {
	if (text === "today") return 0;
	if (text === "tomorrow") return 1;
	if (text === "yesterday") return -1;
	const relative = /^([+-]\d+)d?$/.exec(text);
	if (relative) return Number(relative[1]);
	const date = parseDateInput(text);
	return date ? { date } : null;
}

/* -------------------------------------------------------------------------- */
/* Running                                                                    */
/* -------------------------------------------------------------------------- */

export function runQuery(tasks: TaskWithList[], spec: QuerySpec, context: QueryContext): TaskWithList[] {
	const today = context.today ?? startOfToday();
	const lists = spec.lists.map((name) => name.toLowerCase());
	const tags = spec.tags.map((tag) => tag.toLowerCase());
	const search = spec.search?.toLowerCase() ?? null;

	const matched = tasks.filter((task) => {
		// Planner tasks are read-only here and not part of To Do.
		if (task.source !== "todo") return false;

		const completed = task.status === "completed";
		if (spec.status === "open" && completed) return false;
		if (spec.status === "completed" && !completed) return false;

		if (lists.length > 0 && !lists.includes(task.listName.toLowerCase())) return false;
		if (spec.importance && task.importance !== spec.importance) return false;

		if (tags.length > 0) {
			const own = (task.categories ?? []).map((category) => category.toLowerCase());
			if (!tags.some((tag) => own.includes(tag))) return false;
		}

		if (search) {
			const haystack = `${task.title}\n${task.body?.content ?? ""}`.toLowerCase();
			if (!haystack.includes(search)) return false;
		}

		if (spec.due && !matchesDue(task, spec.due, today)) return false;
		if (spec.linked && !matchesLinked(task, spec.linked, context)) return false;
		return true;
	});

	const sorted = sortTasks(matched, spec.sortField, spec.sortDirection);
	// sortTasks flips undated tasks to the front on a descending due sort; in a note
	// they read better at the end whichever way round the dates go.
	const ordered =
		spec.sortField === "dueDate"
			? [...sorted.filter((task) => task.dueDateTime), ...sorted.filter((task) => !task.dueDateTime)]
			: sorted;
	return spec.limit ? ordered.slice(0, spec.limit) : ordered;
}

function matchesDue(task: TaskWithList, filter: DueFilter, today: Date): boolean {
	const due = fromGraphDate(task.dueDateTime);
	switch (filter.kind) {
		case "any":
			return due !== null;
		case "none":
			return due === null;
		case "overdue":
			return due !== null && daysBetween(today, due) < 0;
		case "upcoming":
			return due !== null && daysBetween(today, due) > 0;
		case "compare": {
			if (!due) return false;
			const target = typeof filter.offset === "number" ? addDays(today, filter.offset) : filter.offset.date;
			const diff = daysBetween(target, due);
			switch (filter.op) {
				case "<":
					return diff < 0;
				case "<=":
					return diff <= 0;
				case "=":
					return diff === 0;
				case ">=":
					return diff >= 0;
				case ">":
					return diff > 0;
			}
		}
	}
}

function matchesLinked(task: TaskWithList, linked: string, context: QueryContext): boolean {
	const paths = taskNotePaths(task);
	const keyword = linked.toLowerCase();
	if (keyword === "any") return paths.length > 0;
	if (keyword === "none") return paths.length === 0;
	if (linked === "this" && (context.noteTaskIds ?? []).includes(task.id)) return true;
	const wanted = normaliseNotePath(linked === "this" ? context.notePath : linked);
	return paths.some((path) => normaliseNotePath(path) === wanted);
}
