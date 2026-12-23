import { normaliseNotePath, taskNotePaths } from "./note-reference";
import type { TaskWithList, TodoTaskList } from "../types/microsoft-todo";

/**
 * A note records the To Do tasks made from it in a `mstodo` property:
 *
 *   ---
 *   mstodo:
 *     - AAMkAGI2...
 *   ---
 *
 * Together with the link each task carries back to the note, that makes the
 * connection two-way. Everything here is pure so it can be tested.
 */
export const NOTE_TASKS_KEY = "mstodo";

/** Task IDs in a note's frontmatter. Accepts a single string or a list; ignores anything else. */
export function readTaskIds(value: unknown): string[] {
	const raw = Array.isArray(value) ? value : [value];
	const ids = raw.filter((item): item is string => typeof item === "string").map((item) => item.trim());
	return [...new Set(ids.filter(Boolean))];
}

/** Adds `taskId` to a frontmatter object (as given by `processFrontMatter`), keeping what's there. */
export function addTaskId(frontmatter: Record<string, unknown>, taskId: string): void {
	const ids = readTaskIds(frontmatter[NOTE_TASKS_KEY]);
	if (!ids.includes(taskId)) ids.push(taskId);
	frontmatter[NOTE_TASKS_KEY] = ids;
}

/**
 * The To Do tasks connected to a note: those whose ID the note records, and those
 * carrying a link back to it. Either side is enough, and each task appears once.
 */
export function tasksForNote(allTasks: TaskWithList[], notePath: string, recordedIds: string[]): TaskWithList[] {
	const wanted = normaliseNotePath(notePath);
	return allTasks.filter(
		(task) =>
			task.source === "todo" &&
			(recordedIds.includes(task.id) || taskNotePaths(task).some((path) => normaliseNotePath(path) === wanted))
	);
}

/** Whether any recorded ID is a real task the plugin has loaded, rather than stray text. */
export function hasLoadedTask(allTasks: TaskWithList[], recordedIds: string[]): boolean {
	return allTasks.some((task) => recordedIds.includes(task.id));
}

const isOpenTodoTask = (task: TaskWithList): boolean => task.source === "todo" && task.status !== "completed";

/** Lists offered when linking a task to a note, with their open task counts. Flagged email isn't a place to link from. */
export function linkableLists(lists: TodoTaskList[], allTasks: TaskWithList[]): Array<{ list: TodoTaskList; openCount: number }> {
	return lists
		.filter((list) => list.wellknownListName !== "flaggedEmails")
		.map((list) => ({ list, openCount: allTasks.filter((task) => task.listId === list.id && isOpenTodoTask(task)).length }));
}

/** A list's open tasks that the note doesn't already record. */
export function linkableTasks(allTasks: TaskWithList[], listId: string, recordedIds: string[]): TaskWithList[] {
	return allTasks.filter((task) => task.listId === listId && isOpenTodoTask(task) && !recordedIds.includes(task.id));
}

/** How a recorded task ID reads on the `mstodo` property: "List › Title", or null if the task isn't loaded. */
export function linkedTaskLabel(allTasks: TaskWithList[], taskId: string): string | null {
	const task = allTasks.find((candidate) => candidate.id === taskId);
	return task ? `${task.listName} › ${task.title}` : null;
}
