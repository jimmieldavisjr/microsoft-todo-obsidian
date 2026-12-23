import { Notice } from "obsidian";

export const TODO_WEB_URL = "https://to-do.office.com";

/**
 * Microsoft Graph does not expose a webUrl for todoTask resources. This is the
 * route currently used by the Microsoft To Do web client, but it is not an
 * officially supported Graph contract and could change.
 */
export function getTodoTaskUrl(taskId: string): string {
	return `${TODO_WEB_URL}/tasks/${encodeURIComponent(taskId)}/details`;
}

/** Preserves selected Markdown while making it safe to use as link text. */
export function createTodoTaskMarkdownLink(label: string, taskId: string): string {
	const escapedLabel = label
		.replace(/\\/g, "\\\\")
		.replace(/\[/g, "\\[")
		.replace(/\]/g, "\\]");
	return `[${escapedLabel}](${getTodoTaskUrl(taskId)})`;
}

/** Shows a success message with a link to the task just returned by Graph. */
export function showTaskCreatedNotice(message: string, taskId: string): void {
	const fragment = createFragment((frag) => {
		frag.appendText(`${message} `);
		frag.createEl("a", {
			text: "Open task",
			href: getTodoTaskUrl(taskId),
			attr: { target: "_blank", rel: "noopener" },
		});
	});

	new Notice(fragment);
}

/**
 * Replaces the first non-blank line's `title` text inside `selectedText` with a
 * Markdown link to the task, keeping any bullet or checkbox prefix and suffix.
 * `title` is the text as it appears in the note - which can differ from the
 * task's own title when the user edited it before creating the task.
 * Returns `null` when `title` can't be found on that line.
 */
export function linkTitleInSelection(selectedText: string, title: string, taskId: string): string | null {
	const lines = selectedText.split("\n");
	const index = lines.findIndex((line) => line.trim().length > 0);
	if (index === -1) return null;

	const line = lines[index];
	const start = line.lastIndexOf(title);
	if (start === -1) return null;

	lines[index] = line.slice(0, start) + createTodoTaskMarkdownLink(title, taskId) + line.slice(start + title.length);
	return lines.join("\n");
}
