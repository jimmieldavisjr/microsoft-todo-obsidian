import {
	EditorSuggest,
	type App,
	type Editor,
	type EditorPosition,
	type EditorSuggestContext,
	type EditorSuggestTriggerInfo,
	type TFile,
} from "obsidian";
import type { TaskService } from "../services/TaskService";
import { findLinkQuery, linkSuggestions, type LinkSuggestion } from "../util/link-suggest";
import { NOTE_TASKS_KEY, readTaskIds } from "../util/note-tasks";

/** Suggestions for the note's `mstodo` text, loading lists and tasks on first use. */
export function suggestionsFor(app: App, taskService: TaskService, file: TFile | null, query: string): LinkSuggestion[] {
	const state = taskService.getState();
	const loaded = state.lastSyncAt !== null;
	if (state.signedIn && !loaded) taskService.ensureLoaded();
	const recorded = file ? readTaskIds(app.metadataCache.getFileCache(file)?.frontmatter?.[NOTE_TASKS_KEY]) : [];
	return linkSuggestions({ signedIn: state.signedIn, loaded, lists: state.lists, allTasks: state.allTasks }, query, recorded);
}

/** One suggestion row, the same in the editor and in the Properties panel. */
export function renderLinkSuggestion(suggestion: LinkSuggestion, el: HTMLElement): void {
	if (suggestion.kind === "info") {
		el.createDiv({ cls: "mstd-suggest-note", text: suggestion.text });
	} else if (suggestion.kind === "list") {
		el.createDiv({ text: suggestion.list.displayName });
		el.createEl("small", { cls: "mstd-suggest-note", text: `${suggestion.openCount} open` });
	} else {
		el.createDiv({ text: suggestion.task.title });
		el.createEl("small", { cls: "mstd-suggest-note", text: suggestion.task.listName });
	}
}

/**
 * Autocomplete for typing the `mstodo` property as text (Source mode, or
 * Properties shown as source): `mstodo: groc` suggests lists; choosing one
 * writes `🛒Grocery; ` and suggests its open tasks; choosing a task replaces
 * the text with its ID.
 */
export class TaskIdSuggest extends EditorSuggest<LinkSuggestion> {
	constructor(
		app: App,
		private readonly taskService: TaskService
	) {
		super(app);
	}

	onTrigger(cursor: EditorPosition, editor: Editor, _file: TFile | null): EditorSuggestTriggerInfo | null {
		const lines: string[] = [];
		// Only the frontmatter matters; stop at its closing fence.
		for (let index = 0; index < editor.lineCount(); index++) {
			lines.push(editor.getLine(index));
			if (index > 0 && lines[index].trim() === "---") break;
		}
		const found = findLinkQuery(lines, cursor.line, cursor.ch);
		if (!found) return null;
		return { start: { line: cursor.line, ch: found.start }, end: cursor, query: found.query };
	}

	getSuggestions(context: EditorSuggestContext): LinkSuggestion[] {
		return suggestionsFor(this.app, this.taskService, context.file, context.query);
	}

	renderSuggestion(suggestion: LinkSuggestion, el: HTMLElement): void {
		renderLinkSuggestion(suggestion, el);
	}

	selectSuggestion(suggestion: LinkSuggestion, _evt: MouseEvent | KeyboardEvent): void {
		const context = this.context;
		if (!context || suggestion.kind === "info") return;
		const text = suggestion.kind === "list" ? `${suggestion.list.displayName}; ` : suggestion.task.id;
		context.editor.replaceRange(text, context.start, context.end);
		context.editor.setCursor({ line: context.start.line, ch: context.start.ch + text.length });
		if (suggestion.kind === "task") this.close();
	}
}
