import { AbstractInputSuggest, type App, type TFile } from "obsidian";
import type { TaskService } from "../services/TaskService";
import type { LinkSuggestion } from "../util/link-suggest";
import { renderLinkSuggestion, suggestionsFor } from "./TaskIdSuggest";

/**
 * The same autocomplete on the `mstodo` value box of Obsidian's Properties
 * panel (Live Preview), where editor autocomplete never runs. A chosen task is
 * written to the frontmatter by `onPick` rather than typed into the box, so the
 * panel re-renders with the real ID.
 */
export class PropertyTaskSuggest extends AbstractInputSuggest<LinkSuggestion> {
	constructor(
		app: App,
		private readonly inputEl: HTMLInputElement | HTMLDivElement,
		private readonly taskService: TaskService,
		private readonly getFile: () => TFile | null,
		private readonly onPick: (file: TFile, taskId: string) => void
	) {
		super(app, inputEl);
	}

	protected getSuggestions(query: string): LinkSuggestion[] {
		return suggestionsFor(this.app, this.taskService, this.getFile(), query);
	}

	renderSuggestion(suggestion: LinkSuggestion, el: HTMLElement): void {
		renderLinkSuggestion(suggestion, el);
	}

	selectSuggestion(suggestion: LinkSuggestion, _evt: MouseEvent | KeyboardEvent): void {
		if (suggestion.kind === "info") return;
		if (suggestion.kind === "list") {
			this.setValue(`${suggestion.list.displayName}; `);
			placeCaretAtEnd(this.inputEl);
			// Show the list's tasks straight away, as if the user had typed.
			this.inputEl.dispatchEvent(new Event("input", { bubbles: true }));
			return;
		}
		const file = this.getFile();
		this.setValue("");
		this.close();
		if (file) this.onPick(file, suggestion.task.id);
	}
}

function placeCaretAtEnd(el: HTMLInputElement | HTMLDivElement): void {
	el.focus();
	if (el instanceof HTMLInputElement) {
		el.setSelectionRange(el.value.length, el.value.length);
		return;
	}
	const selection = el.ownerDocument.getSelection();
	if (!selection) return;
	const range = el.ownerDocument.createRange();
	range.selectNodeContents(el);
	range.collapse(false);
	selection.removeAllRanges();
	selection.addRange(range);
}
