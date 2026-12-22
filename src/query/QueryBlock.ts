import { MarkdownRenderChild, Notice } from "obsidian";
import type { TaskService, TodoState } from "../services/TaskService";
import type { TaskWithList } from "../types/microsoft-todo";
import { describeError } from "../errors";
import { formatDueDate, fromGraphDate, isOverdue } from "../util/date";
import { getTodoTaskUrl } from "../util/task-links";
import { runQuery, type ParsedQuery } from "./query";

/**
 * Renders one `mstodo` code block. It lives as long as the block is on screen,
 * and re-renders whenever the task service's state changes (a refresh, or a
 * task being ticked in the To Do view or in another block).
 */
export class QueryBlock extends MarkdownRenderChild {
	/**
	 * Tasks ticked from this block. They stay on screen (struck through) until the
	 * block is re-created, so the list doesn't jump while you work through it.
	 */
	private readonly touched = new Set<string>();
	private frame: number | null = null;

	constructor(
		containerEl: HTMLElement,
		private readonly service: TaskService,
		private readonly parsed: ParsedQuery,
		private readonly notePath: string,
		private readonly getNoteTaskIds: () => string[] = () => []
	) {
		super(containerEl);
	}

	onload(): void {
		this.containerEl.addClass("mstd-query");

		const unsubscribe = this.service.subscribe(() => this.scheduleRender());
		this.register(unsubscribe);
		this.register(() => {
			if (this.frame !== null) cancelAnimationFrame(this.frame);
		});

		this.render();
		// No-ops when the cache is fresh; otherwise loads in the background.
		void this.service.refresh({ background: true });
	}

	/** A refresh can notify many times in a row - draw once per frame. */
	private scheduleRender(): void {
		if (this.frame !== null) return;
		this.frame = requestAnimationFrame(() => {
			this.frame = null;
			this.render();
		});
	}

	private render(): void {
		const el = this.containerEl;
		el.empty();

		const { spec, errors } = this.parsed;
		if (errors.length > 0) {
			const box = el.createDiv({ cls: "mstd-q-error" });
			box.createEl("strong", { text: "mstodo block has problems" });
			const list = box.createEl("ul");
			for (const error of errors) list.createEl("li", { text: error });
			return;
		}

		if (spec.title) el.createDiv({ cls: "mstd-q-title", text: spec.title });

		const state = this.service.getState();
		if (!state.configured || !state.signedIn) {
			el.createDiv({ cls: "mstd-q-empty", text: "Sign in to Microsoft To Do to see tasks here." });
			return;
		}
		if (state.allTasks.length === 0) {
			el.createDiv({
				cls: "mstd-q-empty",
				text: state.status === "idle" && state.lastSyncAt !== null ? "No tasks found." : "Loading tasks…",
			});
			return;
		}

		// Completed tasks are only fetched when something asks for them.
		if (spec.status !== "open" && !state.completedLoaded && !state.completedLoading) {
			void this.service.loadCompleted();
		}

		const rows = this.collectRows(state);
		if (rows.length === 0) {
			el.createDiv({ cls: "mstd-q-empty", text: "No matching tasks." });
			return;
		}

		const ul = el.createEl("ul", { cls: "mstd-q-list" });
		for (const task of rows) this.renderRow(ul, task, state);
		el.createDiv({ cls: "mstd-q-count", text: `${rows.length} ${rows.length === 1 ? "task" : "tasks"}` });
	}

	/** The query's matches, plus anything ticked here that no longer matches. */
	private collectRows(state: TodoState): TaskWithList[] {
		const rows = runQuery(state.allTasks, this.parsed.spec, { notePath: this.notePath, noteTaskIds: this.getNoteTaskIds() });
		if (this.touched.size === 0) return rows;

		const shown = new Set(rows.map((task) => task.id));
		for (const task of state.allTasks) {
			if (this.touched.has(task.id) && !shown.has(task.id)) rows.push(task);
		}
		return rows;
	}

	private renderRow(ul: HTMLElement, task: TaskWithList, state: TodoState): void {
		const done = task.status === "completed";
		const busy = state.busyTaskIds.includes(task.id);

		const li = ul.createEl("li", { cls: "mstd-q-row" });
		li.toggleClass("is-done", done);

		const check = li.createEl("input", { type: "checkbox", cls: "mstd-q-check" });
		check.checked = done;
		check.disabled = busy;
		check.setAttr("aria-label", done ? "Mark as not done" : "Mark as done");
		check.addEventListener("change", () => void this.toggle(task, check));

		const body = li.createDiv({ cls: "mstd-q-body" });
		body.createEl("a", {
			cls: "mstd-q-task-title",
			text: task.title,
			href: getTodoTaskUrl(task.id),
			attr: { target: "_blank", rel: "noopener", "aria-label": "Open in Microsoft To Do" },
		});

		const meta = body.createDiv({ cls: "mstd-q-meta" });
		const due = fromGraphDate(task.dueDateTime);
		if (due) {
			const label = meta.createSpan({ cls: "mstd-q-due", text: formatDueDate(due) });
			if (!done && isOverdue(due)) label.addClass("is-overdue");
		}
		if (task.importance === "high") meta.createSpan({ cls: "mstd-q-important", text: "★" });
		meta.createSpan({ cls: "mstd-q-list-name", text: task.listName });
		for (const tag of task.categories ?? []) meta.createSpan({ cls: "mstd-q-tag", text: tag });
	}

	private async toggle(task: TaskWithList, check: HTMLInputElement): Promise<void> {
		const wanted = check.checked;
		this.touched.add(task.id);
		check.disabled = true;
		try {
			await this.service.setCompleted(task, wanted);
		} catch (error) {
			check.checked = !wanted;
			new Notice(`Could not update the task: ${describeError(error)}`);
		} finally {
			this.scheduleRender();
		}
	}
}
