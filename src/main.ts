import {
	Editor,
	MarkdownFileInfo,
	MarkdownView,
	Notice,
	Plugin,
	TFile,
	WorkspaceLeaf,
	setIcon,
} from "obsidian";

import { MicrosoftAuth, type StoredAuthSession } from "./auth/MicrosoftAuth";
import { DeviceCodeModal } from "./auth/DeviceCodeModal";
import { GraphClient } from "./graph/GraphClient";
import { TodoApi } from "./graph/TodoApi";
import { PlannerApi } from "./graph/PlannerApi";
import { TaskService } from "./services/TaskService";
import {
	BUNDLED_CLIENT_ID,
	DEFAULT_SETTINGS,
	MicrosoftTodoSettingTab,
	SUPERSEDED_CLIENT_IDS,
	type MicrosoftTodoSettings,
} from "./settings/MicrosoftTodoSettings";
import {
	MICROSOFT_TODO_ICON,
	MicrosoftTodoView,
	VIEW_TYPES,
} from "./views/MicrosoftTodoView";
import type { ViewPlacement } from "./components/PluginContext";
import { AddTaskModal, type AddTaskValues } from "./views/AddTaskModal";
import { describeError, toAppError } from "./errors";
import { createTodoTaskMarkdownLink, linkTitleInSelection, showTaskCreatedNotice } from "./util/task-links";
import { NOTE_TASKS_KEY, addTaskId, hasLoadedTask, linkableLists, linkableTasks, linkedTaskLabel, readTaskIds, tasksForNote } from "./util/note-tasks";
import { ListPickerModal } from "./views/ListPickerModal";
import { TaskIdSuggest } from "./views/TaskIdSuggest";
import { PropertyTaskSuggest } from "./views/PropertyTaskSuggest";
import { TaskPickerModal, type PickableTask } from "./views/TaskPickerModal";
import { buildNoteLinkedResource, buildNoteReference, linkedNotePath } from "./util/note-reference";
import { QueryBlock } from "./query/QueryBlock";
import { parseQuery } from "./query/query";
import type { ListAppearance } from "./util/appearance";
import type { CreateTaskInput, ListSelection, TaskWithList } from "./types/microsoft-todo";

/** Microsoft Graph rejects titles longer than this. */
const MAX_TITLE_LENGTH = 255;

/**
 * The settings the view renders from. Kept as its own snapshot so React can
 * subscribe to appearance changes without re-rendering on every settings save.
 */
export interface ViewPreferences {
	density: MicrosoftTodoSettings["density"];
	sortField: MicrosoftTodoSettings["sortField"];
	sortDirection: MicrosoftTodoSettings["sortDirection"];
	listAppearance: Record<string, ListAppearance>;
}

/** A request to show one task in the To Do view; the first panel to handle it consumes it. */
export interface RevealRequest {
	taskId: string;
	/** Which view should show it: only the panel in this placement handles the request. */
	placement: ViewPlacement;
	id: number;
	/** `Date.now()` when asked, so a request nobody handled can't fire much later. */
	at: number;
}

/** Obsidian exposes its settings window without typing it in the public API. */
interface SettingsCapableApp {
	setting?: {
		open(): void;
		openTabById(id: string): void;
	};
}

export default class MicrosoftTodoPlugin extends Plugin {
	settings!: MicrosoftTodoSettings;
	auth!: MicrosoftAuth;
	taskService!: TaskService;

	private graph!: GraphClient;
	private api!: TodoApi;
	private autoRefreshHandle: number | null = null;
	/** The editor "Add to note" writes into - the To Do view itself is never one. */
	private lastMarkdownLeaf: WorkspaceLeaf | null = null;

	private preferences!: ViewPreferences;
	private readonly preferenceListeners = new Set<() => void>();

	async onload(): Promise<void> {
		await this.loadSettings();
		this.buildServices();

		// Two view types, so the main window and the side panel can both be open.
		for (const placement of ["main", "sidebar"] as const) {
			this.registerView(
				VIEW_TYPES[placement],
				(leaf: WorkspaceLeaf) => new MicrosoftTodoView(leaf, this, placement)
			);
		}

		this.addRibbonIcon(MICROSOFT_TODO_ICON, "Microsoft To Do", () => {
			void this.activateView();
		});

		this.registerCommands();
		this.registerEvent(
			this.app.workspace.on("editor-menu", (menu, editor, info) => {
				const file = info.file ?? null;
				const selection = editor.getSelection();

				if (selection.trim()) {
					menu.addItem((item) =>
						item
							.setTitle("Add selected text as task")
							.setIcon(MICROSOFT_TODO_ICON)
							.onClick(() => void this.addSelectionAsTask(selection, editor, file))
					);
				}
				if (file) {
					menu.addItem((item) =>
						item
							.setTitle("Add current note as task")
							.setIcon(MICROSOFT_TODO_ICON)
							.onClick(() => void this.addNoteAsTask(file))
					);
					menu.addItem((item) =>
						item
							.setTitle("Link a To Do task to this note")
							.setIcon("link")
							.onClick(() => this.linkTaskToNote(file))
					);

					const { recorded, tasks } = this.getNoteTasks(file);
					if (recorded.length > 0 || tasks.length > 0) {
						menu.addItem((item) =>
							item
								.setTitle("Open linked task in Microsoft To Do")
								.setIcon("external-link")
								.onClick(() => this.openLinkedTask(file))
						);
					}
				}
			})
		);
		this.registerEvent(
			// The tab's "more options" menu and the file explorer: unlike the editor
			// menu, these also work in Reading view.
			this.app.workspace.on("file-menu", (menu, file) => {
				if (!(file instanceof TFile) || file.extension !== "md") return;
				menu.addItem((item) =>
					item
						.setTitle("Link a To Do task to this note")
						.setIcon("link")
						.onClick(() => this.linkTaskToNote(file))
				);
				const { recorded, tasks } = this.getNoteTasks(file);
				if (recorded.length === 0 && tasks.length === 0) return;
				menu.addItem((item) =>
					item
						.setTitle("Open linked task in Microsoft To Do")
						.setIcon("external-link")
						.onClick(() => this.openLinkedTask(file))
				);
			})
		);
		this.watchTaskProperty();
		this.registerEditorSuggest(new TaskIdSuggest(this.app, this.taskService));
		this.registerMarkdownCodeBlockProcessor("mstodo", (source, el, ctx) => {
			ctx.addChild(
				new QueryBlock(el, this.taskService, parseQuery(source), ctx.sourcePath, () =>
					readTaskIds(this.app.metadataCache.getCache(ctx.sourcePath)?.frontmatter?.[NOTE_TASKS_KEY])
				)
			);
		});
		this.addSettingTab(new MicrosoftTodoSettingTab(this.app, this));

		this.registerEvent(
			this.app.workspace.on("active-leaf-change", (leaf) => {
				if (leaf?.view instanceof MarkdownView) this.lastMarkdownLeaf = leaf;
			})
		);

		this.app.workspace.onLayoutReady(() => {
			if (this.settings.openOnStartup) void this.activateView({ focus: false });
			this.restartAutoRefresh();
		});
	}

	onunload(): void {
		this.stopAutoRefresh();
		this.taskService?.dispose();
	}

	private buildServices(): void {
		this.auth = new MicrosoftAuth(
			() => ({ clientId: this.settings.clientId, tenantId: this.settings.tenantId }),
			{
				load: () => this.settings.auth,
				save: async (session: StoredAuthSession | null) => {
					this.settings.auth = session;
					await this.saveSettings();
				},
			}
		);
		this.auth.load();

		this.graph = new GraphClient(this.auth);
		this.api = new TodoApi(this.graph);

		this.taskService = new TaskService(
			this.auth,
			this.api,
			new PlannerApi(this.graph),
			() => this.settings,
			(selection: ListSelection) => {
				this.settings.lastSelection = selection;
				void this.saveSettings();
			}
		);
		this.taskService.start();
	}

	/* ---------------------------------------------------------------------- */
	/* Settings                                                               */
	/* ---------------------------------------------------------------------- */

	async loadSettings(): Promise<void> {
		// loadData is typed `any`; narrow it before merging so the spread can't
		// quietly widen the settings type.
		const saved = ((await this.loadData()) ?? {}) as Partial<MicrosoftTodoSettings>;
		this.settings = Object.assign({}, DEFAULT_SETTINGS, saved);
		// Nested objects would otherwise be shared with DEFAULT_SETTINGS.
		this.settings.listAppearance = { ...(saved.listAppearance ?? {}) };
		this.preferences = this.readPreferences();

		// A saved value always beats the default, so two cases need rescuing:
		// installs from before the plugin shipped a registration (empty), and
		// installs pinned to a registration we used to ship. Neither was a choice
		// the user made, and leaving either alone strands them on a dead app.
		const savedClientId = this.settings.clientId.trim();
		if (!savedClientId || SUPERSEDED_CLIENT_IDS.includes(savedClientId)) {
			this.settings.clientId = BUNDLED_CLIENT_ID;
		}
	}

	async saveSettings(): Promise<void> {
		await this.saveData(this.settings);
	}

	/* ---------------------------------------------------------------------- */
	/* View preferences                                                       */
	/* ---------------------------------------------------------------------- */

	private readPreferences(): ViewPreferences {
		const { density, sortField, sortDirection, listAppearance } = this.settings;
		return { density, sortField, sortDirection, listAppearance };
	}

	subscribePreferences = (listener: () => void): (() => void) => {
		this.preferenceListeners.add(listener);
		return () => this.preferenceListeners.delete(listener);
	};

	getPreferences = (): ViewPreferences => this.preferences;

	/* ---------------------------------------------------------------------- */
	/* Showing a task in the view                                              */
	/* ---------------------------------------------------------------------- */

	private revealRequest: RevealRequest | null = null;
	private revealCounter = 0;
	private readonly revealListeners = new Set<() => void>();

	subscribeReveal = (listener: () => void): (() => void) => {
		this.revealListeners.add(listener);
		return () => this.revealListeners.delete(listener);
	};

	getRevealRequest = (): RevealRequest | null => this.revealRequest;

	/** Called by the panel that handled a request, so a later mount doesn't repeat it. */
	consumeReveal(requestId: number): void {
		if (this.revealRequest?.id !== requestId) return;
		this.revealRequest = null;
		for (const listener of this.revealListeners) listener();
	}

	/**
	 * Opens the To Do view and shows one task in it: its list selected and its
	 * details open. The request waits in the plugin, so it works whether the view
	 * was already open, is just being created, or is still on the sign-in card.
	 *
	 * An open view is reused (the default placement first, then the other), and the
	 * request is addressed to that one placement so two open views don't both show it.
	 */
	async revealTask(taskId: string): Promise<void> {
		const isOpen = (placement: ViewPlacement): boolean =>
			this.app.workspace.getLeavesOfType(VIEW_TYPES[placement]).length > 0;
		const preferred = this.defaultPlacement;
		const other: ViewPlacement = preferred === "main" ? "sidebar" : "main";
		const placement = isOpen(preferred) ? preferred : isOpen(other) ? other : preferred;

		await this.activateView({ placement });
		this.revealRequest = { taskId, placement, id: ++this.revealCounter, at: Date.now() };
		for (const listener of this.revealListeners) listener();
	}

	/** Call after changing any appearance setting so open views re-render. */
	notifyAppearanceChanged(): void {
		this.preferences = this.readPreferences();
		for (const listener of this.preferenceListeners) listener();
	}

	async updatePreferences(changes: Partial<ViewPreferences>): Promise<void> {
		Object.assign(this.settings, changes);
		this.notifyAppearanceChanged();
		await this.saveSettings();
	}

	async setListAppearance(listId: string, appearance: ListAppearance | null): Promise<void> {
		const next = { ...this.settings.listAppearance };
		if (appearance) next[listId] = appearance;
		else delete next[listId];
		await this.updatePreferences({ listAppearance: next });
	}

	/** The stored tokens belong to one app registration; a config change voids them. */
	async handleAuthConfigChanged(): Promise<void> {
		await this.auth.invalidate();
		this.auth.load();
		this.taskService.notifySettingsChanged();
	}

	openSettings(): void {
		const setting = (this.app as unknown as SettingsCapableApp).setting;
		setting?.open();
		setting?.openTabById(this.manifest.id);
	}

	/* ---------------------------------------------------------------------- */
	/* Authentication                                                         */
	/* ---------------------------------------------------------------------- */

	/** Runs the device code flow. Reports its own errors; returns success. */
	async signIn(): Promise<boolean> {
		if (!this.auth.isConfigured) {
			new Notice("Add your Azure application (client) ID in the Microsoft To Do settings first.");
			this.openSettings();
			return false;
		}

		const controller = new AbortController();
		const modal = new DeviceCodeModal(this.app, () => controller.abort());
		modal.open();

		try {
			const account = await this.auth.signIn((prompt) => modal.showPrompt(prompt), controller.signal);
			modal.showSuccess(account);
			new Notice(`Connected to Microsoft To Do as ${account.name}.`);
			await this.taskService.refresh({ force: true });
			return true;
		} catch (error) {
			modal.dismiss();
			const appError = toAppError(error);
			// The user closing the dialog is not something to report back to them.
			if (appError.kind !== "cancelled") new Notice(describeError(appError));
			return false;
		}
	}

	async signOut(): Promise<void> {
		await this.auth.signOut();
		new Notice("Disconnected from Microsoft To Do.");
	}

	/* ---------------------------------------------------------------------- */
	/* View                                                                   */
	/* ---------------------------------------------------------------------- */

	/** Where the ribbon icon and the plain "Open" command go. */
	get defaultPlacement(): ViewPlacement {
		return this.settings.openLocation === "sidebar" ? "sidebar" : "main";
	}

	/**
	 * Opens the view in the main window or the side panel if it isn't already
	 * there, reveals it, and optionally switches selection.
	 */
	async activateView(
		options: { placement?: ViewPlacement; selection?: ListSelection; focus?: boolean } = {}
	): Promise<void> {
		const { workspace } = this.app;
		const placement = options.placement ?? this.defaultPlacement;
		const type = VIEW_TYPES[placement];

		let leaf: WorkspaceLeaf | null = workspace.getLeavesOfType(type)[0] ?? null;

		if (!leaf) {
			leaf = placement === "sidebar" ? workspace.getRightLeaf(false) : workspace.getLeaf("tab");
			if (!leaf) {
				new Notice("Could not open Microsoft To Do.");
				return;
			}
			await leaf.setViewState({ type, active: options.focus !== false });
		}

		// revealLeaf returns a promise as of Obsidian 1.7.2, which is why
		// minAppVersion sits there rather than lower.
		if (options.focus !== false) await workspace.revealLeaf(leaf);
		if (options.selection) await this.taskService.select(options.selection);
	}

	/* ---------------------------------------------------------------------- */
	/* Commands                                                               */
	/* ---------------------------------------------------------------------- */

	private registerCommands(): void {
		// Obsidian prefixes each name with the plugin name, producing
		// "Microsoft To Do: Open" and friends in the Command Palette.
		this.addCommand({
			id: "open",
			name: "Open",
			callback: () => void this.activateView(),
		});

		this.addCommand({
			id: "open-main",
			name: "Open in main window",
			callback: () => void this.activateView({ placement: "main" }),
		});

		this.addCommand({
			id: "open-sidebar",
			name: "Open in side panel",
			callback: () => void this.activateView({ placement: "sidebar" }),
		});

		// The id predates the rename to "Today"; keeping it preserves hotkeys.
		this.addCommand({
			id: "open-my-day",
			name: "Open Today",
			callback: () => void this.activateView({ selection: { kind: "smart", id: "myDay" } }),
		});

		this.addCommand({
			id: "open-my-tasks",
			name: "Open My Tasks",
			callback: () => void this.activateView({ selection: { kind: "smart", id: "all" } }),
		});

		this.addCommand({
			id: "add-task",
			name: "Add task",
			callback: () => void this.openAddTaskModal(),
		});

		this.addCommand({
			id: "add-selected-text",
			name: "Add selected text as task",
			editorCheckCallback: (checking: boolean, editor: Editor, ctx: MarkdownView | MarkdownFileInfo) => {
				const selection = editor.getSelection();
				if (!selection.trim()) return false;
				if (!checking) void this.addSelectionAsTask(selection, editor, ctx.file ?? null);
				return true;
			},
		});

		this.addCommand({
			id: "add-current-note",
			name: "Add current note as task",
			checkCallback: (checking: boolean) => {
				const file = this.app.workspace.getActiveFile();
				if (!file) return false;
				if (!checking) void this.addNoteAsTask(file);
				return true;
			},
		});

		this.addCommand({
			id: "link-task-to-note",
			name: "Link a To Do task to this note",
			checkCallback: (checking: boolean) => {
				const file = this.app.workspace.getActiveFile();
				if (!file || file.extension !== "md") return false;
				if (!checking) this.linkTaskToNote(file);
				return true;
			},
		});

		this.addCommand({
			id: "open-linked-task",
			name: "Open linked task in Microsoft To Do",
			checkCallback: (checking: boolean) => {
				const file = this.app.workspace.getActiveFile();
				if (!file) return false;
				if (!checking) this.openLinkedTask(file);
				return true;
			},
		});

		this.addCommand({
			id: "refresh",
			name: "Refresh",
			callback: () => void this.refreshFromCommand(),
		});

		this.addCommand({
			id: "connect-account",
			name: "Sign in to Microsoft",
			checkCallback: (checking: boolean) => {
				if (this.auth.isSignedIn) return false;
				if (!checking) void this.signIn();
				return true;
			},
		});

		this.addCommand({
			id: "disconnect-account",
			name: "Sign out",
			checkCallback: (checking: boolean) => {
				if (!this.auth.isSignedIn) return false;
				if (!checking) void this.signOut();
				return true;
			},
		});
	}

	private async refreshFromCommand(): Promise<void> {
		if (!(await this.ensureReady())) return;
		await this.taskService.refresh({ force: true, background: true });

		const error = this.taskService.getState().error;
		new Notice(error ? describeError(error) : "Microsoft To Do refreshed.");
	}

	private async openAddTaskModal(): Promise<void> {
		if (!(await this.ensureReady())) return;
		new AddTaskModal(this.app, this.taskService).open();
	}

	/* ---------------------------------------------------------------------- */
	/* Obsidian -> To Do                                                      */
	/* ---------------------------------------------------------------------- */

	/**
	 * Adds an "Open in To Do" button to the `mstodo` row of the Properties panel.
	 * Obsidian has no API for decorating a property, so this watches for the row
	 * appearing (Reading view, Live Preview, or after a re-render) and adds the
	 * button once per row.
	 */
	private watchTaskProperty(): void {
		let frame: number | null = null;
		const scan = (): void => {
			frame = null;
			const rows = document.querySelectorAll<HTMLElement>(`.metadata-property[data-property-key="${NOTE_TASKS_KEY}"]`);
			// Labels and the button need tasks, which otherwise load only with the To Do view.
			if (rows.length > 0) this.taskService.ensureLoaded();
			rows.forEach((row) => {
				// Label first: the button only shows for pills that name a real task.
				this.labelTaskPills(row);
				this.addPropertyButton(row);
				this.attachPropertySuggest(row);
			});
		};
		const schedule = (): void => {
			if (frame === null) frame = requestAnimationFrame(scan);
		};

		const observer = new MutationObserver(schedule);
		this.app.workspace.onLayoutReady(() => {
			observer.observe(document.body, { childList: true, subtree: true });
			schedule();
		});
		// Tasks load after the note renders; re-check the button and relabel the pills once they arrive.
		this.register(this.taskService.subscribe(schedule));
		this.register(() => {
			observer.disconnect();
			if (frame !== null) cancelAnimationFrame(frame);
		});
	}

	/**
	 * Display only: each pill shows "List › Title" instead of the task ID, which
	 * stays in the frontmatter and in the pill's tooltip. A pill whose text is no
	 * longer our label (Obsidian re-rendered it) is read as an ID again.
	 */
	private labelTaskPills(row: HTMLElement): void {
		const allTasks = this.taskService.getState().allTasks;
		row.querySelectorAll<HTMLElement>(".multi-select-pill-content").forEach((pill) => {
			const text = pill.textContent?.trim() ?? "";
			if (!text || text === pill.dataset.mstdLabel) return;

			const label = linkedTaskLabel(allTasks, text);
			pill.dataset.mstdLabel = label ?? "";
			pill.toggleClass("mstd-pill-labelled", label !== null);
			pill.setAttr("title", label ? `${label}\nTask ID: ${text}` : "Task not loaded (completed, deleted or still loading)");
			if (label) pill.setText(label);
		});
	}

	private addPropertyButton(row: HTMLElement): void {
		const holder = row.querySelector<HTMLElement>(".metadata-property-value");
		if (!holder) return;

		// Only when the property names a real task: empty or any other text has nothing to open.
		const file = this.noteContaining(row);
		const recorded = file ? readTaskIds(this.app.metadataCache.getFileCache(file)?.frontmatter?.[NOTE_TASKS_KEY]) : [];
		const hasTask = hasLoadedTask(this.taskService.getState().allTasks, recorded);
		const existing = holder.querySelector<HTMLElement>(".mstd-property-open");
		if (existing) {
			existing.toggle(hasTask);
			return;
		}
		if (!hasTask) return;

		const button = holder.createEl("button", {
			cls: "mstd-property-open",
			attr: { "aria-label": "Open linked task in Microsoft To Do" },
		});
		setIcon(button, MICROSOFT_TODO_ICON);
		button.createSpan({ text: "Open in To Do" });
		button.addEventListener("click", (event) => {
			event.preventDefault();
			event.stopPropagation();
			// Resolved at click time: the pane may have shown another note since.
			const file = this.noteContaining(button);
			if (file) this.openLinkedTask(file);
		});
	}

	/** The note whose view holds `el` (e.g. a Properties row). */
	private noteContaining(el: HTMLElement): TFile | null {
		const view = this.app.workspace
			.getLeavesOfType("markdown")
			.map((leaf) => leaf.view)
			.find((candidate): candidate is MarkdownView => candidate instanceof MarkdownView && candidate.containerEl.contains(el));
		return view?.file ?? null;
	}

	private readonly suggestedInputs = new WeakSet<HTMLElement>();

	/** Lists-then-tasks autocomplete on the row's value box, as in Source mode. */
	private attachPropertySuggest(row: HTMLElement): void {
		const input = row.querySelector<HTMLDivElement | HTMLInputElement>(
			".metadata-property-value .multi-select-input, .metadata-property-value .metadata-input-longtext"
		);
		if (!input || this.suggestedInputs.has(input)) return;
		this.suggestedInputs.add(input);

		new PropertyTaskSuggest(
			this.app,
			input,
			this.taskService,
			() => this.noteContaining(row),
			(file, taskId) => {
				const task = this.taskService.getState().allTasks.find((candidate) => candidate.id === taskId);
				void this.recordTaskInNote(file, taskId, true).then((saved) => {
					if (saved && task) new Notice(`Linked "${task.title}" to ${file.basename}.`);
				});
			}
		);
	}

	/** Task IDs the note records, and every loaded task connected to it either way round. */
	private getNoteTasks(file: TFile): { recorded: string[]; tasks: TaskWithList[] } {
		const recorded = readTaskIds(this.app.metadataCache.getFileCache(file)?.frontmatter?.[NOTE_TASKS_KEY]);
		return { recorded, tasks: tasksForNote(this.taskService.getState().allTasks, file.path, recorded) };
	}

	/** Opens the note's task in Microsoft To Do, asking which when there are several. */
	private openLinkedTask(file: TFile): void {
		const { recorded, tasks } = this.getNoteTasks(file);
		const candidates: PickableTask[] = tasks.map((task) => ({ id: task.id, title: task.title, listName: task.listName }));
		// An ID the note records for a task that isn't loaded (e.g. already completed) still opens.
		for (const id of recorded) {
			if (!candidates.some((task) => task.id === id)) candidates.push({ id, title: "Task not loaded" });
		}

		if (candidates.length === 0) {
			new Notice('No Microsoft To Do task is linked to this note yet. Use "Add current note as task" first.');
			return;
		}

		const open = (task: PickableTask): void => void this.revealTask(task.id);
		if (candidates.length === 1) open(candidates[0]);
		else new TaskPickerModal(this.app, candidates, open).open();
	}

	/**
	 * Links an existing task to the note: pick a list, then one of its open tasks,
	 * and its ID goes into the note's `mstodo` property. No ID is ever typed.
	 */
	private linkTaskToNote(file: TFile): void {
		const state = this.taskService.getState();
		if (!this.auth.isSignedIn) {
			new Notice("Connect your Microsoft account first (Microsoft To Do view or settings).");
			return;
		}
		if (state.lists.length === 0) {
			new Notice("Your To Do lists are still loading. Try again in a moment.");
			void this.taskService.refresh();
			return;
		}

		new ListPickerModal(this.app, linkableLists(state.lists, state.allTasks), ({ list }) => {
			const { recorded } = this.getNoteTasks(file);
			const tasks = linkableTasks(this.taskService.getState().allTasks, list.id, recorded);
			if (tasks.length === 0) {
				new Notice(`No open tasks in ${list.displayName} to link.`);
				return;
			}
			new TaskPickerModal(
				this.app,
				tasks.map((task) => ({ id: task.id, title: task.title })),
				(task) => {
					void this.recordTaskInNote(file, task.id, true).then((saved) => {
						if (saved) new Notice(`Linked "${task.title}" to ${file.basename}.`);
					});
				},
				`Link which task from ${list.displayName}?`
			).open();
		}).open();
	}

	/**
	 * Saves the task's ID in the note's frontmatter. Edits still in the editor are
	 * saved first, so rewriting the file can't lose them. `always` ignores the
	 * "Record task ID in the note" setting, for when linking is the whole point.
	 */
	private async recordTaskInNote(file: TFile, taskId: string, always = false): Promise<boolean> {
		if (!always && !this.settings.recordTaskIdInNote) return false;
		try {
			const view = this.app.workspace
				.getLeavesOfType("markdown")
				.map((leaf) => leaf.view)
				.find((candidate) => candidate instanceof MarkdownView && candidate.file?.path === file.path);
			if (view instanceof MarkdownView) await view.save();
			await this.app.fileManager.processFrontMatter(file, (frontmatter: Record<string, unknown>) =>
				addTaskId(frontmatter, taskId)
			);
			return true;
		} catch (error) {
			const what = always ? "The task" : "Task created, but its ID";
			new Notice(`${what} could not be saved in ${file.basename}: ${describeError(error)}`);
			return false;
		}
	}

	private async addSelectionAsTask(selection: string, editor: Editor, file: TFile | null): Promise<void> {
		const lines = selection.split("\n");
		const firstContentLine = lines.findIndex((line) => line.trim().length > 0);
		if (firstContentLine === -1) return;

		const title = toTaskTitle(lines[firstContentLine]);
		if (!title) {
			new Notice("The selection has no text to use as a task title.");
			return;
		}

		// Anything after the first line becomes the task's notes.
		const remainder = lines
			.slice(firstContentLine + 1)
			.join("\n")
			.trim();

		// The link written into the note keeps the text as it was, even if the task's
		// own title is edited in the dialog.
		const create = (values?: AddTaskValues): Promise<void> =>
			this.createTaskFromObsidian({
				title: values?.title ?? title,
				notes: values?.notes ?? remainder,
				file,
				preferredListId: this.settings.selectedTextListId,
				listId: values?.listId,
				dueDate: values?.dueDate,
				selectedText: { editor, value: selection, title: title.slice(0, MAX_TITLE_LENGTH) },
			});

		await this.confirmThenCreate(
			{ heading: "Add selected text as task", title, notes: remainder, preferredListId: this.settings.selectedTextListId },
			create
		);
	}

	private async addNoteAsTask(file: TFile): Promise<void> {
		const create = (values?: AddTaskValues): Promise<void> =>
			this.createTaskFromObsidian({
				title: values?.title ?? file.basename,
				notes: values?.notes ?? "",
				file,
				preferredListId: this.settings.currentNoteListId,
				listId: values?.listId,
				dueDate: values?.dueDate,
			});

		await this.confirmThenCreate(
			{ heading: "Add current note as task", title: file.basename, notes: "", preferredListId: this.settings.currentNoteListId },
			create
		);
	}

	/**
	 * Opens the editable dialog pre-filled with the defaults, or - with "Confirm
	 * before adding" off - creates the task straight away with those defaults.
	 */
	private async confirmThenCreate(
		defaults: { heading: string; title: string; notes: string; preferredListId: string },
		create: (values?: AddTaskValues) => Promise<void>
	): Promise<void> {
		if (!this.settings.confirmBeforeAdding) {
			await create();
			return;
		}
		if (!(await this.ensureReady())) return;

		new AddTaskModal(this.app, this.taskService, {
			heading: defaults.heading,
			title: defaults.title,
			notes: defaults.notes,
			listId: this.taskService.resolveTargetListId(defaults.preferredListId || undefined) ?? undefined,
			onSubmit: create,
		}).open();
	}

	private async createTaskFromObsidian(options: {
		title: string;
		notes: string;
		file: TFile | null;
		preferredListId: string;
		/** A list chosen in the dialog; beats `preferredListId`. */
		listId?: string;
		dueDate?: Date | null;
		selectedText?: { editor: Editor; value: string; title: string };
	}): Promise<void> {
		if (!(await this.ensureReady())) return;

		const listId = this.taskService.resolveTargetListId(options.listId ?? (options.preferredListId || undefined));
		if (!listId) {
			new Notice("No Microsoft To Do list is available to add this task to.");
			return;
		}

		const bodyParts: string[] = [];
		if (options.notes) bodyParts.push(options.notes);
		if (this.settings.addNoteLink && options.file) {
			bodyParts.push(buildNoteReference(this.app.vault.getName(), options.file.path, this.settings.noteLinkStyle));
		}

		const input: CreateTaskInput = {
			title: options.title.slice(0, MAX_TITLE_LENGTH),
			body: bodyParts.length > 0 ? bodyParts.join("\n\n") : undefined,
			...(options.dueDate ? { dueDate: options.dueDate } : {}),
		};

		try {
			const task = await this.taskService.createTask(listId, input);
			const listName =
				this.taskService.getState().lists.find((list) => list.id === listId)?.displayName ?? "Microsoft To Do";
			showTaskCreatedNotice(`Added "${truncate(input.title, 60)}" to ${listName}.`, task.id);
			if (this.settings.addNoteLink && options.file) {
				// Also recorded as a linked resource, which is what the view's
				// "Linked notes" section reads. Best effort: the task exists either way.
				await this.taskService
					.addLinkedResource(
						{ ...task, listId, listName, source: "todo" },
						buildNoteLinkedResource(this.app.vault.getName(), options.file)
					)
					.catch(() => undefined);
			}
			if (this.settings.formatSelectedTextAsLink && options.selectedText) {
				this.linkSelectedText(
					options.selectedText.editor,
					options.selectedText.value,
					options.selectedText.title,
					task.id
				);
			}
			// Last, so the editor's own edits above are already in the file.
			if (options.file) await this.recordTaskInNote(options.file, task.id);
		} catch (error) {
			new Notice(describeError(error));
		}
	}

	private linkSelectedText(editor: Editor, selectedText: string, title: string, taskId: string): void {
		if (editor.getSelection() !== selectedText) {
			new Notice("Task created, but the selection changed before it could be linked.");
			return;
		}

		const linked = linkTitleInSelection(selectedText, title, taskId);
		if (linked === null) {
			new Notice("Task created, but the selected text could not be linked.");
			return;
		}

		editor.replaceSelection(linked);
	}

	/**
	 * The editor the user was most recently in. Focus is usually on the To Do
	 * view when this is asked, so the active view can't answer it.
	 */
	private recentMarkdownView(): MarkdownView | null {
		const markdownLeaves = this.app.workspace.getLeavesOfType("markdown");
		const leaf =
			this.lastMarkdownLeaf && markdownLeaves.includes(this.lastMarkdownLeaf)
				? this.lastMarkdownLeaf
				: (markdownLeaves[0] ?? null);
		return leaf?.view instanceof MarkdownView ? leaf.view : null;
	}

	/** The note most recently edited - offered first when linking notes to a task. */
	getRecentNote(): TFile | null {
		return this.recentMarkdownView()?.file ?? null;
	}

	/**
	 * Writes a Markdown link to `task` at the cursor of the note most recently
	 * edited, then records that note as linked to the task. Returns the note, or
	 * `null` (having told the user why) when there was nowhere to write.
	 */
	async insertTaskLinkIntoNote(task: TaskWithList): Promise<TFile | null> {
		const view = this.recentMarkdownView();
		const file = view?.file ?? null;

		if (!view || !file) {
			new Notice("Open a note first, then use Add to note.");
			return null;
		}

		view.editor.replaceSelection(createTodoTaskMarkdownLink(task.title, task.id));

		const alreadyLinked = (task.linkedResources ?? []).some((resource) => linkedNotePath(resource) === file.path);
		if (!alreadyLinked && task.source === "todo") {
			try {
				await this.taskService.addLinkedResource(task, buildNoteLinkedResource(this.app.vault.getName(), file));
			} catch (error) {
				new Notice(`Link added to ${file.basename}, but the task could not record it: ${describeError(error)}`);
				return file;
			}
		}

		new Notice(`Added a link to "${truncate(task.title, 60)}" in ${file.basename}.`);
		await this.recordTaskInNote(file, task.id);
		return file;
	}

	/**
	 * Guards every command that talks to Graph: configured, signed in, and with
	 * lists loaded so a target list can be resolved.
	 */
	private async ensureReady(): Promise<boolean> {
		if (!this.auth.isConfigured) {
			new Notice("Add your Azure application (client) ID in the Microsoft To Do settings first.");
			this.openSettings();
			return false;
		}

		if (!this.auth.isSignedIn) {
			new Notice("Connect your Microsoft account to use Microsoft To Do.");
			return this.signIn();
		}

		if (this.taskService.getState().lists.length === 0) {
			await this.taskService.refresh({ force: true, background: true });
		}

		const state = this.taskService.getState();
		if (state.lists.length === 0) {
			new Notice(state.error ? describeError(state.error) : "No Microsoft To Do lists were found.");
			return false;
		}

		return true;
	}

	/* ---------------------------------------------------------------------- */
	/* Auto refresh                                                           */
	/* ---------------------------------------------------------------------- */

	restartAutoRefresh(): void {
		this.stopAutoRefresh();

		const minutes = this.settings.autoRefreshMinutes;
		if (minutes <= 0) return;

		const handle = window.setInterval(() => {
			if (!this.auth.isSignedIn) return;
			// Nothing on screen to update - don't spend requests.
			const open = Object.values(VIEW_TYPES).some((type) => this.app.workspace.getLeavesOfType(type).length > 0);
			if (!open) return;
			void this.taskService.refresh({ force: true, background: true });
		}, minutes * 60_000);

		this.autoRefreshHandle = handle;
		this.registerInterval(handle);
	}

	private stopAutoRefresh(): void {
		if (this.autoRefreshHandle !== null) {
			window.clearInterval(this.autoRefreshHandle);
			this.autoRefreshHandle = null;
		}
	}
}

/* -------------------------------------------------------------------------- */
/* Helpers                                                                    */
/* -------------------------------------------------------------------------- */

/** Turns a line of Markdown into something that reads as a task title. */
function toTaskTitle(line: string): string {
	return line
		.replace(/^\s*[-*+]\s+\[[^\]]?\]\s*/, "") // task checkbox
		.replace(/^\s*[-*+]\s+/, "") // bullet
		.replace(/^\s*\d+[.)]\s+/, "") // ordered item
		.replace(/^\s*#{1,6}\s+/, "") // heading
		.replace(/^\s*>\s?/, "") // block quote
		.trim();
}

function truncate(value: string, length: number): string {
	return value.length <= length ? value : `${value.slice(0, length - 1)}…`;
}
