import { FuzzySuggestModal, type App } from "obsidian";

export interface PickableTask {
	id: string;
	title: string;
	listName?: string;
}

/** Picks one of several tasks connected to a note. */
export class TaskPickerModal extends FuzzySuggestModal<PickableTask> {
	constructor(
		app: App,
		private readonly tasks: PickableTask[],
		private readonly onChoose: (task: PickableTask) => void,
		placeholder = "Open which task in Microsoft To Do?"
	) {
		super(app);
		this.setPlaceholder(placeholder);
	}

	getItems(): PickableTask[] {
		return this.tasks;
	}

	getItemText(task: PickableTask): string {
		return task.listName ? `${task.title}  ·  ${task.listName}` : task.title;
	}

	onChooseItem(task: PickableTask): void {
		this.onChoose(task);
	}
}
