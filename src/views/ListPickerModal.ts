import { FuzzySuggestModal, type App } from "obsidian";
import type { TodoTaskList } from "../types/microsoft-todo";

export interface PickableList {
	list: TodoTaskList;
	openCount: number;
}

/** First step of linking a task to a note: pick the list, filtered as you type. */
export class ListPickerModal extends FuzzySuggestModal<PickableList> {
	constructor(
		app: App,
		private readonly lists: PickableList[],
		private readonly onChoose: (choice: PickableList) => void
	) {
		super(app);
		this.setPlaceholder("Link a task from which list?");
	}

	getItems(): PickableList[] {
		return this.lists;
	}

	getItemText({ list, openCount }: PickableList): string {
		return `${list.displayName}  ·  ${openCount} open`;
	}

	onChooseItem(choice: PickableList): void {
		this.onChoose(choice);
	}
}
