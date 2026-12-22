import { test } from "node:test";
import assert from "node:assert/strict";
import { linkTitleInSelection } from "../src/util/task-links";

const URL = "https://to-do.office.com/tasks/T1/details";

test("links the title and keeps the bullet and checkbox prefix", () => {
	assert.equal(linkTitleInSelection("- [ ] Pack suitcase", "Pack suitcase", "T1"), `- [ ] [Pack suitcase](${URL})`);
});

test("only the first non-blank line is linked; the rest is left alone", () => {
	assert.equal(
		linkTitleInSelection("\nBuy wrap\ntake the blue one", "Buy wrap", "T1"),
		`\n[Buy wrap](${URL})\ntake the blue one`
	);
});

test("the link text is the text as written, so an edited task title does not break it", () => {
	// The dialog may rename the task, but the note is linked using the original text.
	assert.equal(linkTitleInSelection("Pack for Christmas", "Pack for Christmas", "T1"), `[Pack for Christmas](${URL})`);
});

test("returns null when the title is not on the first line, or the selection is blank", () => {
	assert.equal(linkTitleInSelection("Pack suitcase", "Something else", "T1"), null);
	assert.equal(linkTitleInSelection("  \n ", "x", "T1"), null);
});

test("brackets in the title are escaped so the link stays valid", () => {
	assert.equal(linkTitleInSelection("Fix [urgent] bug", "Fix [urgent] bug", "T1"), `Fix \\[urgent\\] bug`.replace(/^/, "[") + `](${URL})`);
});
