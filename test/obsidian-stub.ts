// Stands in for the `obsidian` module under `npm test` (aliased in scripts/test.mjs).
import type { RequestUrlParam, RequestUrlResponse } from "obsidian";

type Handler = (request: RequestUrlParam) => { status: number; body?: unknown };

let handler: Handler = () => ({ status: 404 });

export function onRequest(next: Handler): void {
	handler = next;
}

export async function requestUrl(request: RequestUrlParam): Promise<RequestUrlResponse> {
	const { status, body } = handler(request);
	const text = body === undefined ? "" : JSON.stringify(body);
	return { status, text, json: body, headers: {}, arrayBuffer: new ArrayBuffer(0) };
}

// Imported (but not exercised) by modules under test, e.g. util/note-reference.
export class Notice {
	constructor(_message?: unknown) {}
}

export class TFile {}
