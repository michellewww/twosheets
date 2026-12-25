import { writtenNumber } from "../core/value.ts";
import type { Options, SheetDiff } from "../index.ts";
import { byId, h, refill } from "./dom.ts";

const box = (id: string): HTMLInputElement => byId<HTMLInputElement>(id);
const list = (id: string): HTMLSelectElement => byId<HTMLSelectElement>(id);

function choice(value: string, text: string, selected: boolean): HTMLOptionElement {
  return h("option", { value, selected }, text);
}

/** Fills the menu for one sheet. The columns to match by and to leave out belong to this sheet, everything else to the whole file. */
export function showOptions(settings: Options, sheet: SheetDiff): void {
  const shared = sheet.columns.filter((c) => c.a >= 0 && c.b >= 0);
  const own = settings.sheets?.[sheet.name];
  const chosen = Array.isArray(own?.key) ? own.key : [];
  const found = sheet.auto ? ` (${sheet.key.map((k) => sheet.columns[k].name).join(" and ") || "whole rows"})` : "";
  // The "=" keeps names of columns apart from the words "auto" and "content".
  list("key").replaceChildren(
    choice("auto", `Automatic${found}`, !own?.key),
    choice("content", "Their whole content", own?.key === "content"),
    ...shared.map((c) => choice(`=${c.name}`, c.name, chosen[0] === c.name)),
  );
  list("key2").replaceChildren(
    choice("", "and no other column", chosen.length < 2),
    ...shared.filter((c) => c.name !== chosen[0]).map((c) => choice(`=${c.name}`, `and ${c.name}`, chosen[1] === c.name)),
  );
  list("key2").hidden = chosen.length === 0;
  byId("key-note").textContent = chosen.length > 0 ? "Best with values that appear only once, such as an ID or a name." : "";
  refill(
    byId("ignore-columns"),
    ...shared.map((c) => h("label", {}, h("input", { type: "checkbox", value: c.name, checked: own?.ignoreColumns?.includes(c.name) }), c.name)),
  );
  const active = [settings.ignoreCase, settings.ignoreSpaces, settings.tolerance, own?.key, own?.ignoreColumns?.length].filter(Boolean).length;
  const button = byId<HTMLButtonElement>("options-button");
  button.textContent = active > 0 ? `Options (${active})` : "Options";
  button.disabled = sheet.kind === "added" || sheet.kind === "removed";
}

/** The largest difference to ignore. A percentage would be taken for a very small number, so it is refused like any other text. */
function readTolerance(): number {
  const field = box("tolerance");
  const size = field.value.includes("%") ? null : writtenNumber(field.value);
  field.setCustomValidity(field.value.trim() === "" || size !== null ? "" : "Please enter a number such as 0.01.");
  field.reportValidity();
  return Math.abs(size ?? 0);
}

/** What the menu says now. Choices for other sheets stay as they are. */
export function readOptions(settings: Options, sheet: SheetDiff): Options {
  const [first, second] = [list("key").value, list("key2").value];
  const names = [first, second].filter((v) => v.startsWith("=")).map((v) => v.slice(1));
  const ignored = [...byId("ignore-columns").querySelectorAll("input")].filter((x) => x.checked).map((x) => x.value);
  const own = {
    key: first === "content" ? ("content" as const) : first === "auto" ? undefined : [...new Set(names)],
    ignoreColumns: ignored.length > 0 ? ignored : undefined,
  };
  return {
    ignoreCase: box("ignore-case").checked,
    ignoreSpaces: box("ignore-spaces").checked,
    tolerance: readTolerance(),
    sheets: { ...settings.sheets, [sheet.name]: own },
  };
}

export function clearOptions(): void {
  box("ignore-case").checked = false;
  box("ignore-spaces").checked = false;
  box("tolerance").value = "";
  box("tolerance").setCustomValidity("");
}
