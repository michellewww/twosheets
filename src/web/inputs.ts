import { byId, hint } from "./dom.ts";
import type { Side } from "./jobs.ts";

export const SIDES: Side[] = ["old", "new"];

/** What people give the page: a file, or cells that they copied. */
export type Input = File | string;

/**
 * Takes files and copied cells, whichever way they come: chosen, dropped anywhere on the page, or pasted.
 * `waiting` says which side has nothing yet, or null when both have something.
 */
export function listenForInput(load: (inputs: Partial<Record<Side, Input>>) => void, waiting: () => Side | null): void {
  function loadFiles(files: File[], side = waiting() ?? "old"): void {
    if (files.length === 1) load({ [side]: files[0] });
    if (files.length > 2) hint("Only two files can be compared at a time. Please choose two.");
    if (files.length !== 2) return;
    // The older file goes first. Files of the same age are sorted by name, so that "v2" comes before "v10".
    const [old, now] = files.sort((x, y) => x.lastModified - y.lastModified || x.name.localeCompare(y.name, undefined, { numeric: true }));
    load({ old, new: now });
  }

  for (const side of SIDES) {
    const input = document.querySelector<HTMLInputElement>(`[data-pick="${side}"]`)!;
    input.multiple = true;
    input.addEventListener("change", () => {
      loadFiles([...input.files!], side);
      input.value = "";
    });
    document.querySelector(`[data-paste="${side}"]`)!.addEventListener("click", () => askForCells(side));
  }

  const drop = byId("drop");
  let leaving = 0;
  const hasFiles = (e: DragEvent): boolean => e.dataTransfer?.types.includes("Files") ?? false;
  const sideAt = (e: DragEvent): Side => {
    const second = drop.querySelector(".half.new")!.getBoundingClientRect();
    return e.clientX >= second.left && e.clientY >= second.top ? "new" : "old";
  };
  addEventListener("dragover", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    clearTimeout(leaving);
    leaving = window.setTimeout(() => (drop.hidden = true), 250);
    drop.hidden = false;
    const many = (e.dataTransfer?.items.length ?? 1) > 1;
    for (const side of SIDES) drop.querySelector(`.half.${side}`)!.classList.toggle("over", many || sideAt(e) === side);
  });
  addEventListener("drop", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    const side = sideAt(e);
    drop.hidden = true;
    dialog.close();
    loadFiles([...e.dataTransfer!.files], side);
  });

  const dialog = byId<HTMLDialogElement>("paste");
  const cells = byId<HTMLTextAreaElement>("paste-text");
  let pasteSide: Side = "old";
  function askForCells(side: Side, text = ""): void {
    pasteSide = side;
    byId("paste-title").textContent = `Paste the cells from the ${side === "old" ? "older" : "newer"} version`;
    cells.value = text;
    dialog.returnValue = "";
    dialog.showModal();
    cells.focus();
  }
  dialog.addEventListener("close", () => {
    if (dialog.returnValue === "use" && cells.value.trim()) load({ [pasteSide]: cells.value });
  });
  document.addEventListener("paste", (e) => {
    if ((e.target as Element).closest?.("input, textarea")) return;
    // Excel adds a picture of the copied cells.
    const files = [...(e.clipboardData?.files ?? [])].filter((f) => !f.type.startsWith("image/"));
    const text = e.clipboardData?.getData("text/plain") ?? "";
    const side = waiting();
    if (files.length > 0) loadFiles(files);
    else if (text.trim() && side) load({ [side]: text });
    else if (text.trim()) askForCells("new", text);
  });
}
