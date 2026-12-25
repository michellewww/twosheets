import { facts, patternText } from "../core/facts.ts";
import { headline } from "../index.ts";
import { announce, byId, h, hint } from "./dom.ts";
import type { Comparison } from "./result.ts";

type Report = "xlsx" | "html";

const TYPES = { html: "text/html", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };

/** Lets people save a report or copy a summary of what the page shows. */
export function listenForSaving(report: (kind: Report) => Promise<string | Uint8Array>, shown: () => Comparison | null): void {
  const button = byId("save-button");
  const say = (text: string): void => {
    button.textContent = text;
    announce(text);
    setTimeout(() => (button.textContent = "Save or share"), 1800);
  };

  async function save(kind: Report | "text"): Promise<void> {
    const comparison = shown();
    byId("save").hidePopover();
    if (!comparison) return;
    try {
      if (kind === "text") {
        await copy(summary(comparison));
        return say("Copied");
      }
      button.textContent = "Saving…";
      const url = URL.createObjectURL(new Blob([(await report(kind)) as BlobPart], { type: TYPES[kind] }));
      h("a", { href: url, download: `${fileName(comparison)}.${kind}` }).click();
      setTimeout(() => URL.revokeObjectURL(url), 60_000);
      say("Saved");
    } catch (e) {
      say(kind === "text" ? "Not copied" : "Not saved");
      hint((e as Error).message);
    }
  }

  for (const choice of document.querySelectorAll<HTMLElement>("[data-save]")) {
    choice.addEventListener("click", () => save(choice.dataset.save as Report | "text"));
  }
}

function fileName({ pair }: Comparison): string {
  return [pair.old, pair.new].map((book) => book.name.replace(/\.\w{2,5}$/, "")).join(" vs ");
}

function summary({ diff, pair }: Comparison): string {
  const patterns = diff.sheets.flatMap((s) => s.patterns.map((p) => patternText(s, p)));
  return [`${pair.old.name} → ${pair.new.name}`, headline(diff), ...facts(diff).map((fact) => fact.text), ...patterns].join("\n");
}

async function copy(text: string): Promise<void> {
  if (await navigator.clipboard?.writeText(text).then(() => true, () => false)) return;
  // Pages opened from a folder may not use the clipboard directly.
  const box = h("textarea", { class: "unseen" });
  box.value = text;
  document.body.append(box);
  box.select();
  const isCopied = document.execCommand("copy");
  box.remove();
  if (!isCopied) throw new Error("The browser did not allow copying.");
}
