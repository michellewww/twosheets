import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { test } from "node:test";
import { compare, headline, read, remarks } from "../src/index.ts";
import { exampleBooks } from "../src/web/example.ts";
import { runHere, runInBackground, serve } from "../src/web/jobs.ts";
import { shorten, wordDiff } from "../src/web/words.ts";

/** Writes a word comparison as "Call [-before-]{+after+} noon". */
function marked(old: string, now: string): string | null {
  const all = wordDiff(old, now);
  return all && all.map((s) => (s.same ? s.now : `[-${s.old}-]{+${s.now}+}`)).join("");
}

test("long texts show only the words that differ", () => {
  assert.equal(marked("Call before noon", "Call after noon"), "Call [-before-]{+after+} noon");
  assert.equal(marked("Meet at 9:30 in room 4", "Meet at 10:30 in room 5"), "Meet at [-9-]{+10+}:30 in room [-4-]{+5+}");
  assert.equal(marked("a b c", "a b c d"), "a b c[--]{+ d+}");
  assert.equal(marked("red apple and pie", "green pear and pie"), "[-red apple-]{+green pear+} and pie");
  assert.equal(marked("=SUM(B2:B6)", "=SUM(B2:B7)"), "=SUM(B2:[-B6-]{+B7+})");
});

test("Chinese and Japanese texts are compared character by character", () => {
  assert.equal(marked("这是一个很长的中文文本", "这是一个很短的中文文本"), "这是一个很[-长-]{+短+}的中文文本");
});

test("numbers, dates and codes are shown whole", () => {
  for (const [old, now] of [["1,234.50", "1,235.50"], ["31 Jan 2026", "28 Feb 2026"], ["KT-101", "KT-102"], ["$ 12.50", "$ 13.50"], ["", "a b c"]]) {
    assert.equal(marked(old, now), null, `${old} → ${now}`);
  }
});

test("texts with little in common are shown whole", () => {
  assert.equal(marked("one two three", "four five six"), null);
});

test("no character gets lost in a word comparison", () => {
  const pieces = ["a", "b", " ", "  ", ",", "汉", "字", "é", "e\u0301", "👩‍👩‍👧", "=", "\n", "x1", "-", "שלום"];
  let seed = 7;
  const next = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
  const text = (): string => Array.from({ length: next(12) }, () => pieces[next(pieces.length)]).join("");
  let compared = 0;
  for (let i = 0; i < 4000; i++) {
    const old = text();
    const now = next(2) ? text() : old.slice(0, 5) + text() + old.slice(6);
    const all = wordDiff(old, now);
    if (!all) continue;
    compared++;
    assert.equal(all.map((s) => s.old).join(""), old);
    assert.equal(all.map((s) => s.now).join(""), now);
    for (const s of all) if (s.same) assert.equal(s.old, s.now);
  }
  assert.ok(compared > 200);
});

test("long unchanged parts are cut, the changes stay", () => {
  const long = "Lorem ipsum dolor sit amet, consetetur sadipscing elitr. ".repeat(8);
  const all = wordDiff(`${long}invidunt ut labore. ${long}`, `${long}incididunt ut labore. ${long}`);
  assert.ok(all);
  const short = shorten(all, 14, 14);
  assert.equal(short.map((s) => (s.same ? s.now : `[-${s.old}-]{+${s.now}+}`)).join(""), "…pscing elitr. [-invidunt-]{+incididunt+} ut labore. Lo…");
});

test("the example on the page is the same as the example files", async () => {
  const example = exampleBooks();
  const files = await Promise.all(["march", "april"].map(async (month) => read(await readFile(new URL(`../examples/prices-${month}.xlsx`, import.meta.url)), `prices-${month}.xlsx`)));
  const page = compare(example.old, example.new);
  const disk = compare(files[0], files[1]);
  assert.equal(headline(disk), headline(page));
  assert.deepEqual(remarks(disk), remarks(page));
  assert.deepEqual(disk.counts, page.counts);
  assert.equal(headline(page), "12 cells changed, 1 row added, 1 row removed and 1 row moved.");
});

test("a report is about the files that were compared, even when a newer one has been chosen since", async () => {
  const run = runHere();
  await run("read", "old", "march.csv", "id,name\n1,Ana\n2,Ben\n");
  await run("read", "new", "april.csv", "id,name\n1,Ana\n2,Bert\n");
  await run("compare", {});
  await run("read", "new", "may.csv", "id,name\n1,Ana\n2,Cleo\n");
  const report = String(await run("report", "html"));
  assert.match(report, /april\.csv/);
  assert.match(report, /Bert/);
  assert.doesNotMatch(report, /may\.csv|Cleo/);
});

/** Runs `body` with a stand-in for the browser's Worker. */
async function withWorker(start: (worker: EventTarget & { postMessage?(order: unknown): void }) => void, body: () => Promise<void>): Promise<void> {
  const fake = class extends EventTarget {
    constructor() {
      super();
      start(this);
    }
  };
  const before = Object.getOwnPropertyDescriptor(globalThis, "Worker");
  Object.defineProperty(globalThis, "Worker", { value: fake, configurable: true });
  try {
    await body();
  } finally {
    if (before) Object.defineProperty(globalThis, "Worker", before);
    else Reflect.deleteProperty(globalThis, "Worker");
  }
}

test("the page does the work itself when a server forbids background scripts", () =>
  withWorker(
    (worker) => setTimeout(() => worker.dispatchEvent(new Event("error"))),
    async () => {
      const run = runInBackground("");
      assert.equal((await run("read", "old", "march.csv", "id,name\n1,Ana\n")).sheets[0].rows.length, 2);
      await run("read", "new", "april.csv", "id,name\n1,Anna\n");
      assert.equal(headline(await run("compare", {})), "1 cell changed.");
    },
  ));

test("work in the background gives the same answers, and says so when it stops", () => {
  let worker: EventTarget;
  return withWorker(
    (it) => {
      worker = it;
      const scope = { onmessage: null as ((e: MessageEvent) => void) | null, postMessage: (data: unknown) => void setTimeout(() => it.dispatchEvent(new MessageEvent("message", { data }))) };
      it.postMessage = (data) => scope.onmessage!(new MessageEvent("message", { data }));
      serve(scope);
    },
    async () => {
      const run = runInBackground("");
      await run("read", "old", "march.csv", "id,name\n1,Ana\n");
      await assert.rejects(run("compare", {}), /Two files are needed/);
      await run("read", "new", "april.csv", "id,name\n1,Anna\n");
      assert.equal(headline(await run("compare", {})), "1 cell changed.");
      worker.dispatchEvent(new Event("error"));
      await assert.rejects(run("read", "new", "may.csv", "id,name\n1,Anne\n"), /Reload the page/);
    },
  );
});
