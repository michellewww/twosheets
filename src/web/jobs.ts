import { compare, read, writeHtml, writeXlsx } from "../index.ts";
import type { Options, Workbook, WorkbookDiff } from "../index.ts";
import { readCsv } from "../read/csv.ts";

export type Side = "old" | "new";

/** Everything that may take a moment. Runs in the background when the browser allows it. */
export function createJobs() {
  const books: Partial<Record<Side, Workbook>> = {};
  const reading: Partial<Record<Side, object>> = {};
  let result: { diff: WorkbookDiff; pair: [Workbook, Workbook] } | undefined;
  const both = (): [Workbook, Workbook] => {
    if (!books.old || !books.new) throw new Error("Two files are needed for a comparison.");
    return [books.old, books.new];
  };
  return {
    async read(side: Side, name: string, data: ArrayBuffer | string): Promise<Workbook> {
      const mine = {};
      reading[side] = mine;
      delete books[side];
      const book = typeof data === "string" ? readCsv(data, name) : await read(data, name);
      // Another file may have been chosen in the meantime.
      if (reading[side] === mine) books[side] = book;
      return book;
    },
    use(side: Side, book: Workbook): void {
      books[side] = book;
    },
    swap(): void {
      [books.old, books.new] = [books.new, books.old];
    },
    compare(options: Options): WorkbookDiff {
      const pair = both();
      result = { diff: compare(...pair, options), pair };
      return result.diff;
    },
    async report(type: "xlsx" | "html"): Promise<Uint8Array | string> {
      if (!result) throw new Error("There is nothing to save yet.");
      return (type === "xlsx" ? writeXlsx : writeHtml)(result.diff, ...result.pair);
    },
  };
}

export type Jobs = ReturnType<typeof createJobs>;

export type Run = <K extends keyof Jobs>(job: K, ...input: Parameters<Jobs[K]>) => Promise<Awaited<ReturnType<Jobs[K]>>>;

interface Order {
  id: number;
  job: keyof Jobs;
  input: unknown[];
}

type Answer = { id: number; value: unknown } | { id: number; error: string };

/** Our own errors are sentences for people. Any other error is a mistake in this program, or the memory is full. */
const message = (e: unknown): string =>
  e instanceof Error && e.constructor === Error ? e.message : `Something went wrong inside Twosheets, or the files are too large for this browser (${e}).`;

const STOPPED = "The work stopped, perhaps because the files are too large for this browser. Reload the page to try other files.";

/** Runs jobs in this page, for small examples and as a fallback. */
export function runHere(): Run {
  const jobs = createJobs() as Record<string, (...input: unknown[]) => unknown>;
  return (async (job: string, ...input: unknown[]) => jobs[job](...input)) as Run;
}

/** Answers orders from the page. This is the part that runs in the background. The first message says that it is there. */
export function serve(scope: { postMessage(answer: Answer): void; onmessage: ((e: MessageEvent<Order>) => void) | null }): void {
  const run = runHere() as unknown as (job: string, ...input: unknown[]) => Promise<unknown>;
  scope.onmessage = async ({ data: { id, job, input } }) => {
    try {
      scope.postMessage({ id, value: await run(job, ...input) });
    } catch (e) {
      scope.postMessage({ id, error: message(e) });
    }
  };
  scope.postMessage({ id: 0, value: "ready" });
}

/** Sends jobs to a background copy of this script, so that the page stays responsive. */
export function runInBackground(script: string): Run {
  const url = URL.createObjectURL(new Blob([script], { type: "text/javascript" }));
  const worker = new Worker(url);
  // Some servers forbid background scripts, and the browser only says so a moment later. Then the page does the work itself.
  const isReady = new Promise<boolean>((done) => {
    worker.addEventListener("message", () => done(true), { once: true });
    worker.addEventListener("error", () => done(false), { once: true });
  });
  const here = runHere() as (job: keyof Jobs, ...input: unknown[]) => Promise<unknown>;
  const waiting = new Map<number, { done(value: unknown): void; failed(e: Error): void }>();
  let last = 0;
  let hasStopped = false;
  worker.addEventListener("message", ({ data }: MessageEvent<Answer>) => {
    const order = waiting.get(data.id);
    waiting.delete(data.id);
    if ("error" in data) order?.failed(new Error(data.error));
    else order?.done(data.value);
  });
  worker.addEventListener("error", () => {
    hasStopped = true;
    for (const order of waiting.values()) order.failed(new Error(STOPPED));
    waiting.clear();
  });
  return (async (job: keyof Jobs, ...input: unknown[]) => {
    if (!(await isReady)) return here(job, ...input);
    if (hasStopped) throw new Error(STOPPED);
    return new Promise((done, failed) => {
      const id = ++last;
      waiting.set(id, { done, failed });
      const order: Order = { id, job, input };
      worker.postMessage(order, { transfer: input.filter((x) => x instanceof ArrayBuffer) });
    });
  }) as Run;
}
