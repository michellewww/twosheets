/** Something the user can put right. The message says what happened and what to do next. */
export class Problem extends Error {}

/** What to print about an error. Only a mistake in this program needs the technical details. */
export function explain(error: unknown): string {
  if (error instanceof Problem) return `${error.message}\n`;
  return `Something went wrong inside Twosheets. Please report it with these lines:\n${(error as Error).stack}\n`;
}
