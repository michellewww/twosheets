type Props = Record<string, string | number | boolean | undefined | ((e: Event) => void)>;

/** Makes an element. Text is always added as text, so nothing from a file can act as code. */
export function h<K extends keyof HTMLElementTagNameMap>(tag: K, props: Props = {}, ...children: (Node | string)[]): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [name, value] of Object.entries(props)) {
    if (typeof value === "function") el.addEventListener(name, value);
    else if (value === undefined) continue;
    else if (typeof value === "boolean" && !name.startsWith("aria-")) el.toggleAttribute(name, value);
    else el.setAttribute(name, String(value));
  }
  el.append(...children);
  return el;
}

export function byId<T extends HTMLElement>(id: string): T {
  return document.getElementById(id) as T;
}

/** Fills an element anew. Whoever was on one of its buttons with the keyboard stays there. */
export function refill(box: HTMLElement, ...children: (Node | string)[]): void {
  const controls = (): HTMLElement[] => [...box.querySelectorAll<HTMLElement>("button, input")];
  const at = controls().indexOf(document.activeElement as HTMLElement);
  box.replaceChildren(...children);
  if (at >= 0) controls()[at]?.focus({ preventScroll: true });
}

/** Says something below the two files. */
export function hint(text: string): void {
  byId("hint").textContent = text;
}

/** Tells people who listen to the page what others can see. */
export function announce(text: string): void {
  byId("news").textContent = text;
}
