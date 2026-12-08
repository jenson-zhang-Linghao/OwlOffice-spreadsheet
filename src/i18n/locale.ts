import english from "./en.json";

export type Locale = "zh-CN" | "en";
const messages: Readonly<Record<string, string>> = english;
let locale: Locale = "zh-CN";

type Message = { key: string; args: unknown[] };
let capture: Message[] | undefined;
const token = /\uE000(\d+)\uE001/g;

export function getLocale(): Locale {
  return locale;
}

export function setLocale(next: Locale): void {
  locale = next;
}

function translate({ key, args }: Message): string {
  const text = locale === "en" && Object.hasOwn(messages, key) ? messages[key] : key;
  return text.replace(/\{(\d+)\}/g, (part, index: string) =>
    Number(index) < args.length ? String(args[Number(index)]) : part);
}

export function t(key: string, ...args: unknown[]): string {
  const message = { key, args };
  return capture ? `\uE000${capture.push(message) - 1}\uE001` : translate(message);
}

type Binding = (render: (value: string) => string) => void;
const localizedRoots = new Set<WeakRef<Element>>();
const rootUpdates = new WeakMap<Element, () => void>();

// Bind labels emitted by t() while mounting persistent UI. User data never participates
// in this pass, and updating the bindings preserves controls, listeners, and focus.
export function mountLocalized(root: Element, mount: () => void): void {
  const captured: Message[] = [];
  const previousCapture = capture;
  capture = captured;
  try {
    mount();
  } finally {
    capture = previousCapture;
  }

  const bindings: Binding[] = [];
  function bind(original: string, read: () => string | null, write: (text: string) => void): void {
    if (!original.includes("\uE000")) return;
    let current = original;
    bindings.push((render) => {
      // A component can take over a label when its state changes.
      if (read() !== current) return;
      current = render(original);
      write(current);
    });
  }
  for (const element of [root, ...root.querySelectorAll("*")]) {
    for (const attr of element.attributes) {
      bind(attr.value, () => element.getAttribute(attr.name), (value) => element.setAttribute(attr.name, value));
    }
    for (const node of element.childNodes) {
      if (node.nodeType === 3) bind(node.nodeValue ?? "", () => node.nodeValue, (value) => { node.nodeValue = value; });
    }
  }
  function render(value: string): string {
    return value.replace(token, (part, index: string) => {
      const message = captured[Number(index)];
      if (!message) return part;
      return translate({
        key: message.key,
        args: message.args.map((arg) => typeof arg === "string" ? render(arg) : arg),
      });
    });
  }
  const update = () => bindings.forEach((binding) => binding(render));
  if (!rootUpdates.has(root)) localizedRoots.add(new WeakRef(root));
  rootUpdates.set(root, update);
  update();
}

export function refreshLocalizedUI(): void {
  for (const reference of localizedRoots) {
    const root = reference.deref();
    if (root) rootUpdates.get(root)?.();
    else localizedRoots.delete(reference);
  }
}
