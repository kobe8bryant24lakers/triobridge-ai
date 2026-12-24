// Finds and uses things in the page by the names people see, as Playwright does. It runs inside
// the page, because a Mac's web view can't be driven from outside.
function steps() {
  const words = (item) => (item?.textContent ?? '').replace(/\s+/g, ' ').trim();
  const name = (item) => {
    const by = item.getAttribute('aria-labelledby');
    if (by)
      return by
        .split(' ')
        .map((id) => words(document.getElementById(id)))
        .join(' ');
    if (item.hasAttribute('aria-label')) return item.getAttribute('aria-label').trim();
    return item.labels?.length ? [...item.labels].map(words).join(' ') : words(item);
  };
  const kinds = {
    button: 'button',
    heading: 'h1,h2,h3',
    radio: 'input[type=radio],[role=radio]',
    field: 'textarea,select,input:not([type=radio],[type=checkbox],[type=file])',
  };
  const shown = (item) => item.getClientRects().length > 0;
  const find = (kind, wanted) =>
    [...document.querySelectorAll(kinds[kind])].find(
      (item) =>
        shown(item) && (wanted instanceof RegExp ? wanted.test(name(item)) : name(item) === wanted),
    );
  const until = async (look, what) => {
    for (const end = Date.now() + 30000; ;) {
      const found = await look();
      if (found) return found;
      if (Date.now() > end)
        throw Error(`Waited for ${what}. The page says: ${document.body.innerText.slice(0, 400)}`);
      await new Promise((resolve) => setTimeout(resolve, 50));
    }
  };
  const see = (kind, wanted) => until(() => find(kind, wanted), `${kind} "${wanted}"`);
  const use = (kind, wanted) =>
    until(() => {
      const item = find(kind, wanted);
      return item && !item.disabled && item;
    }, `${kind} "${wanted}" to be ready`);
  return {
    find,
    until,
    see,
    click: async (kind, wanted) => (await use(kind, wanted)).click(),
    fill: async (label, value) => {
      const item = await use('field', label);
      Object.getOwnPropertyDescriptor(Object.getPrototypeOf(item), 'value').set.call(item, value);
      item.dispatchEvent(
        new Event(item.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true }),
      );
    },
    model: (action, payload = {}) =>
      window.trioWorkbench.model(crypto.randomUUID(), action, JSON.stringify(payload)),
  };
}

/** The text of an expression that runs `task(page, argument)` in the page. */
export const inPage = (task, argument) =>
  `(async () => (${task})((${steps})(), ${JSON.stringify(argument) ?? 'undefined'}))()`;
