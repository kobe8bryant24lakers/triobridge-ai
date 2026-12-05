// jsdom lacks the native <dialog> methods; stand them in for one test file.
import { afterAll, beforeAll } from 'vitest';

const methods = ['showModal', 'close'] as const;

export function stubDialogMethods(): void {
  const originals = methods.map((name) =>
    Object.getOwnPropertyDescriptor(HTMLDialogElement.prototype, name),
  );
  beforeAll(() =>
    methods.forEach((name) =>
      Object.defineProperty(HTMLDialogElement.prototype, name, {
        configurable: true,
        value: function (this: HTMLDialogElement) {
          this.open = name === 'showModal';
        },
      }),
    ),
  );
  afterAll(() =>
    methods.forEach((name, i) => {
      if (originals[i]) Object.defineProperty(HTMLDialogElement.prototype, name, originals[i]!);
      else Reflect.deleteProperty(HTMLDialogElement.prototype, name);
    }),
  );
}
