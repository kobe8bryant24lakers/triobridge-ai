// A window's page asks for work on the document by name, and three places have to know the name:
// the Mac window, the Windows window, and the session behind both.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const read = (file) => readFileSync(new URL(`../${file}`, import.meta.url), 'utf8');

test('every action of a window’s page gets through on both systems', () => {
  const page = read('src/offline/office.ts');
  const asked = [
    ...new Set([...page.matchAll(/\bcall(?:<[^()]*?>+)?\(\s*'(\w+)'/g)].map(([, name]) => name)),
  ].sort();
  assert.ok(asked.length >= 15, `Found only ${asked.join(', ')}`);
  const mac = /"office": \[([^\]]*)\]/.exec(read('offline/mac/window/PageWindow.swift'))[1];
  const windows = /return method == "office" &&\s*\(([^;]*)\);/.exec(
    read('offline/windows/WebPage.cs'),
  )[1];
  const session = read('offline/app/office-session.mjs');
  const named = (text) =>
    [...new Set([...text.matchAll(/"(\w+)"/g)].map(([, name]) => name))].sort();
  assert.deepEqual(named(mac), asked);
  assert.deepEqual(named(windows), asked);
  for (const name of asked)
    assert.ok(session.includes(`action === '${name}'`), `The session doesn't know ${name}.`);
});
