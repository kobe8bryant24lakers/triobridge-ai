// The helpers for Mac are one script, which nothing compiles before it runs in Office. A name that
// isn't there would only be noticed by what doesn't happen, where a question may go unanswered.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import test from 'node:test';

/** What scripts for macOS have besides JavaScript. */
const KNOWN = ['Application', 'ObjC', '$', 'delay', 'Path', 'Ref'];

test('every name in the helpers for Mac is there', () => {
  const files = ['office', 'workbook', 'document'].map((name) => `offline/mac/${name}-mac.js`);
  const how = '--ignoreConfig --allowJs --checkJs --noEmit --target es2022 --lib es2022 --types ';
  const { stdout, error } = spawnSync(
    process.execPath,
    ['node_modules/typescript/bin/tsc', ...how.split(' '), ...files],
    { encoding: 'utf8' },
  );
  assert.equal(error, undefined);
  // It finds more to say about scripts that nobody has given types: only the names count.
  assert.match(stdout, /error TS/);
  const unknown = [...stdout.matchAll(/^(.*?)\(\d+,\d+\): error TS(?:2304|2552): .*?'(.*?)'/gm)];
  assert.deepEqual(
    unknown
      .map(([, file, name]) => `${file}: ${name}`)
      .filter((one) => !KNOWN.includes(one.split(': ')[1])),
    [],
  );
});
