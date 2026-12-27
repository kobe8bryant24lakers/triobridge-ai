import { readFile } from 'node:fs/promises';
import { request } from 'node:https';
import { join } from 'node:path';
import { CERTIFICATES, address } from './config.mjs';

async function call(path, value) {
  const ca = await readFile(join(CERTIFICATES, 'server.crt'));
  const url = `${await address()}/__qa/${path}`;
  return new Promise((resolve, reject) => {
    const req = request(url, { method: value ? 'POST' : 'GET', ca }, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => {
        try {
          resolve(JSON.parse(Buffer.concat(chunks).toString('utf8')));
        } catch (error) {
          reject(error);
        }
      });
    });
    req.on('error', reject);
    req.end(value && JSON.stringify(value));
  });
}
/** Which apps have a test pane open, and when each last asked for work. */
export const panes = () => call('panes');
/** Loads the pane of one app again, with the code as it is now. */
export const reload = (host) => send({ host, reload: true, timeout: 40_000 });
/** Runs a function of a module in the pane of one app: its value, or its error thrown here. */
export const run = (host, module, name, args = [], timeout) =>
  send({ host, module: `tools/real-office/${module}`, name, args, timeout });

async function send(job) {
  const answer = await call('run', job);
  if (answer.error) {
    const { error } = answer;
    throw Object.assign(
      new Error(typeof error === 'string' ? error : `${error.name}: ${error.message}`),
      {
        office: error,
      },
    );
  }
  return answer.value;
}
