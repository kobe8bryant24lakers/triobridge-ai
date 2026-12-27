// usage: run.mjs [<word|excel|powerpoint> <jobs/file.ts> [function] [JSON arguments]]
//        run.mjs <word|excel|powerpoint> reload
import { panes, reload, run } from './client.mjs';
const [host, module, name = 'default', args = '[]'] = process.argv.slice(2);
if (!module) console.log(await panes());
else if (module === 'reload') console.log(await reload(host));
else console.log(JSON.stringify(await run(host, module, name, JSON.parse(args)), null, 1));
