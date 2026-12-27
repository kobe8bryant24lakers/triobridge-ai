# TrioBridge in the real Office apps

The other tests run against stand-ins for Office. These run the add-in's own modules inside Word, Excel and PowerPoint on a Mac, through a second, private add-in called **TrioBridge Test**. It is a developer's tool: no installer contains it.

1. `node tools/real-office/setup.mjs` writes the test add-in's manifest, a scratch file for each app and `Add TrioBridge Test.command` into `.superpowers/tmp/real-office/`. It needs the certificate of an installed TrioBridge pane.
2. Quit Office and run `Add TrioBridge Test.command` once. macOS asks whether Terminal may access data from other apps: Office keeps the manifests of test add-ins in its own folders.
3. `node tools/real-office/server.mjs` serves the test pane from this computer only, under a random address.
4. Open a scratch file. Its pane opens by itself, or from **Home → TrioBridge Test**.
5. `node tools/real-office/run.mjs excel jobs/hello.ts` runs that module's function in the app and prints what it returns. After a change to the code, `node tools/real-office/run.mjs excel reload` loads the pane again.

`Remove TrioBridge Test.command` takes it away again.

**Only scratch files.** The pane can be opened in any file, but it runs nothing in one that isn't a scratch file: before each job it looks for the first words of those (`scratch.ts`).
