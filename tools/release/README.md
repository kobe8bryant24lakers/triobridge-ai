# Signing a release

The app installs an update only when the release was signed with the key whose public half is `RELEASE_KEY` in `scripts/updates.mjs`. GitHub never has the private half.

1. Once: `node tools/release/sign.mjs key` makes the key, puts the private half in this Mac's login keychain as **TrioBridge release key**, and prints the public half for `scripts/updates.mjs`.
2. For each release: put the four installers in a folder, and what is new into a JSON file, `{ "en": "…", "zh": "…" }`, at most 400 characters each. The app shows it beside **Update**.
3. `node tools/release/sign.mjs <folder> <summary.json>` writes `update.json` and `update.json.sig` into the folder. Upload both with the installers, under these names.

Keep a copy of the private half in a safe place, such as a password manager: `security find-generic-password -s "TrioBridge release key" -w` shows it. Without it the installed copies can't be updated from inside the app any more, and everybody has to download the next version by hand.
