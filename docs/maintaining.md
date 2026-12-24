# How this project is maintained

For whoever works on this project next. It says why things are the way they are, what must not break, and how to publish a new version. Change it together with the code.

- [What it is for](#what-it-is-for)
- [Map](#map)
- [Decisions](#decisions)
- [What must stay the same](#what-must-stay-the-same)
- [Tests](#tests)
- [Publish a new version](#publish-a-new-version)
- [Regular care](#regular-care)
- [Traps](#traps)
- [Known gaps](#known-gaps)

## What it is for

People who use Claude at work and get their documents by email. Most of them do not know what Node.js, an MCP server or an app registration is. That decides many things here: one file to install, plain words in every message, and Claude itself as the guide through the setup.

Claude has a Microsoft 365 connector of its own, which is easier. This project is worth its effort only for what that connector does not do: sending files, opening archives and attached emails. Check the table "Do you need it?" in the README from time to time, and keep it honest.

## Map

| Place | What it holds |
|---|---|
| `server.mjs` | Only starts `src/main.js`. Its name and place are fixed, see below. |
| `src/main.js`, `src/server.js` | Puts the parts together; wraps every tool with error messages and one log line |
| `src/calls.js` | What is running, so that nothing half-finished stays behind when Claude is closed |
| `src/config.js` | All settings, with their defaults |
| `src/tools/` | What Claude sees: names, descriptions, inputs, and the wording of the answers |
| `src/auth/` | Sign-in: `session.js` (the logic), `store.js` (files), `browser.js`, `network.js`, `messages.js` (all texts and the AADSTS numbers) |
| `src/mail/` | Microsoft Graph: `graph.js` (requests, repeats, errors), `mailbox.js` (search, folders, drafts, large files) |
| `src/files/` | Files that go out (what is refused), originals of attachments that came in |
| `src/read/` | Runs the readers in a separate thread with limits |
| `src/parse/` | The readers, one file for each format in `formats/`; limits in `limits.js` |
| `manifest.json` | The form and the texts that Claude Desktop shows |
| `scripts/build.js`, `scripts/unpack.js` | Makes `build/outlook-attachments.mcpb`; unpacks it the same way on every system |
| `scripts/check.js` | Finds versions, tool lists, settings and links that no longer fit together |
| `test/support/` | A fake Microsoft and invented files; no test touches the internet |

## Decisions

- **Everyone uses their own app ID.** One shared app registration would spare people the hardest step. It needs an owner who registers it, has it verified by Microsoft, and answers for it. The code is ready for it: `SHARED_CLIENT_ID` in `src/config.js`.
- **No native modules.** PDF, pictures, text recognition and archives run as WebAssembly. So one file works on every system, and nothing has to be compiled or approved by the system.
- **The readers run in a worker thread**, not in a process of their own: Claude Desktop runs extensions inside its own Node.js and forbids them to start another one.
- **Answers contain `content` only, never `structuredContent`.** Some Claude apps hand over only the latter when both are there. That way no text of any email reached Claude Code up to version 0.2.0.
- **Browser first, code second.** Companies often block codes, new app registrations do not allow them, and the browser needs no typing. Somebody who does not want pages to open by themselves gets a link. The code stays for containers, servers and app registrations without `http://localhost`.
- **Both IDs can come from the chat.** People do not find the settings, and an IT department sends the IDs by email. They are kept in `sign-in.json`; what stands in the settings comes first, and a tenant is only used with the app ID it came with.
- **Whatever is not clear stops an email.** An address that cannot be read, a file from a closed place, a missing file: nothing goes out, and the message says why. Nobody may be left out silently, so an answer to everybody keeps everybody.
- **Error messages are our own.** Texts of Microsoft or of a library never reach the chat or the log, because they can contain addresses and links.
- **Exact versions of all packages**, so that the same source always gives the same file.
- **`scripts/build.js` writes the ZIP itself.** The official packing tool adds the time and brought packages with known holes.

## What must stay the same

People have these saved on their computers or in their own scripts:

- the names of the tools and their inputs; new inputs are optional
- in answers: `Message ID:`, `Attachment ID:`, `hostTempPath:`, `Signed in: yes`, and the last line of `send_outlook_email` with `"action":"sent"` or `"action":"draft_created"`
- in `manifest.json`: `name`, `author.name` and the keys in `user_config`. Claude Desktop makes the identity of the extension from them; with another name it would be a second extension without settings.
- the entry point `server.mjs` in the root, and `node_modules/@azure/msal-node` inside the packed file, which other scripts load from there
- the folder `.m365-attachment-reader-mcp-local` and the file `msal-cache.json` in it, so that sign-ins survive an update
- the names of the environment variables
- the name of the download, `outlook-attachments.mcpb`, because the README links to the newest one

## Tests

```bash
npm ci
npm test          # everything, about a minute
npm run check     # do versions, tool lists, settings and links fit together?
npm run build     # makes the file for Claude Desktop
```

The packed file goes through the same tests. Unpack it outside this folder, otherwise it finds missing packages here:

```bash
node scripts/unpack.js build/outlook-attachments.mcpb "/tmp/Claude Extensions"
OUTLOOK_ATTACHMENTS_PROGRAM="/tmp/Claude Extensions/server.mjs" node --test --test-force-exit test/program/start.test.js test/read/formats.test.js
npx electron@45 test/claude-app.cjs "/tmp/Claude Extensions/server.mjs"   # the way Claude Desktop runs it
```

GitHub does all of this for every push, on Linux, macOS and Windows, and once a week. Its Macs with a chip from Apple are often not available, and a check that waits for 15 minutes counts as failed, so the checks use Macs with Intel (`macos-15-intel`, which GitHub offers until 2027). Nothing in this project depends on the chip.

Rules for tests: only invented people, emails and files, at `example.com`. Never a real mailbox. A new kind of file or a fixed mistake comes with a test. Limits of time go through `test/support/seconds.js`, which allows more on GitHub: its machines are sometimes several times slower, and a check that is red now and then helps nobody.

## Publish a new version

1. Change the version in `package.json`, `manifest.json` and `package-lock.json` (`npm install --package-lock-only`), and describe the changes in `CHANGELOG.md` for people who do not program.
2. `npm run build -- --release` writes the version and the fingerprint of the file into `server.json`.
3. `npm test && npm run check`, commit, push to `main`, and wait until the checks on GitHub are green.
4. Make a draft, then the tag:

   ```bash
   gh release create v1.2.3 --draft --title "1.2.3" --notes-file notes.md
   git tag v1.2.3 && git push origin v1.2.3
   ```

   Keep `notes.md` outside `build/`: every build empties that folder. The tag starts the workflow *Release*. It builds the file again, stops if the fingerprint is not the one in `server.json`, signs its origin, and adds it to the draft.
5. Look at the draft, install the file in Claude Desktop once, and publish it: `gh release edit v1.2.3 --draft=false --latest`.

No version without the file: the download link of the README points to the newest release.

## Regular care

Once a month, about half an hour:

- Answer open issues and pull requests, even if only with "not now".
- Look at the [security alerts](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/security) (they come from Dependabot, code scanning and secret scanning, which are switched on in the settings of the repository) and run `npm audit` and `npm outdated`. Update the packages, run the tests, and publish a small version if something changed for users.
- Look at whether the weekly checks are green. GitHub switches them off after 60 days without a commit.
- Go through the setup once with the eyes of a new user: do the names on the pages of Microsoft and in Claude Desktop still match the guides?
- [Glama](https://glama.ai/mcp/servers/Zacccck/Claude-MCP-Read-Email-Attachments) rates how well the project is cared for: answers to issues, commits in the last twelve weeks, the last release, alerts and checks. It looks again by itself after a push.

## Traps

- Commits are made under the account of the owner only, without co-author lines. Look at the list of contributors on the page of the repository: the one that the GitHub API gives leaves co-authors out. Bots do not commit here. That is why Dependabot reports problems but opens no pull requests for new versions, and why no workflow pushes anything.
- A name with an `@` in release notes puts that person on the list of contributors of the release.
- The SDK for MCP speaks several versions of the protocol. Claude Desktop, Claude Code and others use different ones, so `test/program/start.test.js` tries all.
- Nothing may be written to standard output except the protocol.
- A sign-in page that was never finished keeps Node.js alive. The tests need `--test-force-exit`, and `src/main.js` ends the program when Claude closes the connection.
- In Claude Desktop, one uncaught error ends the extension, whatever handler is there.
- Microsoft renames things on its pages often. The names in `src/auth/messages.js`, `docs/get-your-id.md`, `docs/company-accounts.md` and `docs/troubleshooting.md` belong together.
- `$search` in Microsoft Graph cannot be combined with `$filter` or `$orderby`, and never finds more than 1,000 emails. Dates go into the search itself (`received>=2026-01-31`); Microsoft describes this for its search language, but not on the page for emails. So when nothing is found that way, the search runs again without them, and `src/mail/mailbox.js` compares the dates.
- Microsoft's library adds the saved sign-in to what it has in memory. `src/auth/store.js` empties the memory first; otherwise a sign-out in one Claude app would be undone by another.

## Known gaps

- Hidden text in PDF, Word and PowerPoint files is read like normal text. In HTML it is left out.
- Text recognition knows English only. Another language needs its data file from `@tesseract.js-data` (2 to 15 MB each).
- Word, Excel and PowerPoint files with a password cannot be opened.
- Company networks that need a proxy are not supported.
- The saved sign-in is not encrypted.
- The place of the original file (`hostTempPath`) contains the name that the sender gave the file. People and scripts need that name, so it stands outside the mark for foreign text, shortened and on one line.
- It is not known whether the app ID of a personal account keeps working when the free time of its Azure account is over. Nobody has reported a problem so far.
- Files that are only links to OneDrive or SharePoint cannot be opened; that needs one more permission.
