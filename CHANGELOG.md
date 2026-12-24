# What is new

## Not published yet

- A table cell with a backslash right before a vertical bar (`\|`) no longer falls apart into two cells.

## 0.3.0 – 2026-12-24

**The largest update so far. If you use an older version, please install this one.**

### Easier to install

- One file for Mac and Windows: download it, double-click it, and Claude helps you with the rest. Before, you needed Node.js, a terminal and nine steps.
- The settings can stay as they are. Write *Connect my Outlook*, and Claude leads you through the setup, including the app ID from Microsoft. If your IT department sends you the IDs, paste them into the chat.
- The sign-in opens in the browser and needs no code. Signing in with a code still works.
- Mistakes are explained in plain words, with what to do next, including the AADSTS numbers of Microsoft.
- Guides for [getting the app ID](docs/get-your-id.md), [company accounts](docs/company-accounts.md) and [problems](docs/troubleshooting.md).

### Fixed

- **In Claude Code and in Cowork, the text of emails and attachments never reached Claude**, only facts such as the number of characters. All tools were affected.
- With several saved accounts, the extension asked for a new sign-in again and again.
- It starts in a fraction of a second. The start was so slow before that Claude sometimes gave up.
- `.xls` and `.ppt` files gave unreadable text, `.doc` files often failed, and `.eml` files were not supported.
- Long texts were cut off at 35,000 characters. Now they come in parts.

### New

- `search_messages` searches the whole mailbox: by words, sender, subject, file name, folder, dates, unread, flagged.
- `sign_out` removes the sign-in from the computer.
- Emails can carry files of up to 25 MB together instead of 3 MB, and can answer another email, with the original below.
- Reads `.eml`, `.rtf`, `.odt`, `.ods`, `.odp`, `.heic`, `.tar`, `.gz` and other archives; charts, comments, footnotes and speaker notes; files with a password (PDF and archives); certain pages of a PDF.
- `list_recent_messages` can show other folders and only unread emails.
- **Reading only**: a setting that takes away writing and sending.
- The extension can tell whether a newer version exists, and which steps went wrong lately, when you ask.

### Safer

- 24 known weaknesses in the building blocks are gone (2 critical, 17 high). There are none left at the time of this release.
- Files from hidden folders, and from the places where programs keep their own data, such as passwords and keys, are no longer attached to an email.
- The log no longer contains addresses, codes or links, and it stays small. The old log is deleted.
- Attachments that were opened are deleted after a day. Before, they stayed in the temporary folder.
- Files are read in a separate thread with limits, so that a broken or malicious file cannot stop the extension.
- Text from emails and files is marked as foreign, which makes it harder to give orders to Claude that way.

### When you update

- Your sign-in and your settings stay. Your app registration needs no change.
- If you sign in again later, you get a code, as before. If you want the page in the browser instead, add `http://localhost` to your app ([how](docs/get-your-id.md#2-fill-in-the-form)) and tell Claude *Sign me in with the browser*.
- For programs that use the tools directly: answers are plain text now, without `structuredContent`. All tool names and inputs still work.
- From the source, it needs Node.js 22 or newer.

Thanks to [dtvillafana](https://github.com/dtvillafana): the search in the whole mailbox, the unread and flagged filters, longer lists and long texts in parts go back to their ideas in [#2](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/pull/2) and [#3](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/pull/3).

## 0.2.0 – 2026-06-16

- `send_outlook_email`: drafts and emails with files from the computer
- `read_email`: the text of an email
- The sign-in is kept after a restart
- Package for Claude Desktop

## 0.1.0 – 2026-04-11

- First version: signs in with a code, lists emails and attachments, and reads PDF, Word, Excel, PowerPoint, pictures, ZIP, RAR, 7z and MSG files
