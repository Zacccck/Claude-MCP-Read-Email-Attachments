# Security

## Report a problem

Please report security problems [in private](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/security/advisories/new), not in a public issue. Write what happens, how to repeat it, and which version you use. Use invented emails and files for examples, never real ones.

You get an answer within two weeks. This is the project of one person, done in spare time.

Only the [newest version](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/releases/latest) gets fixes.

## What the extension does for your safety

- **It asks only for your own mailbox**, with delegated permissions of your own app registration. Your password is typed only on the page of Microsoft.
- **Drafts are the normal case.** An email goes out only when `send_now` is set, and the tool is marked as one that changes things, so that Claude can ask you first.
- **Reading only** takes the sending tool away and does not even ask Microsoft for the permission to write.
- **Files that stay private:** files from hidden folders, and from the places where programs keep their own data, such as passwords, keys and messages (`Library` on a Mac, `AppData` on Windows), are not attached, also not through links to them. Your cloud drives and the files that Claude has made for you stay open. The same is true inside the folders you choose in the settings, unless you choose such a place itself.
- **Files of strangers are opened in a separate thread** with limits for time, memory, size, depth and number of files. The readers are JavaScript and WebAssembly; no program on your computer is started for them, and macros are never run.
- **Text from emails and files is marked as foreign** for Claude, with a mark that the sender cannot guess. Hidden text in HTML emails is left out.
- **The log** holds no addresses, subjects, file names or texts.
- **The download** is built by GitHub from the public source, with [a signed proof of origin](docs/other-ways-to-install.md#check-the-file).

## What it cannot do

- **Emails can try to give orders to Claude.** Marking the text helps, but no protection against this is perfect. Look at recipients, text and files before you agree to send. If you often read emails from strangers, *Reading only* is the safest setting.
- **Hidden text in PDF, Word and PowerPoint files** (white or tiny letters) is read like all other text. You may not see it when you open the file yourself.
- **The saved sign-in is not encrypted** beyond what your disk does (FileVault, BitLocker). Other programs that run under your user account could read it.
- **It does not look for viruses.** The original of an attachment is stored in a temporary folder; treat it like any file from an email.
