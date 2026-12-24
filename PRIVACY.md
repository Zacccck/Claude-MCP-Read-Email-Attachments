# Privacy

Last changed: December 2026, for version 0.3.0.

This extension runs on your own computer. Its maker runs no server for it and gets no data from you: no emails, no addresses, no statistics, no crash reports.

## Where your data goes

| From | To | What | When |
|---|---|---|---|
| Your computer | Microsoft (`login.microsoftonline.com`, `graph.microsoft.com`; for large files also `outlook.office.com`) | Your sign-in, the searches in your mailbox, the emails you write | When you or Claude use the extension |
| Microsoft | Your computer | The emails and attachments you ask for | The same |
| The extension | Claude | The text and pictures from these emails and attachments | The same. From then on they are part of your chat, and [the privacy policy of Anthropic](https://www.anthropic.com/legal/privacy) applies. |
| Your computer | GitHub (`api.github.com`) | The question which version is the newest. Nothing about you, except for what every visit to a website shows, such as your internet address | Only when you ask whether there is a newer version |

Attachments are opened on your computer, also scans. What Claude reads from them goes to Anthropic with your chat, and to nobody else.

What Microsoft does with your mailbox is described in [the privacy statement of Microsoft](https://www.microsoft.com/en-us/privacy/privacystatement).

## What stays on your computer

| What | Where | How long |
|---|---|---|
| Your sign-in (a kind of key from Microsoft, not your password) and your app ID | On a Mac `~/.m365-attachment-reader-mcp-local`, on Windows `%LOCALAPPDATA%\m365-attachment-reader-mcp-local`. Windows may keep the folder of the Claude app under `%LOCALAPPDATA%\Packages\Claude_…\LocalCache\Local` instead. Only your user account can read it. | Until you tell Claude *Sign me out of Outlook*. The app ID stays until you delete the folder. |
| A small list of what was done: which tool ran when, how long, and error codes. No addresses, subjects, file names or texts | `log.txt` in the same folder | The newest 256 KB, and the 256 KB before |
| The original files of attachments that Claude has opened | A folder of your user account for temporary files | One day; they are removed the next time the extension starts |

## Remove everything

1. Tell Claude *Sign me out of Outlook*.
2. Remove the extension in the settings of Claude.
3. Delete the folder named above.
4. Take back the permission at Microsoft: delete your app on the page [App registrations](https://go.microsoft.com/fwlink/?linkid=2083908). If your IT department made it, ask them. With a personal account you can also remove it [here](https://account.live.com/consent/Manage).

## Questions

[Open an issue](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/issues). It is public, so please do not write anything private in it. For something private, use the [private report](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/security/advisories/new).
