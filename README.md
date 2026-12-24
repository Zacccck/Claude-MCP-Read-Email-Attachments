<p align="center"><img src="assets/icon.svg" width="104" height="104" alt=""></p>

<h1 align="center">Outlook Attachments for Claude</h1>

<p align="center">
Claude reads what is inside the attachments in your Outlook mailbox,<br>
and sends emails with files from your computer.
</p>

<p align="center">
<a href="https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/releases/latest/download/outlook-attachments.mcpb"><b>Download for Claude Desktop</b></a><br>
<sub>Mac and Windows · free · one file, nothing else to install</sub>
</p>

<p align="center">
<a href="https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/releases/latest"><img alt="Newest version" src="https://img.shields.io/github/v/release/Zacccck/Claude-MCP-Read-Email-Attachments?label=version"></a>
<a href="https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/actions/workflows/ci.yml"><img alt="Tests" src="https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/actions/workflows/ci.yml/badge.svg?branch=main"></a>
<a href="https://glama.ai/mcp/servers/Zacccck/Claude-MCP-Read-Email-Attachments"><img alt="Score on Glama" src="https://glama.ai/mcp/servers/Zacccck/Claude-MCP-Read-Email-Attachments/badges/score.svg"></a>
<a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-blue"></a>
</p>

---

## What you can ask

> What does the contract in the last email from Anna say about the notice period?

> Read the five invoices that came this week and put the totals into a table.

> Open the ZIP from Ben. Which of the files in it is the signed one?

> Write an email to Carla with the report from my desktop. I want to check it before it goes out.

## Install

You need the [Claude app](https://claude.com/download) for Mac or Windows, and a mailbox at Microsoft 365 or Outlook.com.

| Your mailbox | Before you start |
|---|---|
| **At work or school** | Usually the IT department has to approve this first. [Send them this text](docs/company-accounts.md). |
| **Personal** (outlook.com, hotmail.com, live.com) | Microsoft first wants you to open a free Azure account, with your phone number and a payment card. [Why, and how](docs/get-your-id.md#before-you-start-which-account-do-you-have). |

<sub>You only want to find emails and read ordinary attachments? [The connector that Claude already has](#do-you-need-it) is less work.</sub>

1. **[Download the file](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/releases/latest/download/outlook-attachments.mcpb)** `outlook-attachments.mcpb`.
2. **Double-click it** and press **Install**. Claude warns you that an extension can use everything on your computer. That is true for every extension that comes from a file, also for this one: install it only if you trust it. If a form with settings appears, leave it as it is and save it.
   <br><sub>Nothing opens? In Claude, go to **Settings → Desktop app**, press **Manage** next to *Extensions* (older versions: **Settings → Extensions**), and drag the file into that window.</sub>
3. **Start a new chat and write: `Connect my Outlook`**
   <br><sub>The first time, Microsoft asks for an "app ID". Claude leads you through it step by step; it takes about five minutes. The same steps with more help: **[Get your app ID](docs/get-your-id.md)**.</sub>
4. **Sign in** on the page of Microsoft that opens, and accept.

That is all. Try: *Show me my latest emails with attachments.*

**Something does not work?** [Look here](docs/troubleshooting.md).
**You use Claude Code or another program?** [Other ways to install](docs/other-ways-to-install.md).
**Can you trust the file?** Everybody can read the whole program on this page, and GitHub builds the file from exactly that. You can [check it yourself](docs/other-ways-to-install.md#check-the-file).

## Do you need it?

Claude has [a Microsoft 365 connector of its own](https://support.claude.com/en/articles/15183774-connect-to-microsoft-365). It needs no app ID and also works on the phone. At work, your IT department has to approve that one as well. If you do not need to send files or to open ZIP files, start with it.

This extension is for what the connector does not do (as of December 2026):

| | Connector of Claude | This extension |
|---|:---:|:---:|
| Find and read emails | ✓ | ✓ |
| Read Word, Excel, PowerPoint and PDF files | ✓ | ✓ |
| Write and send emails without files | ✓ | ✓ |
| **Send an email with a file** | – | ✓ |
| **Open ZIP files and attached emails** | – | ✓ |
| Calendar, OneDrive, SharePoint, Teams | ✓ | – |
| Works on the phone and on the web | ✓ | – |

## What it reads

| Kind of file | What Claude gets |
|---|---|
| **PDF** | The text with its tables and columns, and what was filled into forms. Scanned pages with text recognition (English), or as pictures. |
| **Word** `.docx` `.doc`, `.odt`, `.rtf` | Text, tables, comments, footnotes, charts, pictures |
| **Excel** `.xlsx` `.xls` `.xlsb`, `.ods`, `.csv` | Every sheet as a table, with the values as Excel shows them, and charts |
| **PowerPoint** `.pptx` `.ppt`, `.odp` | The text of every slide, speaker notes, charts, pictures |
| **Pictures** `.jpg` `.png` `.heic` `.tiff` `.webp` … | The picture itself, or the text in it (English) |
| **Emails** `.eml` `.msg`, attached Outlook items | The email, and the files attached to it |
| **Archives** `.zip` `.rar` `.7z` `.tar` `.gz` … | The list of files, and each file in it |
| **Text** `.txt` `.md` `.json` `.xml` `.html` `.ics` … | The text |

PDFs and archives with a password open when you tell Claude the password. Word, Excel and PowerPoint files with a password cannot be opened, and neither can files that are only a link to OneDrive or SharePoint.

## Your data

- **It runs on your computer.** Emails and files go from Microsoft to your computer. What Claude reads goes to Anthropic, the company behind Claude, as part of your chat, like anything you paste there. This project has no server and collects nothing. → [Privacy](PRIVACY.md)
- **Emails are saved as drafts** unless you tell Claude to send. You can also switch on **Reading only** in the settings of the extension; then it cannot write or send at all.
- **Your password is typed only on the page of Microsoft.** The sign-in is kept in your user folder.
- **Private files stay private.** Files from hidden folders, and from the places where programs keep their own data, such as passwords and keys, are not attached. In the settings you can allow certain folders only.
- **Emails are written by other people.** A text in an email or a file can try to give Claude orders. The extension marks such text as foreign, but no protection is perfect: have a look at the recipients and files before you let Claude send. → [Security](SECURITY.md)

## Update, change the account, remove

- **Update:** ask Claude *Is there a newer version of the Outlook extension?* If there is, download the file again and double-click it. The sign-in stays. [What is new](CHANGELOG.md)
- **Another account:** tell Claude *Sign me out of Outlook*, then *Connect my Outlook*.
- **Remove:** tell Claude *Sign me out of Outlook*, then remove the extension in the settings of Claude. To take the permission back at Microsoft as well, delete your app on the page [App registrations](https://go.microsoft.com/fwlink/?linkid=2083908).

## For developers

A local [MCP](https://modelcontextprotocol.io) server over stdio, in plain JavaScript for Node.js 22 or newer, without native modules. It talks to Microsoft Graph with your own app registration.

| Tool | What it does |
|---|---|
| `health_check` | Version, sign-in, settings; looks for a newer version when asked |
| `begin_auth` | Signs in with the browser or with a code |
| `auth_status` | Says who is signed in |
| `sign_out` | Removes the saved sign-in |
| `list_recent_messages` | The newest emails of a folder |
| `search_messages` | Searches the whole mailbox by words, sender, subject, file name, dates, unread, flagged |
| `read_email` | The text of an email and the list of its files |
| `list_email_attachments` | The files of an email |
| `read_email_attachment` | What is inside a file; also keeps the original for a day |
| `send_outlook_email` | Saves a draft, or sends; with files up to 25 MB; also answers an email |

[Install in Claude Code, other programs, from the source, with Docker; all settings](docs/other-ways-to-install.md) · [Take part](CONTRIBUTING.md) · [How this project is maintained](docs/maintaining.md)

Listed in [awesome-mcp-servers](https://github.com/punkpeye/awesome-mcp-servers) and on [Glama](https://glama.ai/mcp/servers/Zacccck/Claude-MCP-Read-Email-Attachments).

## License

[MIT](LICENSE). The download also contains the work of others; their licenses are in the file `THIRD-PARTY-NOTICES.txt` inside it.

This project is not made or endorsed by Microsoft or Anthropic. Outlook and Microsoft 365 are trademarks of Microsoft, Claude is a trademark of Anthropic.
