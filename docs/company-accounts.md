# Company accounts

In many companies, only the IT department may connect a program to the mailbox. You notice it when the page of Microsoft says **Need admin approval**, or when you cannot open **App registrations**.

## What to send to your IT department

> Hello,
>
> I would like to use an extension for Claude that reads the attachments of my own Outlook emails and saves drafts with files. It runs on my computer; there is no server of the maker in between. It needs an app registration in our Microsoft Entra ID with delegated permissions, so it can open only what I can open myself.
>
> What exactly is needed, and what the extension does with the data, is described here:
> https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/blob/main/docs/company-accounts.md
>
> If you approve it, please send me the **Application (client) ID** and the **Directory (tenant) ID**.
>
> Thank you!

When you get the two IDs, open the settings of the extension in Claude. Put the first into **App ID from Microsoft** and the second into **Tenant**, save, and write to Claude: `Connect my Outlook`.

---

## For the IT department

### What it is

An [open-source](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments) extension for Claude Desktop (an MCP server in one `.mcpb` file). It runs as a program on the computer of the user, with the rights of the user, and talks to `login.microsoftonline.com` and `graph.microsoft.com` directly. The maker runs no server and gets no data. What Claude reads becomes part of the chat, so it is handled like everything else your users type into Claude, under your agreement with Anthropic.

### The app registration

| Setting | Value |
|---|---|
| Supported account types | *Single tenant only* |
| Platform | *Mobile and desktop applications* |
| Redirect URI | `http://localhost` |
| Client secret or certificate | None. It is a public client and uses the authorization code flow with PKCE. |
| Allow public client flows | *No* is enough. *Yes* only if users have to sign in with a device code. |

Microsoft Graph, **delegated** permissions only:

| Permission | Why | With "Reading only" |
|---|---|---|
| `User.Read` | Shows which account is signed in | needed |
| `Mail.Read` | Reads emails and attachments | needed |
| `Mail.ReadWrite` | Reads, and saves drafts | not needed |
| `Mail.Send` | Sends when the user says so | not needed |

Add them under *API permissions* and press **Grant admin consent**. The sign-in also asks for the usual `openid`, `profile` and `offline_access`.

### Limits you can set

- **Who may use it:** *Enterprise applications* → the app → *Properties* → *Assignment required* = *Yes*, then add people under *Users and groups*.
- **Reading only:** leave out `Mail.ReadWrite` and `Mail.Send`, and have users switch on **Reading only** in the settings of the extension. Then nothing can be written or sent, whatever is asked for in a chat.
- **Which files can leave:** the setting **Folders for files you send** limits attachments to certain folders. Hidden folders, password stores and keys are always refused.
- **Conditional Access** works as for any other app. A policy that blocks device code flow does no harm: the browser is the normal way to sign in.
- **Shared mailboxes** cannot be opened with these permissions. If your users need them, add `Mail.Read.Shared` (and `Mail.ReadWrite.Shared`, `Mail.Send.Shared` for drafts and sending) and grant consent. The user also needs the right to the mailbox itself.
- **In Claude:** owners of a Team or Enterprise plan decide which extensions members can install, and can [upload this one for their team](https://support.claude.com/en/articles/10949351-getting-started-with-local-mcp-servers-on-claude-desktop).

### What stays on the computer

| What | Where |
|---|---|
| Refresh token and access token, readable only by the user | `~/.m365-attachment-reader-mcp-local` on a Mac, `%LOCALAPPDATA%\m365-attachment-reader-mcp-local` on Windows |
| A log with the names of the tools used and error codes; no addresses, subjects or file names | the same folder, `log.txt` |
| Attachments that were read, for one day | the temporary folder of the user |

The tokens are not encrypted beyond what the disk does (FileVault, BitLocker). To cut off a lost computer, revoke the sessions of the user in Entra.

### Check the file

Every release is built by GitHub from the public source, with a signed proof of origin: [how to check it](other-ways-to-install.md#check-the-file). Security problems: [SECURITY.md](../SECURITY.md).
