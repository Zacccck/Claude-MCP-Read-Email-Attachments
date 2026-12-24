# Company accounts

In most companies, only the IT department may connect a program to the mailbox. You notice it when the page of Microsoft says **Need admin approval** or **Approval required**, or when you cannot open **App registrations**.

You have no IT department, because you set up Microsoft 365 for your company yourself? Then you are the administrator: [do the steps](get-your-id.md#the-steps) with the account you used for the setup.

## What to send to your IT department

Fill in or delete the parts in [brackets].

> Hello,
>
> I would like to use an extension for Claude. It reads the attachments of my own Outlook emails and writes emails with files, as a draft or sent when I say so. It runs on my computer, and its maker gets no data. What Claude reads goes to Anthropic, the company behind Claude, like everything I type there. I use Claude with [our company plan / a private account].
>
> It needs an app registration in our Microsoft Entra ID with delegated permissions, so it can open only what I can open myself. [I have already made one. Its Application (client) ID is … . It still needs the permissions from the page below and your approval.]
>
> What exactly is needed, and what the extension does with the data, is described here:
> https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/blob/main/docs/company-accounts.md
>
> If you approve it, please send me the **Application (client) ID** and the **Directory (tenant) ID**.
>
> Thank you!

When you get the two IDs, start a new chat in Claude and write:

> My app ID is … and the tenant ID is … . Connect my Outlook.

---

## For the IT department

### What it is

An [open-source](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments) extension for Claude Desktop (an MCP server in one `.mcpb` file). It runs as a program on the computer of the user, with the rights of the user. It talks directly to `login.microsoftonline.com`, `graph.microsoft.com` and, for files over 3 MB that are sent, `outlook.office.com`. Only when somebody asks for a newer version, it also asks `api.github.com`. The maker runs no server and gets no data.

What Claude reads is sent to Anthropic as part of the chat. With a Team or Enterprise plan, your agreement with Anthropic applies. With a private Claude account, only Anthropic's terms for private customers apply, so ask which one it is.

### Before you decide

- **Who makes it:** one person, in spare time. There is no support contract. Security reports get an answer within two weeks.
- **Updates:** Claude does not update extensions that were installed from a file. Somebody has to install each new version.
- **The main risk:** an email can contain text that tries to give orders to Claude. Such text is marked as foreign, and emails are saved as drafts unless the user says otherwise, but no protection is perfect. *Reading only* takes writing and sending away.
- **`Mail.ReadWrite`** would also allow changing and deleting emails. The extension uses it only for its own drafts; there is no tool that deletes, moves or changes anything else.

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
- **Which files can leave:** the setting **Folders for files you send** limits attachments to certain folders. Hidden folders, and the places where programs keep their own data, such as passwords and keys, stay closed, unless the setting names such a place itself.
- **Conditional Access** works as for any other app. A policy that blocks device code flow does no harm: the browser is the normal way to sign in.
- **Shared mailboxes** cannot be opened with these permissions. If your users need them, add `Mail.Read.Shared` (and `Mail.ReadWrite.Shared`, `Mail.Send.Shared` for drafts and sending) and grant consent. The user also needs the right to the mailbox itself.
- **In Claude:** owners of a Team or Enterprise plan decide which extensions members can install, can [upload this one for their team](https://support.claude.com/en/articles/10949351-getting-started-with-local-mcp-servers-on-claude-desktop), and can keep [a list of allowed extensions](https://support.claude.com/en/articles/12592343-enabling-and-using-the-desktop-extension-allowlist).

### What stays on the computer

| What | Where |
|---|---|
| Refresh token and access token, readable only by the user | `~/.m365-attachment-reader-mcp-local` on a Mac, `%LOCALAPPDATA%\m365-attachment-reader-mcp-local` on Windows. Windows may keep the folder of the Claude app under `%LOCALAPPDATA%\Packages\Claude_…\LocalCache\Local` instead. |
| A log with the names of the tools used and error codes; no addresses, subjects or file names | the same folder, `log.txt` |
| Attachments that were read, for one day | the temporary folder of the user |

The tokens are not encrypted beyond what the disk does (FileVault, BitLocker). To cut off a lost computer, revoke the sessions of the user in Entra.

### Check the file

Every release is built by GitHub from the public source, with a signed proof of origin: [how to check it](other-ways-to-install.md#check-the-file). Security problems: [SECURITY.md](../SECURITY.md).
