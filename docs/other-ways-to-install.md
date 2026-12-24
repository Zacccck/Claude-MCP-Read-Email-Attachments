# Other ways to install

For Claude Desktop on a Mac or on Windows, [download the file and double-click it](../README.md#install). This page is for everything else.

- [Claude Code and other programs](#claude-code-and-other-programs)
- [From the source](#from-the-source)
- [With Docker](#with-docker)
- [All settings](#all-settings)
- [Check the file](#check-the-file)

You need an [app ID](get-your-id.md) in every case.

## Claude Code and other programs

In the **Code** tab of Claude Desktop, the extension you installed there works as well. You have nothing to do.

For Claude Code in a terminal, and for every other program that can start a local MCP server:

1. Install [Node.js](https://nodejs.org) 22 or newer.
2. Download [`outlook-attachments.mcpb`](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/releases/latest/download/outlook-attachments.mcpb). It is an ordinary ZIP file. Unpack it into a folder that stays where it is, for example `outlook-attachments` in your user folder:

   ```bash
   # macOS and Linux
   unzip outlook-attachments.mcpb -d ~/outlook-attachments
   ```

   ```powershell
   # Windows
   Expand-Archive outlook-attachments.mcpb -DestinationPath $HOME\outlook-attachments
   ```

3. Tell your program about it. In **Claude Code**:

   ```bash
   claude mcp add --scope user --transport stdio --env M365_CLIENT_ID=your-app-id outlook-attachments -- node ~/outlook-attachments/server.mjs
   ```

   In **other programs**, the settings usually look like this. Write the whole path:

   ```json
   {
     "mcpServers": {
       "outlook-attachments": {
         "command": "node",
         "args": ["/Users/anna/outlook-attachments/server.mjs"],
         "env": { "M365_CLIENT_ID": "your-app-id" }
       }
     }
   }
   ```

4. Ask for `Connect my Outlook`.

To update, unpack the new file over the old folder and start your program again.

## From the source

```bash
git clone https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments.git
cd Claude-MCP-Read-Email-Attachments
npm ci --omit=dev
```

Then use the path of `server.mjs` as in step 3 above. Instead of `env` you can also copy `.env.example` to `.env` and write your settings there.

`node server.mjs` alone seems to do nothing: the program waits for an MCP client on its standard input.

To build the file for Claude Desktop yourself: `npm ci`, then `npm run build`. It is written to `build/outlook-attachments.mcpb`.

## With Docker

```bash
docker build -t outlook-attachments .
```

```json
{
  "mcpServers": {
    "outlook-attachments": {
      "command": "docker",
      "args": ["run", "--rm", "-i", "-e", "M365_CLIENT_ID=your-app-id", "-v", "outlook-attachments:/data", "outlook-attachments"]
    }
  }
}
```

- There is no browser in the container, so you sign in with a code. For that, switch on *Allow public client flows* [in your app](get-your-id.md#if-you-want-to-sign-in-with-a-code).
- The sign-in is kept in the volume `outlook-attachments`.
- To attach files, make their folder visible in the container, for example with `-v /Users/anna/Documents/Outgoing:/files:ro`, and name them as `/files/report.pdf`.

## All settings

In Claude Desktop you find the most important ones as fields in the settings of the extension. Everywhere else they are environment variables. All of them are optional: without an app ID, Claude explains how to get one.

| Variable | Meaning | If empty |
|---|---|---|
| `M365_CLIENT_ID` | The app ID: *Application (client) ID* | Claude asks for it in the chat |
| `M365_TENANT_ID` | *Directory (tenant) ID* or domain of your company, if the app belongs to one company. Or `organizations` for work accounts only, `consumers` for personal accounts only | `common`, which means all accounts, or what you told Claude in the chat |
| `M365_READ_ONLY` | `true`: no writing and sending, and no permission for it. Any word that is not clearly *no* counts as `true` | `false` |
| `M365_SIGN_IN` | `browser` or `code` | The browser if there is one, otherwise a code |
| `M365_AUTO_OPEN_BROWSER` | `false`: do not open the sign-in page by itself | `true` |
| `M365_SEND_ALLOWED_DIRS` | Files may be attached from these folders only. Several folders are separated by `:`, on Windows by `;` | All folders, except hidden ones and those where programs keep their own data |
| `M365_SEND_MAX_BYTES` | Largest size of all files in one email, in bytes, up to 157286400 (150 MB) | 26214400 (25 MB) |
| `M365_MCP_DATA_DIR` | Folder for the sign-in and the log | `~/.m365-attachment-reader-mcp-local`, on Windows `%LOCALAPPDATA%\m365-attachment-reader-mcp-local` |

## Check the file

GitHub builds the file of every release from the public source and signs where it comes from. With the [GitHub command line](https://cli.github.com):

```bash
gh attestation verify outlook-attachments.mcpb --repo Zacccck/Claude-MCP-Read-Email-Attachments
```

The same source always gives exactly the same file. So you can also build it yourself and compare the SHA-256 fingerprint with the one next to the release and in [`server.json`](../server.json).
