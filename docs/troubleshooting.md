# Troubleshooting

Most problems are explained by Claude itself: ask *Check the Outlook extension* or *Why did that not work?*

- [Installing](#installing)
- [Getting the app ID](#getting-the-app-id)
- [Signing in](#signing-in)
- [Numbers that start with AADSTS](#numbers-that-start-with-aadsts)
- [Finding and reading](#finding-and-reading)
- [Sending](#sending)
- [Still stuck?](#still-stuck)

## Installing

| What you see | What to do |
|---|---|
| Double-clicking the file does nothing, or another program opens | In Claude, go to **Settings → Desktop app → Extensions** (older versions: **Settings → Extensions**) and drag the file into that window. You need the Claude app for Mac or Windows; it does not work in a browser or on the phone. |
| "Your organization doesn't allow this extension" | The owner of your Claude plan decides which extensions can be used. Send them the [page for IT departments](company-accounts.md#for-the-it-department). |
| It is installed, but Claude knows nothing about it | Check in the settings that the extension is switched on, and start a new chat. If that does not help, quit Claude completely and open it again. |
| Claude says that it has no access to your emails | Write *Use the Outlook extension*. If the Microsoft 365 connector of Claude is switched on as well, Claude may pick that one. |

## Getting the app ID

| What you see | What to do |
|---|---|
| With a personal account, Microsoft says that you have no directory, or leads you to Azure | Microsoft keeps app IDs in an Azure account. Make a [free one](https://azure.microsoft.com/free), then open the page again. |
| "You do not have access", or **New registration** is grey | Your company does not let you do this yourself: [what to send to the IT department](company-accounts.md). |
| Claude says "This is not an app ID" | Copy the **Application (client) ID** from the page *Overview* of your app. It has 36 characters. The other IDs on that page do not work. |
| "Property api.requestedAccessTokenVersion is invalid" when you change the account types of an older app | In the app, open *Manifest*, set `requestedAccessTokenVersion` to `2`, save, and change the account types again. Or simply make a new app registration. |

## Signing in

| What you see | What to do |
|---|---|
| No page opens | Ask Claude for the link and open it in your browser, on the same computer. Or write *Sign me in with a code*. |
| **Need admin approval** | Your IT department has to approve the app: [what to send them](company-accounts.md). |
| "This site can't be reached" or "localhost refused to connect" after the sign-in | The extension has stopped waiting, for example after 15 minutes or because Claude was closed. Write *Connect my Outlook* again. |
| The wrong account is connected | Write *Sign me out of Outlook*, then *Connect my Outlook*, and choose *Use another account* on the page of Microsoft. |
| You have to sign in again and again | This happens after a change of your password, after about 90 days without use, or because your company wants it. If it happens every day, please [report it](#still-stuck). |
| Microsoft cannot be reached, although the internet works | Some company networks allow connections only through a proxy, which this extension cannot use. Try another network, or ask your IT department to allow `login.microsoftonline.com` and `graph.microsoft.com`. |

## Numbers that start with AADSTS

Microsoft shows them on its page when something does not fit. "The app" is the app registration that you made to [get your app ID](get-your-id.md); you find it in [App registrations](https://go.microsoft.com/fwlink/?linkid=2083908).

| Number | What it means and what to do |
|---|---|
| 50011, 500113, 900971 | The address of your computer is missing in the app. Open *Authentication* → *Add Redirect URI* → *Mobile and desktop applications*, type `http://localhost`, and press *Configure*. |
| 7000218 | Only when you sign in with a code. Open *Authentication* → *Settings*, set *Allow public client flows* to *Yes*, and save. |
| 700016 | Microsoft does not know the app ID for this account. Check that you copied all of the *Application (client) ID*. If the app belongs to one company, put its *Directory (tenant) ID* into the setting **Tenant** of the extension. |
| 50020, 50194, 9002332 | The app does not accept this kind of account. Set its *Supported account types* to *Any Entra ID Tenant + Personal Microsoft accounts*. For the app of one company, put the *Directory (tenant) ID* into the setting **Tenant** of the extension instead. |
| 90002 | The setting **Tenant** of the extension is wrong. Most people use the word `common`. |
| 90094, 50105 | The IT department has to approve the app or add you to its users: [what to send them](company-accounts.md). |
| 53000, 53001, 53003, 530035 | A security rule of your company blocks this sign-in. If you used a code, try it with the browser. Otherwise only the IT department can help. |
| 65001, 65004 | You did not accept the permissions. Write *Connect my Outlook* again. |
| Another one | Microsoft [explains the numbers](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes). |

## Finding and reading

| What you see | What to do |
|---|---|
| Claude does not find an email | Without more details, it looks only at new emails with attachments in the inbox. Write *Search my whole mailbox for …*, and name the sender or a word from the email. |
| "This account has no mailbox…" | The account has no mailbox at Microsoft 365 or Outlook.com, or the mailbox is on a server of the company itself. This extension cannot reach such a mailbox. |
| A file is "only a link to a file in OneDrive or SharePoint" | The sender shared a link instead of attaching the file. Open the link in your browser. |
| A Word, Excel or PowerPoint file has a password | It cannot be opened here. Open it in Office and save a copy without the password. |
| The text of a scan is full of mistakes, or the scan is not in English | Text recognition knows English only. Write *Look at the pages as pictures*; Claude can read many languages that way. |
| A very long file is only read in part | Ask for certain pages: *Read pages 40 to 60.* |

## Sending

| What you see | What to do |
|---|---|
| "This file is in a hidden place" | Programs keep passwords and keys in hidden folders, so files from there are not attached. Copy the file to a normal folder, for example the desktop. |
| "The settings of this extension allow files from these folders only" | Move the file into one of these folders, or change **Folders for files you send** in the settings of the extension. |
| "This file could not be read" on a Mac | Allow Claude to use the folder: **System Settings → Privacy & Security → Files and Folders → Claude**. |
| The files are too large | 25 MB together is the limit, because most mailboxes refuse more. Put large files into OneDrive and send the link. |
| "Microsoft did not confirm whether the email was sent" | The connection broke at the wrong moment. Look into *Sent Items* before you send it again. |
| Claude says that it can only read emails, not write or send them | **Reading only** is switched on. Switch it off in the settings of the extension, and sign in again. |

## Still stuck?

[Open an issue](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/issues/new/choose). You need a free GitHub account for that. Everybody can read it, so please leave out names, addresses and the text of your emails.

It helps to add what Claude answers to *Check the Outlook extension*, without your address, and the last lines of the file `log.txt`:

- on a Mac in `~/.m365-attachment-reader-mcp-local` (in Finder: **Go → Go to Folder…**)
- on Windows in `%LOCALAPPDATA%\m365-attachment-reader-mcp-local` (type it into the address bar of the Explorer)

The log holds only the names of the steps and error codes, nothing from your emails.
