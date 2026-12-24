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
| Double-clicking the file does nothing, or another program opens | In Claude, go to **Settings → Desktop app**, press **Manage** next to *Extensions* (older versions: **Settings → Extensions**), and drag the file into that window. You need the Claude app for Mac or Windows; it does not work in a browser or on the phone. |
| "Your organization doesn't allow this extension" | The owner of your Claude plan decides which extensions can be used. Send them the [page for IT departments](company-accounts.md#for-the-it-department). |
| It is installed, but Claude knows nothing about it | Check in the settings that the extension is switched on, and start a new chat. If that does not help, quit Claude completely and open it again. |
| Claude says that it has no access to your emails | Write *Use the Outlook extension*. If the Microsoft 365 connector of Claude is switched on as well, Claude may pick that one. |
| You are looking for the settings of the extension | In Claude: **Settings → Desktop app → Manage** next to *Extensions* (older versions: **Settings → Extensions**), then *M365 Outlook Attachments (Read & Send)*. |

## Getting the app ID

| What you see | What to do |
|---|---|
| With a personal account: **AADSTS16000** or **AADSTS50020**, "does not exist in tenant", or "The ability to create applications outside of a directory has been deprecated" | Nothing is broken. Microsoft has no place yet to keep your app ID. Open a [free Azure account](https://azure.microsoft.com/free) with the same email address, then open the page again. It still does not work? Try it in a private window of your browser. |
| With a work account: "You do not have access", or **New registration** is grey | Your company does not let you do this yourself: [what to send to the IT department](company-accounts.md). |
| Claude says "This is not an app ID" | Copy the **Application (client) ID** from the page *Overview* of your app. It has 36 characters. The other IDs on that page, such as the *Object ID*, do not work. |
| "Property api.requestedAccessTokenVersion is invalid" when you change the account types of an older app | In the app, open *Manifest*, set `requestedAccessTokenVersion` to `2`, save, and change the account types again. Or simply make a new app registration. |

## Signing in

| What you see | What to do |
|---|---|
| No page opens | Ask Claude for the link, and open it in your browser on the same computer. |
| **Need admin approval** or **Approval required** | The person who manages Microsoft 365 in your company has to approve the app. At work: [what to send them](company-accounts.md). If the page has a text field, you can also write there why you need the extension, and press **Request approval**. In your own company that person is you: sign in on this page with your administrator account, tick **Consent on behalf of your organization**, and accept. Then write *Sign me out of Outlook* and *Connect my Outlook*, and choose your normal account. |
| "This site can't be reached" or "localhost refused to connect" after the sign-in | The extension has stopped waiting, for example after 15 minutes or because Claude was closed. Write *Connect my Outlook* again. |
| The wrong account is connected | Write *Sign me out of Outlook*, then *Connect my Outlook*, and choose *Use another account* on the page of Microsoft. |
| You have to sign in again and again | This happens after a change of your password, after about 90 days without use, or because your company wants it. If it happens every day, please [report it](#still-stuck). |
| Microsoft cannot be reached, although the internet works | Some companies lead all internet traffic through a checkpoint of their own, called a proxy. This extension cannot use one. Try another network, or ask your IT department to allow direct connections to `login.microsoftonline.com`, `graph.microsoft.com` and `outlook.office.com`. |

## Numbers that start with AADSTS

Microsoft shows them on its page when something does not fit. "The app" is the app registration that you made to [get your app ID](get-your-id.md); you find it in [App registrations](https://go.microsoft.com/fwlink/?linkid=2083908).

| Number | What it means and what to do |
|---|---|
| 50011, 500113, 900971 | The address of your computer is missing in the app. Open *Authentication* → *Add Redirect URI* → *Mobile and desktop applications*, type `http://localhost`, and press *Configure*. |
| 7000218 | Your app does not allow signing in with a code. Write *Sign me in with the browser*. If no browser can open on that computer: *Authentication* → *Settings* → *Allow public client flows* → *Yes* → *Save*. |
| 16000 | You opened *App registrations* with a personal account that has no Azure account yet: [see above](#getting-the-app-id). |
| 700016 | Microsoft does not know the app ID for this account. Check that it is the *Application (client) ID*, all 36 characters, and not the *Object ID* next to it. If the app belongs to one company, tell Claude its *Directory (tenant) ID* as well. |
| 50020, 50194, 9002332 | The app does not accept this kind of account. If it belongs to one company, tell Claude its *Directory (tenant) ID*. Otherwise the easiest way is a [new app ID](get-your-id.md#the-steps), with *Any Entra ID Tenant + Personal Microsoft accounts* in step 2. |
| 90002 | There is no such tenant, which is the word of Microsoft for the area of one company. Check the *Directory (tenant) ID* that you gave to Claude, or the field **Tenant** in the settings of the extension. Without a company, the word there is `common`. |
| 90094, 50105 | The IT department has to approve the app or add you to its users: [what to send them](company-accounts.md). |
| 53000, 53001, 53003, 530035 | A security rule of your company blocks this sign-in. If you used a code, try it with the browser. Otherwise only the IT department can help. |
| 65001, 65004 | You did not accept the permissions. Write *Connect my Outlook* again. |
| Another one | Microsoft [explains the numbers](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes). |

## Finding and reading

| What you see | What to do |
|---|---|
| Claude does not find an email | Without more details, it looks only at new emails with attachments in the inbox. Write *Search my whole mailbox for …*, and name the sender or a word from the email. |
| "There are 2 folders with the name…" | Name the folder around it as well, for example *Clients/2026*. |
| "This account has no mailbox…" | The account has no mailbox at Microsoft 365 or Outlook.com, or the mailbox is on a server of the company itself. This extension cannot reach such a mailbox. |
| A file is "only a link to a file in OneDrive or SharePoint" | The sender shared a link instead of attaching the file. Open the link in your browser. |
| A Word, Excel or PowerPoint file has a password | It cannot be opened here. Open it in Office and save a copy without the password. |
| The text of a scan is full of mistakes, or the scan is not in English | Text recognition knows English only. Write *Look at the pages as pictures*; Claude can read many languages that way. |
| A very long file is only read in part | Ask for certain pages: *Read pages 40 to 60.* |

## Sending

| What you see | What to do |
|---|---|
| "This file is in a hidden place, or in one where programs keep their own data" | Passwords and keys are in such places, so files from there are not attached. Copy the file to a normal folder, for example the desktop. |
| "This file is on a server in the network" (Windows) | Copy the file to your computer first. Or put the folder on the server into **Folders for files you send**, in the settings of the extension. |
| "The settings of this extension allow files from these folders only" | Move the file into one of these folders, or change **Folders for files you send** in the settings of the extension. |
| "This file could not be read" on a Mac | Allow Claude to use the folder: **System Settings → Privacy & Security → Files and Folders → Claude**. |
| The files are too large | 25 MB together is the limit, because most mailboxes refuse more. Put large files into OneDrive and send the link. |
| "Microsoft did not confirm whether the email was sent" | The connection broke at the wrong moment. Look into *Sent Items* before you send it again. |
| Claude says that it can only read emails, not write or send them | **Reading only** is switched on. Switch it off in the settings of the extension, and sign in again. |

## Still stuck?

[Open an issue](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/issues/new/choose). You need a free GitHub account for that. Everybody can read it, so please leave out names, addresses and the text of your emails.

It helps a lot to add what Claude answers to *Check the Outlook extension*. The answer also lists the last steps that went wrong. Remove your address from it; nothing else in it is private.
