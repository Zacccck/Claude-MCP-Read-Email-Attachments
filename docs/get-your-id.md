# Get your app ID

Microsoft lets a program into a mailbox only when the program has an **app ID**. You make one for yourself, and you need to do it only once.

The ID is not a password. Nobody can read your mail with it: that also takes your own sign-in.

> **The easy way:** write `Connect my Outlook` to Claude. It goes through these steps with you, one at a time.

## Before you start: which account do you have?

| Your account | What to expect |
|---|---|
| **Work or school** | Usually the IT department has to approve this. [Send them this text](company-accounts.md) first: they can send you the ID, and you do not need the steps below. |
| **Your own company** | Did you set up Microsoft 365 for your company yourself? Then you are the administrator that Microsoft talks about, and you can approve it yourself. Do the steps with the account you used for the setup. |
| **Personal** (outlook.com, hotmail.com, live.com) | Microsoft first wants you to have an Azure account, because app IDs are kept there. Open [this page](https://azure.microsoft.com/free), press **Try Azure for free**, and use the same email address. Microsoft asks for your phone number and a credit or debit card to check who you are; prepaid cards are not accepted. The app ID itself costs nothing. |

Is this too much effort for you? [The connector that is part of Claude](https://support.claude.com/en/articles/15183774-connect-to-microsoft-365) needs no app ID. It finds, reads and writes emails, but it cannot send files. At work, your IT department has to approve that one, too.

## The steps

They take about five minutes.

### 1. Open the page "App registrations"

**[Open it here](https://go.microsoft.com/fwlink/?linkid=2083908)** and sign in with your Microsoft account. Then press **New registration** at the top.

<sub>You see an error instead, for example `AADSTS16000` or `AADSTS50020`? With a personal account, Microsoft has no place yet to keep your app ID: open the Azure account first, see above.</sub>

<sub>Or go there yourself: [entra.microsoft.com](https://entra.microsoft.com) → *Entra ID* → *App registrations*.</sub>

### 2. Fill in the form

| Field | What to enter |
|---|---|
| **Name** | Anything you like, for example `Outlook attachments for Claude`. You see this name again when you sign in. |
| **Supported account types** | **Any Entra ID Tenant + Personal Microsoft accounts** |
| **Redirect URI** | Choose **Public client/native (mobile & desktop)** in the list, and type `http://localhost` next to it. |

Press **Register**.

<sub>The form has no field "Redirect URI"? Press *Register*, and then on the page of your app: *Authentication* → *Add Redirect URI* → *Mobile and desktop applications* → type `http://localhost` → *Configure*.</sub>

### 3. Copy the ID

You are now on the page **Overview** of your app. Copy the **Application (client) ID**. It looks like this: `1a2b3c4d-1234-1234-1234-1a2b3c4d5e6f`

<sub>There are other IDs on that page, for example the *Object ID*. You need the one called *Application (client) ID*.</sub>

### 4. Give it to Claude

Write to Claude:

> My app ID is 1a2b3c4d-1234-1234-1234-1a2b3c4d5e6f. Connect my Outlook.

The page of Microsoft opens in your browser. Choose your account, look at what the app may do, and accept. You can close the page when it says **You are signed in**.

<sub>You see the box **Consent on behalf of your organization**? Microsoft shows it only to administrators. Leave it empty if only you use the extension.</sub>

Claude remembers the ID. You can also paste it into the settings of the extension, into the field **App ID from Microsoft**.

## What you allow

Microsoft shows this list when you sign in for the first time, in these or similar words:

| Microsoft calls it | What it is for |
|---|---|
| Read and write access to your mail | Reading emails and attachments, saving drafts |
| Send mail as you | Sending, when you tell Claude to |
| Sign you in and read your profile | Showing you which account is connected |
| Maintain access to data you have given it access to | So that you do not have to sign in again every hour |

If you switch on **Reading only** in the settings of the extension before you sign in, it asks only for *Read your mail*.

Microsoft may call the app "unverified". That is right: it is your own app, and you have not had Microsoft check it.

## If you want to sign in with a code

Without a browser on the same computer, for example on a server, you sign in with a code. For that your app needs one more switch: *Authentication* → *Settings* → **Allow public client flows** → *Yes* → *Save*.

## It does not work?

[Troubleshooting](troubleshooting.md) explains the messages of Microsoft, such as *Need admin approval* or numbers that start with `AADSTS`.
