import { REPO_URL } from '../config.js';

// Everything Claude has to know to help a person with the sign-in, in plain words.

const DOCS = `${REPO_URL}/blob/main/docs`;
export const GUIDE_LINK = `${DOCS}/get-your-id.md`;
export const COMPANY_LINK = `${DOCS}/company-accounts.md`;
export const TROUBLE_LINK = `${DOCS}/troubleshooting.md`;

/** Microsoft's own short link to the page "App registrations". */
const REGISTRATIONS = 'https://go.microsoft.com/fwlink/?linkid=2083908';

/** Shown while there is no app ID. Claude can lead a person through this in a chat. */
export const SETUP_STEPS = [
  'This extension is not set up yet. Microsoft lets a program into a mailbox only when it has an app ID, and every person or company makes their own. That takes about five minutes and has to be done once. Lead the person through these steps, one at a time, and wait after each one:',
  `1. Open ${REGISTRATIONS} (the page "App registrations" of Microsoft), sign in and press "New registration". With a company account this may need the IT department: ${COMPANY_LINK}`,
  '2. Name: anything, for example "Outlook attachments for Claude". Supported account types: "Any Entra ID Tenant + Personal Microsoft accounts". If the form has a field "Redirect URI", choose "Public client/native (mobile & desktop)" there and type http://localhost. Press "Register".',
  '3. Only if the form had no such field: open "Authentication", press "Add Redirect URI", choose "Mobile and desktop applications", type http://localhost and press "Configure".',
  '4. Open "Overview" and copy the "Application (client) ID", 36 characters. It is not a password, so the person can paste it into this chat.',
  'Then call begin_auth with that ID as appId. It is kept for the next time.',
  `The same guide with more help, also for personal accounts that see an error on the first page: ${GUIDE_LINK}`,
].join('\n');

const FIX_REDIRECT =
  'the app registration lacks the address of this computer. In https://entra.microsoft.com open the app, then "Authentication", add a redirect URI of the kind "Mobile and desktop applications" with the value http://localhost. Or call begin_auth with method "code", which does not need it.';
const FIX_ADMIN = `the company allows this only after its IT administrator has approved the app. What to send them: ${COMPANY_LINK}`;
const FIX_TENANT =
  'the app registration does not accept this kind of account. If the app belongs to one company, put its "Directory (tenant) ID" into the setting "Tenant". Otherwise set its supported account types to "Any Entra ID Tenant + Personal Microsoft accounts".';
const FIX_RULES = 'a security rule of the company blocks this sign-in. Try begin_auth with method "browser"; if that is blocked as well, only the IT department can help.';

// Numbers from https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes
const BY_NUMBER = {
  50011: FIX_REDIRECT,
  500113: FIX_REDIRECT,
  900971: FIX_REDIRECT,
  7000218: 'the app registration does not allow sign-in from a computer program. In https://entra.microsoft.com open the app, then "Authentication", and switch "Allow public client flows" on.',
  700016: 'Microsoft does not know this app ID for this account. Check that it is the "Application (client) ID", complete and from the right app. If the app belongs to one company, its "Directory (tenant) ID" has to stand in the setting "Tenant".',
  50194: FIX_TENANT,
  50020: FIX_TENANT,
  9002332: FIX_TENANT,
  90002: 'the "Tenant" in the settings does not exist. Most people use the word common there.',
  65001: 'nobody has agreed to the permissions yet. Call begin_auth again and accept the page that asks for them.',
  65004: 'the permissions were declined. Call begin_auth again and accept them to use the mailbox here.',
  90094: FIX_ADMIN,
  50105: FIX_ADMIN,
  53000: FIX_RULES,
  53001: FIX_RULES,
  53003: FIX_RULES,
  530035: FIX_RULES,
  50057: 'this Microsoft account is disabled.',
};

/** The AADSTS number of an error, if it has one. */
export const errorNumber = (error) => /AADSTS(\d{5,7})/.exec(`${error?.errorMessage ?? ''} ${error?.message ?? ''}`)?.[1] ?? '';

const OFFLINE = new Set(['network_error', 'no_network_connectivity', 'endpoints_resolution_error']);
export const isOffline = (error) => OFFLINE.has(error?.errorCode);

/** Why a sign-in did not work and what to do, as one sentence. Never the text of the error itself. */
export function explainSignInError(error) {
  if (isOffline(error)) return 'The sign-in page of Microsoft could not be reached. Check the internet connection and try again.';
  const number = errorNumber(error);
  if (BY_NUMBER[number]) return `The sign-in did not work: ${BY_NUMBER[number]} (Microsoft calls this AADSTS${number}.)`;
  const code = String(error?.errorCode ?? '');
  if (/expired|timeout|timed_out/i.test(code) || number === '70019') return 'The sign-in was not finished in time. Call begin_auth to start again.';
  if (/declined|access_denied|cancel/i.test(code)) return 'The sign-in was cancelled or the permissions were declined. Call begin_auth to try again.';
  return `The sign-in did not work${number ? ` (AADSTS${number})` : ''}. Call begin_auth to try again. Help: ${TROUBLE_LINK}`;
}

const page = (title, text) =>
  `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>${title}</title>` +
  '<style>body{font:18px/1.5 system-ui,sans-serif;margin:18vh auto;max-width:28em;padding:0 1.2em;text-align:center;color:#1f2933;background:#fff}@media(prefers-color-scheme:dark){body{color:#e4e7eb;background:#1f2933}}</style></head>' +
  `<body><h1>${title}</h1><p>${text}</p></body></html>`;

export const DONE_PAGE = page('You are signed in', 'You can close this page and go back to Claude.');
export const FAILED_PAGE = page('The sign-in did not work', 'Go back to Claude and ask what went wrong.');
