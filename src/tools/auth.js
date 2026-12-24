import * as z from 'zod/v4';
import { REPO_URL } from '../config.js';
import { COMPANY_LINK, REGISTRATIONS, SETUP_STEPS, TROUBLE_LINK } from '../auth/messages.js';
import { formatSize, lines, oneLine } from '../text.js';
import { describeUpdate } from '../update.js';

// Setting up, signing in and out, and finding faults.

const PAGE_ERRORS =
  'If the page shows an error, ask the person for the number that starts with AADSTS. ' +
  `50011 or 500113: the redirect URI http://localhost is missing in the app; help the person to add it in ${REGISTRATIONS} under "Authentication". ` +
  `"Need admin approval", "Approval required" or 90094: the IT department has to approve the app (${COMPANY_LINK}). Others: ${TROUBLE_LINK}`;

/** The sign-in in words, for the person and for Claude. */
export function describeSignIn(status) {
  switch (status.state) {
    case 'not_set_up':
      return lines('Signed in: no', SETUP_STEPS);
    case 'signed_in':
      return lines('Signed in: yes', `Microsoft 365 account: ${oneLine(status.account, 254) || '(name unknown)'}`, 'The mailbox of this account can be used now. To use another account, call sign_out and then begin_auth.');
    case 'waiting':
      return status.method === 'code'
        ? lines(
            'Signed in: not yet',
            'Please complete the Microsoft 365 sign-in now.',
            `Open URL: ${status.link}${status.opened ? ' (a browser window with this page was opened)' : ''}`,
            `Enter code: ${status.code}`,
            `The code works for ${status.minutesLeft} more minutes. When the person has finished, call auth_status.`
          )
        : lines(
            'Signed in: not yet',
            status.opened
              ? 'The sign-in page of Microsoft was opened in the browser of this computer. The person signs in there and agrees to the permissions.'
              : 'The person has to open this link on this computer, sign in and agree to the permissions.',
            `${status.opened ? 'If no page is open' : 'Open URL'}: ${status.link}`,
            'When the person has finished, call auth_status.',
            PAGE_ERRORS
          );
    case 'offline':
      return lines('Signed in: unknown', 'Microsoft 365 could not be reached. Check the internet connection and try again.');
    default:
      return lines('Signed in: no', status.problem || 'Call begin_auth to start the Microsoft sign-in.');
  }
}

export function addAuthTools(tool, { config, session, log, version, fetchImpl }) {
  tool(
    'health_check',
    {
      title: 'Check the extension',
      description:
        'Tells whether this extension works on this computer: its version, whether somebody is signed in to Microsoft 365, what the settings allow, whether a setting is wrong, and which steps went wrong lately. ' +
        'Use it when something does not work or when the person asks about the extension itself. To see only the sign-in, use auth_status. It reads no emails.',
      annotations: { title: 'Check the extension', readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: true },
      inputSchema: z.object({
        checkForUpdate: z.boolean().default(false).describe('Also ask github.com whether a newer version of this extension exists'),
      }),
    },
    async ({ checkForUpdate }) => {
      const failed = log.problems();
      const [status, update] = await Promise.all([session.status(), checkForUpdate ? describeUpdate(version, fetchImpl) : '']);
      return lines(
        `Outlook attachments extension, version ${version}. It runs on this computer.`,
        describeSignIn(status),
        config.readOnly ? 'Allowed: reading only.' : `Allowed: reading, saving drafts and sending, with files of up to ${formatSize(config.maxSendBytes)} together.`,
        config.sendFolders.length ? `Files can be attached from: ${config.sendFolders.join(', ')}` : '',
        ...config.problems.map((problem) => `Problem in the settings: ${problem}`),
        ...(failed.length ? ['The last steps that went wrong, for a problem report (nothing private in them):', ...failed.map((line) => `- ${line}`)] : []),
        update,
        `Help: ${REPO_URL}#readme`
      );
    }
  );

  tool(
    'begin_auth',
    {
      title: 'Sign in to Microsoft 365',
      description:
        'Starts the Microsoft sign-in that every other tool here needs. It opens the sign-in page of Microsoft in the browser and waits up to 45 seconds for the person, or it returns a link, or a link with a short code to enter on any device. ' +
        'The password is typed only on the page of Microsoft. The sign-in is kept on this computer, so it is normally needed once. If somebody is signed in already, it says so and changes nothing; to change the account, call sign_out first. ' +
        'If the extension has no app ID yet, it returns the steps to get one: go through them with the person, then call this again with appId.',
      annotations: { title: 'Sign in to Microsoft 365', readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
      inputSchema: z.object({
        method: z
          .enum(['browser', 'code', 'device_code'])
          .optional()
          .describe('Leave out to use the way that fits. "browser": a page on this computer. "code": a link and a code, for when no browser can open here or the browser way fails'),
        appId: z
          .string()
          .max(100)
          .optional()
          .describe('Application (client) ID from Microsoft Entra, 36 characters. Only for the first setup, when the person gives it in the chat'),
        tenantId: z
          .string()
          .max(260)
          .optional()
          .describe('Directory (tenant) ID of a company. Only together with an app ID that belongs to one company, for example when an IT department has sent both'),
      }),
    },
    async ({ method, appId, tenantId }) => {
      if (!appId && !session.hasAppId()) return describeSignIn({ state: 'not_set_up' });
      await session.begin({ method: method === 'device_code' ? 'code' : method, appId, tenantId });
      // A page that was opened comes back by itself. A link or a code has to be shown to the person first.
      const { method: way, opened } = await session.status();
      if (way === 'browser' && opened) await session.wait(45_000);
      return describeSignIn(await session.status());
    }
  );

  tool(
    'auth_status',
    {
      title: 'Check the sign-in',
      description:
        'Tells whether somebody is signed in to Microsoft 365 and with which account. While a sign-in is under way it waits up to 20 seconds for it to finish, so call it after the person says that they are done. It does not start a sign-in; that is begin_auth.',
      annotations: { title: 'Check the sign-in', readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
      inputSchema: z.object({}),
    },
    async () => {
      await session.wait(20_000);
      return describeSignIn(await session.status());
    }
  );

  tool(
    'sign_out',
    {
      title: 'Sign out',
      description:
        'Removes the saved Microsoft sign-in from this computer. After that this extension cannot reach the mailbox until begin_auth is called again. Emails, drafts and files stay as they are. Use it when the person wants to change the account or stop using the extension.',
      annotations: { title: 'Sign out', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
      inputSchema: z.object({}),
    },
    async () => {
      await session.signOut();
      return lines(
        'Signed out. The saved sign-in was removed from this computer.',
        `To take the permission back at Microsoft as well: delete the app at ${REGISTRATIONS}, or ask the IT department if they made it. Personal accounts can also remove it at https://account.live.com/consent/Manage`
      );
    }
  );
}
