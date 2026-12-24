// The connection to Microsoft's sign-in service, for Microsoft's own library. Left alone,
// the library waits for an answer without end, and when a person signs in with a code it
// does not say why Microsoft refused.

const NOT_YET = new Set(['authorization_pending', 'slow_down']);

const isAboutCode = (url, body) => /\/devicecode(\?|$)/.test(url) || /device_code/.test(new URLSearchParams(body).get('grant_type') ?? '');

/** @param {{ AuthError: Function, fetchImpl?: typeof fetch }} parts */
export function createNetwork({ AuthError, fetchImpl = (...args) => globalThis.fetch(...args) }) {
  async function send(method, url, { headers, body = '' } = {}, timeoutMs = 30_000) {
    const waitsForCode = method === 'POST' && isAboutCode(url, body);
    let answer;
    let response;
    try {
      response = await fetchImpl(url, { method, headers, redirect: 'error', signal: AbortSignal.timeout(timeoutMs), ...(method === 'POST' ? { body } : {}) });
      // Trouble at Microsoft says nothing about the sign-in. To the library it looks like no connection.
      if (response.status === 429 || response.status >= 500) throw new Error('busy');
      answer = await response.json();
    } catch (error) {
      // A short gap in the connection must not end the wait for a person who types a code.
      if (!waitsForCode || /\/devicecode(\?|$)/.test(url)) throw error;
      answer = { error: 'authorization_pending' };
    }
    if (waitsForCode && answer.error) {
      if (!NOT_YET.has(answer.error)) throw new AuthError(answer.error, '', `AADSTS${answer.error_codes?.[0] ?? ''}`);
      answer.error = 'authorization_pending';
    }
    return { status: response?.status ?? 400, headers: Object.fromEntries(response?.headers ?? []), body: answer };
  }

  return {
    sendGetRequestAsync: (url, options, timeoutMs) => send('GET', url, options, timeoutMs),
    sendPostRequestAsync: (url, options) => send('POST', url, options),
  };
}
