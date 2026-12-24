// The message of a ParseError is shown to the user as is. Never put library
// messages, file contents, paths or names of other files into it.

export const PARSE_ERROR_CODES = Object.freeze([
  'too_large',
  'timeout',
  'memory',
  'encrypted',
  'wrong_password',
  'corrupt',
  'unsupported',
  'not_found',
  'bad_request',
  'aborted',
  'internal',
]);

export class ParseError extends Error {
  /**
   * @param {string} code one of PARSE_ERROR_CODES
   * @param {string} message plain sentence that is safe to show to the user
   */
  constructor(code, message) {
    super(message);
    this.name = 'ParseError';
    this.code = PARSE_ERROR_CODES.includes(code) ? code : 'internal';
  }
}

/**
 * Where an unexpected error came from: our own file, the line, the type of error.
 * Never its message, which can quote the document.
 */
export function faultPlace(error) {
  // In the packed extension the readers lie in a folder of their own.
  const found = /\/(?:src\/parse|reader)\/([A-Za-z0-9/_-]{1,40}\.js):(\d{1,6})/.exec(String(error?.stack ?? ''));
  return {
    file: found ? found[1] : 'unknown',
    line: found ? Number(found[2]) : 0,
    type: /^[A-Za-z]{1,40}$/.test(error?.name) ? error.name : 'Error',
  };
}
