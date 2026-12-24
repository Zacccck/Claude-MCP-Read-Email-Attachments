/** An error whose message is written by us in plain words, so it is safe and useful to show. */
export class UserError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'UserError';
    this.code = code;
  }
}
