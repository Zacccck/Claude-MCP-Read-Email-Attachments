# Take part

The most useful things you can send are **a file that is read wrongly** and **a step of the setup where you got stuck**. [Open an issue](https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments/issues/new/choose).

- Never attach real emails or documents of your company; issues are public. Make a small file that shows the same problem.
- Security problems go [here](SECURITY.md), not into an issue.

## Code

Please open an issue before you write code, so that we can talk about it first. A pull request is a good way to show an idea. This is a small project with one maintainer: I may write the change in my own way and link to your pull request in [the list of changes](CHANGELOG.md).

What helps:

- Plain JavaScript for Node.js 22 or newer. No native modules, and no new package without a good reason.
- Messages in words that people understand who do not program.
- A test for every change, with invented data only. `npm test` and `npm run check` have to pass.

[How this project is maintained](docs/maintaining.md) explains the structure, the decisions, and what must not change.
