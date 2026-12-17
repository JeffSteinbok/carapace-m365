# Agent instructions

- Send every change through a pull request. Never push directly to `main`, including force pushes.
- Never bypass branch protection or rulesets, or ask anyone to bypass them. Never use an admin merge or `--admin`.
- Wait for all required checks to pass before merging. Never enable auto-merge to skip the wait.
- Never commit secrets or tokens.

Change the version in `package.json` only through a normal pull request. After it merges, the manually triggered Release workflow on `main` runs CI and drafts a GitHub release for that version. Publishing the release triggers the npm publish workflow.

For local checks, use Node.js 24 and run `npm install`, `npm run build`, then `npm test`.
