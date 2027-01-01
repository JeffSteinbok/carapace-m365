# Developing Carapace Microsoft 365

## Development

```powershell
npm install
npm run build
npm test
```

`npm test` covers the plugin, shared token manager, OneDrive tools, and token
broker. `npm run build` builds the shared auth package, plugin/CLI/adapter, and
standalone webhook service. The generated CLI uses the private operator
entry while the adapter uses the host entry. Build before testing to exercise
the latest CLI and [offline migration examples](docs/MIGRATION.md).

### Deploying a local build to OpenClaw

Install your local build as a packed, managed plugin instead of pointing
`plugins.load.paths` at this checkout (which drags the dev `node_modules`
into OpenClaw's update snapshots):

```bash
npm run deploy              # build → pack to out/m365.tgz → print install command
npm run deploy -- --install # same, then run the install command
```

The install command is `openclaw plugins install npm-pack:<repo>/out/m365.tgz --force`.
OpenClaw installs the pack into its managed plugin root along with the
package's production `dependencies`. What goes in the pack is controlled by
`"files"` in `package.json`; the deploy script lists the packed files and
refuses to deploy if `src/`, `tests/` or `node_modules/` end up in it.

The pack includes the plugin, bundled auth, generated CLI, migration validator and documentation. The token broker/webhook service (`services/m365-webhook`) and
`npm run login` are separate and keep running from this checkout; the
plugin reaches the broker over HTTP via `tokenBrokerUrl`.

## Releasing

Merge the version change in a PR, then run the **Release** workflow from
`main`. It runs CI and creates a draft GitHub release pointing at that commit.
Review the draft notes and publish the release to trigger **Publish package**.

See the [release guide](docs/releasing.md) for verification and recovery steps.
