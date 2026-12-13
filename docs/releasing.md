# Releasing carapace-m365

1. Merge the reviewed version and changelog to `main`. Run **Release** on `main`, review the generated draft, then publish it. This authorizes the npm publication. The release commit must be reachable from `main`.
2. Check **Publish package** for the npm result. For a stable `vX.Y.Z` release, the dispatcher runs only after npm succeeds. Follow **Check ClawHub publication** in the job summary to the separate run. A successful dispatch only confirms that GitHub started that run. Prereleases stay manual on ClawHub.
3. Look for **Verified public** in the ClawHub run. It verifies the npm tarball against the signed SLSA subject, digest, tag, commit, issuer and workflow identity. It checks the public ClawHub version and SHA-256, then compares the downloaded tarball byte for byte with npm. Security checks can delay visibility. The workflow polls for about 30 minutes.

[ClawHub trusted publishing](https://github.com/openclaw/clawhub/blob/main/docs/publishing.md#trusted-publishing-for-packages) requires a `workflow_dispatch` identity. Only the dispatcher has [Actions write permission](https://docs.github.com/en/rest/actions/workflows#create-a-workflow-dispatch-event). It runs no checkout, build or package code. The separate OIDC jobs use the existing trusted publishers. No registry secrets are required.

## Retry ClawHub independently

The ClawHub run retries only a missing npm tarball or attestation (HTTP 404) for up to about ten minutes total. If that read times out, use **Re-run failed jobs** on the separate ClawHub run. This repeats verification and skips npm publication. If the release run itself failed, use **Re-run failed jobs** there to resume from the failed job.

Check the previous run and any ClawHub attempt ID first. A public 404 can mean a scan is pending. Wait for pending work to finish. Resolve blocked or failed scans with the publisher before resubmitting. For a mismatch, stop and investigate the tag, npm provenance and registry artifacts.

For a tag containing this workflow, run **Publish package** from that tag with the same `release-tag` input. Alternatively, from this repository, set `tag` to the published tag and run

```sh
gh workflow run publish.yml --ref "$tag" -f release-tag="$tag"
```

This skips npm publication and the dispatcher. Runs for one tag serialize. A matching public artifact succeeds without requesting ClawHub credentials. Only an explicit missing version permits submission. The CLI submits once and the workflow polls anonymously, including after an ambiguous submission error. Avoid rerunning the whole release.

## Historical v1.7.0

**No backfill is needed.** On December 12, 2026 Pacific time, [ClawHub's version record](https://clawhub.ai/api/v1/packages/carapace-m365/versions/1.7.0) credited [run 48949778218](https://github.com/JeffSteinbok/carapace-m365/actions/runs/48949778218). Both registries served identical tarballs. The old workflow reported a duplicate authorization after submission. The [CLI wait loop](https://github.com/openclaw/clawhub/blob/d7bc81d180afd2d399fae922925c08756a4de678/packages/clawhub/src/cli/commands/packages.ts#L1275-L1284) can refresh a publish token on a status 401, which conflicts with [single-use authorization](https://github.com/openclaw/clawhub/blob/d7bc81d180afd2d399fae922925c08756a4de678/convex/packagePublishTokens.ts#L11-L21). A failed wait can still leave a valid submission.

To recheck without publishing, run in Bash

```bash
set -eo pipefail
artifact=https://clawhub.ai/api/v1/packages/carapace-m365/versions/1.7.0/artifact
sha=4b663ed87237efb0c6972848ac09dd562d25b8188f9969e6233be7c1074aa3ec
curl -fsSL "$artifact" | jq -e --arg sha "$sha" '
  .package.name == "carapace-m365" and .version == "1.7.0" and .artifact.sha256 == $sha'
for url in https://registry.npmjs.org/carapace-m365/-/carapace-m365-1.7.0.tgz "$artifact/download"; do
  test "$(curl -fsSL "$url" | sha256sum | cut -d " " -f 1)" = "$sha"
done
```

If the publisher ever confirms the version is absent, eligible for submission and has no pending attempt, the independent command is `gh workflow run publish.yml --ref v1.7.0 -f release-tag=v1.7.0`. Confirm the tag still resolves to `0cf5cf1f8bcecc18ec77e9b81b33205b39978c76` first. That immutable tag runs the old workflow with `--wait` and no public preflight. Repeat the read-only checks after processing, even if the run failed. Never move the tag or substitute `main`.
