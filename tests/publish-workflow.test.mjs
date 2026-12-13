import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";

const workflow = readFileSync(".github/workflows/publish.yml", "utf8");
const publish = workflow.split("\n  dispatch-clawhub:")[0].split("        id: publish")[1];
const dispatch = workflow.split("\n  dispatch-clawhub:")[1].split("\n  clawhub:")[0];
const clawhub = workflow.split("\n  clawhub:")[1];
const sha = "a".repeat(40);
const repo = "JeffSteinbok/carapace-m365";
const tag = "v1.7.0";
const ref = `refs/tags/${tag}`;
const digest = (algorithm) => createHash(algorithm).update("npm bytes").digest("hex");

const artifact = {
  package: { name: "carapace-m365" }, version: "1.7.0",
  artifact: { kind: "npm-pack", sha256: digest("sha256") },
};

// Execute the actual inline Bash with local doubles. No network, credentials or real sleeps.
function run(job, env = {}) {
  const temp = mkdtempSync(join(tmpdir(), "publish-fixture-"));
  const output = join(temp, "output");
  writeFileSync(output, "");
  const script = job.split("        run: |\n")[1].replace(/^          /gm, "");
  const statement = {
    subject: [{ name: "pkg:npm/carapace-m365@1.7.0", digest: { sha512: digest("sha512") } }],
    predicate: { buildDefinition: { resolvedDependencies: [
      { uri: `git+https://github.com/${repo}@${ref}`, digest: { gitCommit: sha } },
    ] } },
  };
  const bundle = { dsseEnvelope: { payload: Buffer.from(JSON.stringify(statement)).toString("base64") } };
  const fixtures = `
    gh() {
      echo "gh $*" >&2
      case "$*" in
        "release view "*) echo "$DRAFT" ;;
        *"/compare/"*) echo "$BASE" ;;
        *"/commits/"*) echo "$COMMIT" ;;
        *"/dispatches "*) return "$DISPATCH_STATUS" ;;
        *) return 2 ;;
      esac
    }
    npm() {
      echo "npm $*" >&2
      case "$1" in
        view) echo "$VIEW_RESULT"; return "$VIEW_STATUS" ;;
        exec) return "$SIGNATURE_STATUS" ;;
        install|publish) return 0 ;;
        *) return 2 ;;
      esac
    }
    clawhub() {
      echo "clawhub $*" >&2
      [[ "$(cat "$3")" == "npm bytes" ]] || exit 2
      return "$SUBMIT_STATUS"
    }
    sleep() { echo "sleep $1" >&2; SECONDS=0; }
    curl() {
      local out url
      while [[ $# -gt 0 ]]; do
        case "$1" in -o) shift; out="$1";; https:*) url="$1";; esac
        shift
      done
      if [[ "$url" == *"registry.npmjs.org/"* ]]; then
        echo "read $url" >&2
        local visible="$NPM_VISIBLE_AFTER"
        if [[ "$url" == *"/attestations/"* ]]; then visible="$ATTEST_VISIBLE_AFTER"; fi
        if [[ "\${url##*=}" -lt "$visible" ]]; then
          echo "$NPM_STATUS"
          return 0
        fi
        echo 200
      fi
      case "$url" in
        *"/attestations/"*) echo "$ATTESTATIONS" > "$out" ;;
        *"registry.npmjs.org/"*) printf %s "$NPM_BYTES" > "$out" ;;
        *"/artifact/download?"*) printf %s "$PUBLIC_BYTES" > "$out" ;;
        *"/artifact?"*)
          if [[ "\${url##*=}" -lt "$VISIBLE_AFTER" ]]; then
            echo "$MISSING" > "$out"
            echo "$STATUS"
          else
            echo "$ARTIFACT" > "$out"
            echo 200
          fi ;;
        *) return 2 ;;
      esac
    }
  `;
  try {
    const result = spawnSync("bash", ["-e", "-c", fixtures + script], {
      cwd: temp, encoding: "utf8", timeout: 5000,
      env: {
        PATH: process.env.PATH, GITHUB_OUTPUT: output, RUNNER_TEMP: temp, GITHUB_STEP_SUMMARY: "/dev/null",
        GITHUB_REPOSITORY: repo, GITHUB_REF: ref, GITHUB_SHA: sha, PUBLISHED_SHA: sha,
        RELEASE_TAG: tag, RELEASE_TAG_PATTERN: workflow.match(/RELEASE_TAG_PATTERN: '(.+)'/)[1],
        GITHUB_RUN_ID: "123", GITHUB_RUN_ATTEMPT: "1", COMMIT: sha, BASE: sha, DRAFT: "false",
        SIGNATURE_STATUS: "0", SUBMIT_STATUS: "0", DISPATCH_STATUS: "0",
        NPM_STATUS: "404", ATTEST_VISIBLE_AFTER: "1",
        NPM_VISIBLE_AFTER: "2", NPM_BYTES: "npm bytes", PUBLIC_BYTES: "npm bytes", ARTIFACT: JSON.stringify(artifact),
        VISIBLE_AFTER: "2", STATUS: "404", MISSING: "Version not found",
        ATTESTATIONS: JSON.stringify({ attestations: [{ predicateType: "https://slsa.dev/provenance/v1", bundle }] }),
        ...env,
      },
    });
    if (result.error) throw result.error;
    return { status: result.status, log: result.stdout + result.stderr + readFileSync(output, "utf8") };
  } finally {
    rmSync(temp, { recursive: true, force: true });
  }
}

describe("npm publication", () => {
  it.each([
    ["0", '"1.7.0"', 0, false],
    ["1", '{"error":{"code":"E404"}}', 0, true],
    ["1", '{"error":{"code":"E503"}}', 1, false],
    ["0", '"1.6.0"', 1, false],
  ])("handles npm view returning %s and %s", (VIEW_STATUS, VIEW_RESULT, expected, submits) => {
    const { status, log } = run(publish, { VIEW_STATUS, VIEW_RESULT, CHANNEL: "latest" });
    expect(status, log).toBe(expected);
    expect(log).toContain("npm view carapace-m365@1.7.0 version --json");
    expect(log.includes("npm publish")).toBe(submits);
    expect(log.includes(`commit=${sha}`)).toBe(expected === 0);
  });
});

describe("release dispatch", () => {
  it("isolates Actions write and cannot recurse or republish npm", () => {
    expect(workflow.match(/actions: write/g)).toHaveLength(1);
    expect(workflow).toContain("npm:\n    if: github.event_name == 'release'");
    expect(dispatch).toContain("needs: npm");
    expect(dispatch).toContain("github.event_name == 'release'");
    expect(dispatch).toContain("!github.event.release.prerelease");
    expect(dispatch).toContain("needs.npm.result == 'success'");
    expect(dispatch).toContain("permissions:\n      actions: write\n    runs-on:");
    expect(dispatch).not.toMatch(/uses:|id-token|checkout/);
    expect(clawhub).toContain("if: github.event_name == 'workflow_dispatch'");
    expect(clawhub).toContain("group: clawhub-${{ github.ref }}");
    expect(clawhub).not.toContain("npm publish");
    const { status, log } = run(dispatch);
    expect(status).toBe(0);
    expect(log).toContain("actions/workflows/publish.yml/dispatches");
    expect(log).toContain(`ref=${tag} -f inputs[release-tag]=${tag} -f inputs[release-sha]=${sha}`);
    expect(run(dispatch, { DISPATCH_STATUS: "1" }).status).toBe(1);
  });

  it.each([{ GITHUB_REF: "refs/heads/main" }, { PUBLISHED_SHA: "b".repeat(40) },
    { RELEASE_TAG: "v1.7.0-rc.1", GITHUB_REF: "refs/tags/v1.7.0-rc.1" }])("rejects %o", (env) => {
    const { status, log } = run(dispatch, env);
    expect(status).toBe(1);
    expect(log).not.toContain("gh api");
  });
});

describe("ClawHub verification and retries", () => {
  it("retries only missing attestations on a ClawHub rerun", () => {
    const { status, log } = run(clawhub, {
      GITHUB_RUN_ATTEMPT: "2", NPM_VISIBLE_AFTER: "1", ATTEST_VISIBLE_AFTER: "9",
    });
    expect(status, log).toBe(0);
    expect(log.match(/tgz\?run=123&attempt=2/g)).toHaveLength(1);
    expect(log.match(/\/attestations\/.*attempt=2&read=/g)).toHaveLength(9);
    expect(log).toContain("sigstore verify");
    expect(log).not.toContain("npm publish");
    expect(log.match(/clawhub package publish/g)).toHaveLength(1);
  });

  it.each([["404", 13], ["403", 1]])("bounds npm reads on HTTP %s", (NPM_STATUS, reads) => {
    const { status, log } = run(clawhub, { NPM_STATUS, NPM_VISIBLE_AFTER: "99" });
    expect(status).toBe(1);
    expect(log.match(/tgz\?run=/g)).toHaveLength(reads);
    const waits = [...log.matchAll(/sleep (\d+)/g)].map(m => Number(m[1]));
    expect(waits.reduce((a, b) => a + b, 0)).toBe(NPM_STATUS === "404" ? 600 : 0);
    expect(log).not.toContain("clawhub package publish");
  });

  it.each(["0", "1"])("submits once even on ambiguous exit %s and waits for public bytes", (SUBMIT_STATUS) => {
    const { status, log } = run(clawhub, { SUBMIT_STATUS, EXPECTED_SHA: sha });
    expect(status, log).toBe(0);
    expect(log).toContain(`--certificate-identity-uri https://github.com/${repo}/.github/workflows/publish.yml@${ref}`);
    expect(log).toContain("--certificate-issuer https://token.actions.githubusercontent.com");
    expect(log.match(/clawhub package publish/g)).toHaveLength(1);
    expect(log).toContain(`--source-repo ${repo} --source-commit ${sha} --source-ref ${ref} --tags latest`);
    expect(log).not.toContain("--wait");
    expect(log).toContain("Verified public");
  });

  it("verifies an already public release before installing or invoking ClawHub", () => {
    const { status, log } = run(clawhub, { VISIBLE_AFTER: "0" });
    expect(status, log).toBe(0);
    expect(log).toContain("sigstore verify");
    expect(log).not.toMatch(/npm install|clawhub package publish/);
  });

  it.each([
    { DRAFT: "true" }, { GITHUB_REF: "refs/heads/main" }, { COMMIT: "b".repeat(40) },
    { EXPECTED_SHA: "b".repeat(40) }, { BASE: "b".repeat(40) },
    { SIGNATURE_STATUS: "1" }, { ATTESTATIONS: "{}" }, { NPM_BYTES: "tampered" },
    { GITHUB_SHA: "b".repeat(40), COMMIT: "b".repeat(40), BASE: "b".repeat(40) },
    { STATUS: "503" }, { MISSING: "Package not found" },
    { VISIBLE_AFTER: "0", ARTIFACT: JSON.stringify({ ...artifact, version: "1.6.0" }) },
    { VISIBLE_AFTER: "0", ARTIFACT: JSON.stringify({ ...artifact, artifact: { kind: "npm-pack", sha256: digest("sha1") } }) },
    { VISIBLE_AFTER: "0", ARTIFACT: "{}" }, { VISIBLE_AFTER: "0", PUBLIC_BYTES: "tampered" },
  ])("fails before submission on %o", (env) => {
    const { status, log } = run(clawhub, env);
    expect(status).toBe(1);
    expect(log).not.toContain("clawhub package publish");
  });

  it.each([{ VISIBLE_AFTER: "100" }, { PUBLIC_BYTES: "tampered" }])("fails after one submission on %o", (env) => {
    const { status, log } = run(clawhub, env);
    expect(status).toBe(1);
    expect(log.match(/clawhub package publish/g)).toHaveLength(1);
  });
});
