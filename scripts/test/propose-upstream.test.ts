import { execFileSync, spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, onTestFinished, test } from "vitest";

function setup() {
  const cwd = mkdtempSync(join(tmpdir(), "test-updater-"));
  onTestFinished(() => rmSync(cwd, { recursive: true }));
  const digest = "b".repeat(64);
  const branch = "codex/upstream-" + digest;
  const env = {
    PATH: cwd + ":" + process.env.PATH, HOME: cwd, GIT_CONFIG_NOSYSTEM: "1",
    GIT_ALLOW_PROTOCOL: "file", DIGEST: digest, SCOPES: "matched", CATALOG: "matched", GITHUB_RUN_ID: "1",
    GITHUB_SERVER_URL: "https://example.invalid", GITHUB_REPOSITORY: "test/example",
  };
  const git = (...args: string[]) => execFileSync("git", args, {
    cwd, env, encoding: "utf8", stdio: "pipe",
  }).trim();
  const propose = (overrides: Record<string, string> = {}) => spawnSync("bash", [join(import.meta.dirname, "../propose-upstream.sh")],
    { cwd, env: { ...env, FAIL_CREATE: "0", ...overrides }, encoding: "utf8" });
  writeFileSync(join(cwd, "gh"), `#!/bin/sh
set -eu
case "$*" in
  "pr list "*) echo 0;;
  "pr create "*)
    while [ "$1" != --body ]; do shift; done
    echo "$2"
    exit "$FAIL_CREATE";;
  *) exit 2;;
esac
`, { mode: 0o700 });
  git("init", "-b", "main");
  git("config", "user.name", "Fixture");
  git("config", "user.email", "test@example.invalid");
  git("init", "--bare", "local.git");
  git("remote", "add", "origin", join(cwd, "local.git"));
  mkdirSync(join(cwd, "infra"));
  writeFileSync(join(cwd, "infra/main.bicep"), "param upstreamDigest string = '" + "a".repeat(64) + "'\n");
  git("add", "infra/main.bicep");
  git("commit", "-m", "fixture");
  git("push", "origin", "main");
  return { cwd, branch, digest, git, propose };
}

test("the proposal reports tool catalog drift even when the scope union matches", () => {
  const { propose } = setup();
  const result = propose({ CATALOG: "drift" });
  expect(result.status).toBe(0);
  expect(result.stdout).toContain("match the reviewed scope union");
  expect(result.stdout).toContain("Tool catalog drift");
  expect(result.stdout).toContain("infra/m365-permissions.json");
});

test("the proposal rejects missing catalog results before pushing", () => {
  const { propose, git } = setup();
  expect(propose({ CATALOG: "" }).status).not.toBe(0);
  expect(git("branch", "--show-current")).toBe("main");
});

test("the updater reuses a stranded digest change and refuses a conflicting branch", () => {
  const { cwd, branch, digest, git, propose } = setup();
  expect(propose({ FAIL_CREATE: "1" }).status).toBe(1);
  const stranded = git("rev-parse", "origin/" + branch);
  expect(git("show", stranded + ":infra/main.bicep")).toBe("param upstreamDigest string = '" + digest + "'");
  git("switch", "main");
  git("commit", "--allow-empty", "-m", "unrelated change");
  git("switch", "--detach");
  expect(propose().status).toBe(0);
  expect(git("rev-parse", "origin/" + branch)).toBe(stranded);
  git("switch", branch);
  writeFileSync(join(cwd, "other.txt"), "unrelated");
  git("add", "other.txt");
  git("commit", "-m", "conflicting change");
  git("push", "origin", branch);
  git("switch", "main");
  const conflict = propose();
  expect(conflict.status).not.toBe(0);
  expect(conflict.stderr).toMatch(/conflict/i);
});
