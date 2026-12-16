import { execFileSync, spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, onTestFinished, test } from "vitest";

test("the updater reuses a stranded digest change and refuses a conflicting branch", () => {
  const cwd = mkdtempSync(join(tmpdir(), "test-updater-"));
  onTestFinished(() => rmSync(cwd, { recursive: true }));
  const digest = "b".repeat(64);
  const branch = "codex/upstream-" + digest;
  const env = {
    PATH: cwd + ":" + process.env.PATH, HOME: cwd, GIT_CONFIG_NOSYSTEM: "1",
    GIT_ALLOW_PROTOCOL: "file", DIGEST: digest, SCOPES: "matched", GITHUB_RUN_ID: "1",
    GITHUB_SERVER_URL: "https://example.invalid", GITHUB_REPOSITORY: "test/example",
  };
  const git = (...args: string[]) => execFileSync("git", args, {
    cwd, env, encoding: "utf8", stdio: "pipe",
  }).trim();
  const propose = (fail = false) => spawnSync("bash", [join(import.meta.dirname, "../propose-upstream.sh")],
    { cwd, env: { ...env, FAIL_CREATE: fail ? "1" : "0" }, encoding: "utf8" });
  writeFileSync(join(cwd, "gh"), '#!/bin/sh\ncase "$*" in\n"pr list "*) echo 0;;\n"pr create "*) exit "$FAIL_CREATE";;\n*) exit 2;;\nesac\n', { mode: 0o700 });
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
  expect(propose(true).status).toBe(1);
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
