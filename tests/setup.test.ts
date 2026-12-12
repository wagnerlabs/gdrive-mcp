import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";

const project = "example-drive-123456";
const consoleUrl = "https://console.cloud.google.com";
const json = JSON.stringify({
  installed: {
    client_id: "test-id", client_secret: "test-secret", project_id: project,
    redirect_uris: ["http://localhost"],
  },
});

let dir: string, source: string, dest: string, token: string;
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "gdrive-onboarding-"));
  source = join(dir, "client secret.json");
  dest = join(dir, "gcp-oauth.keys.json");
  token = join(dir, "token.json");
  writeFileSync(source, json);
});
afterEach(() => rmSync(dir, { recursive: true, force: true }));

// Feed the same prompts from a pipe. Never open a browser, install packages,
// contact Google, or touch the developer's credentials.
function run(answers: string[], action = "ensure_google_access", access = false) {
  const script = `
    source scripts/install.sh
    read_prompt() { read -r "$@"; }
    open_url() { echo "OPEN $1"; }
    node() {
      if [[ "$1" == "$REPO_ROOT/dist/index.js" ]]; then
        if [[ "$#" -eq 3 ]]; then echo CHECK; return ${access ? 0 : 1}; fi
        echo SIGN_IN
        return 0
      fi
      command node "$@"
    }
    read_manifest
    resolve_credential_paths
    ${action}
  `;
  return execFileSync("bash", ["-c", script], {
    encoding: "utf8", timeout: 10000, input: answers.join("\n") + "\n",
    env: { ...process.env, GDRIVE_OAUTH_PATH: dest, GDRIVE_CREDENTIALS_PATH: token },
    stdio: ["pipe", "pipe", "pipe"],
  });
}

describe("Google Cloud onboarding", () => {
  it.each([project, consoleUrl + "/welcome?authuser=1&project=" + project + "&hl=en#section"])(
    "uses an existing project from %s without opening project creation", input => {
      const output = run([input, "", "", "", source]);
      const links = Array.from(output.matchAll(/OPEN (https:\/\/\S+)/g), match => match[1]);
      expect(links).toHaveLength(5);
      expect(links.every(link => link.endsWith("?project=" + project))).toBe(true);
      expect(links[0]).toContain("drive.googleapis.com");
      expect(links.at(-1)).toContain("/auth/clients?");
      expect(output).not.toContain("projectcreate");
      expect(output).not.toContain("1. Click 'Get started'");
      expect(output).toContain("OAuth Overview shows metrics");
      expect(output).toContain("SIGN_IN");
    },
  );

  it("opens creation only on request and asks for the new ID before continuing", () => {
    const output = run(["new", "", project, "", "y", "", "", source]);
    expect(output.match(/OPEN .*projectcreate.*/g)).toEqual(["OPEN " + consoleUrl + "/projectcreate"]);
    expect(output).toContain("drive.googleapis.com?project=" + project);
    expect(output).toContain("1. Click 'Get started'");
  });

  it("reprompts for a missing or malformed ID without guessing a project", () => {
    const output = run(["", "My Project", "123456789012", consoleUrl + "/welcome",
      "https://example.org/?project=unrelated-1234", project], "ask_gcp_project install");
    expect(output).toContain("Using project ID " + project);
    expect(output).not.toContain("OPEN ");
  });

  it("imports a saved client privately and skips the entire Console walkthrough", () => {
    const output = run(["'" + source + "'"]);
    expect(output).not.toContain("OPEN ");
    expect(output).not.toContain("test-secret");
    expect(output).toContain("SIGN_IN");
    expect(readFileSync(dest, "utf8")).toBe(json);
    expect(statSync(dest).mode & 0o777).toBe(0o600);
    expect(readFileSync(source, "utf8")).toBe(json);
  });

  it("rejects a mismatched project or client type and retries with a valid file", () => {
    const wrong = join(dir, "wrong.json");
    const web = join(dir, "web.json");
    writeFileSync(wrong, json.replace(project, "different-project"));
    writeFileSync(web, json.replace("installed", "web"));
    const output = run([project, "", "", "", wrong, web, source]);
    expect(output).toContain("SIGN_IN");
    expect(readFileSync(dest, "utf8")).toBe(json);
  });

  it("skips the Console and interactive sign-in after a successful access check", () => {
    writeFileSync(token, "{}");
    const output = run([], "ensure_google_access", true);
    expect(output).toContain("CHECK");
    expect(output).not.toContain("OPEN ");
    expect(output).not.toContain("SIGN_IN");
  });

  it("reuses the installed client when saved access needs renewal", () => {
    writeFileSync(dest, json);
    writeFileSync(token, "{}");
    const output = run([]);
    expect(output).toContain("CHECK");
    expect(output).not.toContain("OPEN ");
    expect(output).toContain("SIGN_IN");
  });

  it("keeps upgrades on their existing-project path", () => {
    const output = run([""], "ask_gcp_project");
    expect(output).not.toContain("type 'new'");
    expect(output).not.toContain("OPEN ");
  });

  it("previews setup without authenticating or writing credentials", () => {
    const output = run([], "DRY_RUN=true; ensure_google_access");
    expect(output).toContain("[dry-run]");
    expect(output).not.toContain("SIGN_IN");
    expect(output).not.toContain("projectcreate");
    expect(existsSync(dest)).toBe(false);
  });
});
