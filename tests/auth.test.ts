import { describe, it, expect, vi, beforeEach, afterEach } from "vitest";
import * as fs from "fs/promises";
import * as path from "path";

const required = ["drive", "spreadsheets", "documents"].map(
  name => "https://www.googleapis.com/auth/" + name,
);

vi.mock("fs/promises");
vi.mock("@google-cloud/local-auth");
vi.mock("googleapis", () => ({
  google: {
    auth: {
      fromJSON: vi.fn(),
    },
  },
}));

describe("loadCredentials", () => {
  beforeEach(() => {
    vi.resetModules();
    delete process.env.GDRIVE_CREDENTIALS_PATH;
    delete process.env.GDRIVE_OAUTH_PATH;
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("reads from default path relative to project root, not cwd", async () => {
    const mockCreds = {
      type: "authorized_user",
      client_id: "id",
      client_secret: "secret",
      refresh_token: "token",
    };
    vi.mocked(fs.readFile).mockResolvedValue(JSON.stringify(mockCreds));

    const { google } = await import("googleapis");
    const mockClient = { credentials: {} };
    vi.mocked(google.auth.fromJSON).mockReturnValue(mockClient as any);

    const { loadCredentials } = await import("../src/auth.js");
    const result = await loadCredentials();

    const calledPath = vi.mocked(fs.readFile).mock.calls[0][0] as string;
    expect(path.isAbsolute(calledPath)).toBe(true);
    expect(calledPath).toMatch(/credentials[/\\].gdrive-server-credentials\.json$/);
    expect(result).toBe(mockClient);
  });

  it("reads from GDRIVE_CREDENTIALS_PATH env var", async () => {
    process.env.GDRIVE_CREDENTIALS_PATH = "/custom/creds.json";

    const mockCreds = {
      type: "authorized_user",
      client_id: "id",
      client_secret: "secret",
      refresh_token: "token",
    };
    vi.mocked(fs.readFile).mockResolvedValue(JSON.stringify(mockCreds));

    const { google } = await import("googleapis");
    const mockClient = { credentials: {} };
    vi.mocked(google.auth.fromJSON).mockReturnValue(mockClient as any);

    const { loadCredentials } = await import("../src/auth.js");
    const result = await loadCredentials();

    expect(fs.readFile).toHaveBeenCalledWith("/custom/creds.json", "utf-8");
    expect(result).toBe(mockClient);
  });

  it("throws a helpful error when credentials file is missing", async () => {
    vi.mocked(fs.readFile).mockRejectedValue(new Error("ENOENT"));

    const { loadCredentials } = await import("../src/auth.js");

    await expect(loadCredentials()).rejects.toThrow(/No saved credentials/);
    await expect(loadCredentials()).rejects.toThrow(/gdrive-mcp auth/);
  });
});

describe("hasCurrentAccess", () => {
  const saved = { type: "authorized_user", client_id: "id", client_secret: "s", refresh_token: "rt" };
  beforeEach(() => {
    vi.resetModules();
    vi.resetAllMocks();
    vi.mocked(fs.readFile).mockResolvedValueOnce(JSON.stringify(saved));
  });

  it("checks the saved token with Google even when the original client file is missing", async () => {
    vi.mocked(fs.readFile).mockRejectedValueOnce(Object.assign(new Error(), { code: "ENOENT" }));
    const { google } = await import("googleapis");
    const getTokenInfo = vi.fn().mockResolvedValue({ scopes: required });
    vi.mocked(google.auth.fromJSON).mockReturnValue({
      credentials: {}, getAccessToken: async () => ({ token: "valid" }), getTokenInfo,
    } as any);
    const { hasCurrentAccess } = await import("../src/auth.js");
    expect(await hasCurrentAccess()).toBe(true);
    expect(getTokenInfo).toHaveBeenCalledWith("valid");
  });

  it("does not reuse a different OAuth client", async () => {
    vi.mocked(fs.readFile).mockResolvedValueOnce('{"installed":{"client_id":"other"}}');
    const { google } = await import("googleapis");
    const { hasCurrentAccess } = await import("../src/auth.js");
    expect(await hasCurrentAccess()).toBe(false);
    expect(google.auth.fromJSON).not.toHaveBeenCalled();
  });

  it.each(["revoked", "missing Drive"])("requires sign-in for %s access", async (reason) => {
    vi.mocked(fs.readFile).mockResolvedValueOnce('{"installed":{"client_id":"id"}}');
    const { google } = await import("googleapis");
    vi.mocked(google.auth.fromJSON).mockReturnValue({
      credentials: {},
      getAccessToken: async () => {
        if (reason === "revoked") throw new Error("revoked");
        return { token: "valid" };
      },
      getTokenInfo: async () => ({ scopes: required.slice(1) }),
    } as any);
    const { hasCurrentAccess } = await import("../src/auth.js");
    expect(await hasCurrentAccess()).toBe(false);
  });
});

describe("runAuthFlow", () => {
  beforeEach(() => {
    vi.resetModules();
    delete process.env.GDRIVE_CREDENTIALS_PATH;
    delete process.env.GDRIVE_OAUTH_PATH;
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("throws when no refresh token is returned", async () => {
    const { authenticate } = await import("@google-cloud/local-auth");
    vi.mocked(authenticate).mockResolvedValue({
      credentials: { access_token: "at" },
    } as any);
    vi.mocked(fs.access).mockResolvedValue(undefined);

    const { runAuthFlow } = await import("../src/auth.js");

    await expect(runAuthFlow()).rejects.toThrow(/No refresh token/);
    await expect(runAuthFlow()).rejects.toThrow(/myaccount.google.com/);
  });

  it("preserves the saved sign-in when newly granted access omits Drive", async () => {
    const { authenticate } = await import("@google-cloud/local-auth");
    vi.mocked(authenticate).mockResolvedValue({
      credentials: { refresh_token: "rt", scope: required.slice(1).join(" ") },
    } as any);
    vi.mocked(fs.access).mockResolvedValue(undefined);
    vi.mocked(fs.writeFile).mockClear();
    const { runAuthFlow } = await import("../src/auth.js");
    await expect(runAuthFlow()).rejects.toThrow("https://www.googleapis.com/auth/drive");
    expect(fs.writeFile).not.toHaveBeenCalled();
  });

  it("requests drive, spreadsheets, and documents scopes", async () => {
    const { authenticate } = await import("@google-cloud/local-auth");
    vi.mocked(authenticate).mockResolvedValue({
      credentials: { access_token: "at", refresh_token: "rt", scope: required.join(" ") },
    } as any);
    vi.mocked(fs.access).mockResolvedValue(undefined);
    vi.mocked(fs.readFile).mockResolvedValue(
      '{"installed":{"client_id":"id","client_secret":"s"}}',
    );
    vi.mocked(fs.mkdir).mockResolvedValue(undefined as any);
    vi.mocked(fs.writeFile).mockResolvedValue(undefined);

    const { runAuthFlow } = await import("../src/auth.js");
    await runAuthFlow();

    expect(fs.writeFile).toHaveBeenCalledWith(expect.any(String), expect.any(String), { mode: 0o600 });
    expect(authenticate).toHaveBeenCalledWith(
      expect.objectContaining({
        scopes: [
          "https://www.googleapis.com/auth/drive",
          "https://www.googleapis.com/auth/spreadsheets",
          "https://www.googleapis.com/auth/documents",
        ],
      }),
    );
  });
});
