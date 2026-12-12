import { authenticate } from "@google-cloud/local-auth";
import { google } from "googleapis";
import { OAuth2Client } from "google-auth-library";
import * as fs from "fs/promises";
import * as path from "path";
import { fileURLToPath } from "url";

const SCOPES = [
  "https://www.googleapis.com/auth/drive",
  "https://www.googleapis.com/auth/spreadsheets",
  "https://www.googleapis.com/auth/documents",
];

const PROJECT_ROOT = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "..",
);

const DEFAULT_OAUTH_PATH = path.join(
  PROJECT_ROOT,
  "credentials",
  "gcp-oauth.keys.json",
);
const DEFAULT_CREDENTIALS_PATH = path.join(
  PROJECT_ROOT,
  "credentials",
  ".gdrive-server-credentials.json",
);

function oauthKeyfilePath(): string {
  return process.env.GDRIVE_OAUTH_PATH ?? DEFAULT_OAUTH_PATH;
}

function credentialsPath(): string {
  return process.env.GDRIVE_CREDENTIALS_PATH ?? DEFAULT_CREDENTIALS_PATH;
}

interface StoredCredentials {
  type: string;
  client_id: string;
  client_secret: string;
  refresh_token: string;
}

export async function saveCredentials(client: OAuth2Client): Promise<void> {
  const keyfile = JSON.parse(await fs.readFile(oauthKeyfilePath(), "utf-8"));
  const key = keyfile.installed ?? keyfile.web;
  const payload: StoredCredentials = {
    type: "authorized_user",
    client_id: key.client_id,
    client_secret: key.client_secret,
    refresh_token: client.credentials.refresh_token!,
  };
  const filePath = credentialsPath();
  await fs.mkdir(path.dirname(filePath), { recursive: true });
  await fs.writeFile(filePath, JSON.stringify(payload, null, 2), { mode: 0o600 });
}

async function verifyScopes(client: OAuth2Client): Promise<void> {
  let granted = client.credentials.scope?.split(/\s+/);
  if (!granted) {
    const { token } = await client.getAccessToken();
    if (!token) throw new Error("Google did not return an access token.");
    granted = (await client.getTokenInfo(token)).scopes;
  }
  const missing = SCOPES.filter(scope => !granted.includes(scope));
  if (missing.length) {
    throw new Error(
      "Google did not grant all required permissions. Check Google Auth Platform > Data Access " +
        "and sign in again. Missing permissions include " + missing.join(", ") + ".",
    );
  }
}

// A previous sign-in is useful only if it still works for the selected client
// and includes the permissions this version of the server needs.
export async function hasCurrentAccess(): Promise<boolean> {
  try {
    const saved: StoredCredentials = JSON.parse(await fs.readFile(credentialsPath(), "utf-8"));
    if (saved.type !== "authorized_user" || !saved.refresh_token) return false;

    try {
      const keys = JSON.parse(await fs.readFile(oauthKeyfilePath(), "utf-8"));
      if ((keys.installed ?? keys.web)?.client_id !== saved.client_id) return false;
    } catch (err) {
      // A saved authorized-user file can refresh without the original client JSON.
      if ((err as NodeJS.ErrnoException).code !== "ENOENT") return false;
    }

    const auth = google.auth.fromJSON(saved) as OAuth2Client;
    await verifyScopes(auth);
    return true;
  } catch {
    // Don't print OAuth errors or token material to the setup terminal.
    return false;
  }
}

export async function loadCredentials(): Promise<OAuth2Client> {
  const filePath = credentialsPath();
  try {
    const content = await fs.readFile(filePath, "utf-8");
    const credentials: StoredCredentials = JSON.parse(content);
    const client = google.auth.fromJSON(credentials) as OAuth2Client;
    return client;
  } catch {
    throw new Error(
      `No saved credentials found at ${filePath}.\n` +
        `Run 'gdrive-mcp auth' to authenticate first.`,
    );
  }
}

export async function runAuthFlow(): Promise<OAuth2Client> {
  const keyfilePath = oauthKeyfilePath();
  try {
    await fs.access(keyfilePath);
  } catch {
    throw new Error(
      `OAuth client secret not found at ${keyfilePath}.\n\n` +
        "To set up Google Drive API access:\n" +
        "  1. Go to https://console.cloud.google.com/\n" +
        "  2. Create a project (or select an existing one)\n" +
        "  3. Check that the Drive, Sheets and Docs APIs are enabled.\n" +
        "  4. In Google Auth Platform, complete Get started if offered.\n" +
        "  5. Under Clients, reuse a Desktop client's saved JSON or create a Desktop app and download its JSON immediately.\n" +
        `  6. Save the JSON at ${keyfilePath} or run ./scripts/install.sh for guided setup.`,
    );
  }

  const client = await authenticate({
    scopes: SCOPES,
    keyfilePath,
  });

  if (!client.credentials?.refresh_token) {
    throw new Error(
      "No refresh token received from Google. This can happen when re-authorizing.\n" +
        "Revoke access at https://myaccount.google.com/permissions and try again.",
    );
  }
  await verifyScopes(client);
  await saveCredentials(client);

  return client;
}
