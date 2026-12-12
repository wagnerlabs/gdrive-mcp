#!/usr/bin/env node

import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { hasCurrentAccess, runAuthFlow, loadCredentials } from "./auth.js";
import { DriveClient } from "./client.js";
import { SheetsClient } from "./sheets-client.js";
import { DocsClient } from "./docs-client.js";
import { createServer } from "./server.js";

async function main(): Promise<void> {
  const args = process.argv.slice(2);

  if (args[0] === "auth") {
    if (args[1] === "--check") {
      process.exitCode = (await hasCurrentAccess()) ? 0 : 1;
      return;
    }
    try {
      await runAuthFlow();
      console.log("Google confirmed Drive, Sheets and Docs access. Credentials saved.");
    } catch (err) {
      console.error(err instanceof Error ? err.message : String(err));
      process.exit(1);
    }
    return;
  }

  let auth;
  try {
    auth = await loadCredentials();
  } catch (err) {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  }

  const driveClient = new DriveClient(auth);
  const sheetsClient = new SheetsClient(auth);
  const docsClient = new DocsClient(auth);
  const server = createServer(driveClient, sheetsClient, docsClient);
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error("Fatal error:", err);
  process.exit(1);
});
