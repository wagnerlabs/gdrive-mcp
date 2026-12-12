// Accept a file path (including a quoted or Finder-dragged path), never shell code.
import { readFileSync, statSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { resolve } from "node:path";

const [input, destination, projectId] = process.argv.slice(2);
const source = input.trim()
  .replace(/^(["'])(.*)\1$/, "$2")
  .replace(/\\ /g, " ")
  .replace(/^~\//, () => homedir() + "/");

function fail(message) {
  console.error(message);
  process.exit(1);
}

let contents, client;
try {
  if (!statSync(source).isFile()) fail("Choose a JSON file.");
  contents = readFileSync(source, "utf8");
  client = JSON.parse(contents)?.installed;
} catch {
  fail("Could not read the JSON file. Check the file path and try again.");
}

if (![client?.client_id, client?.client_secret, client?.project_id].every(
  value => typeof value === "string" && value.trim(),
)) {
  fail("Use the original JSON from a Desktop OAuth client, including its client secret.");
}
// @google-cloud/local-auth uses the first callback and requires localhost.
try {
  if (new URL(client.redirect_uris[0]).hostname !== "localhost") throw new Error();
} catch {
  fail("This file lacks the localhost redirect required for Desktop sign-in. Choose the original Desktop JSON.");
}
if (projectId && client.project_id !== projectId) {
  fail("This client belongs to a different project. Choose the JSON for " + projectId + ".");
}

if (resolve(source) !== resolve(destination)) {
  try {
    writeFileSync(destination, contents, { flag: "wx", mode: 0o600 });
  } catch (err) {
    if (err.code === "EEXIST") fail("A file already exists at the destination. Check it before continuing.");
    fail("Could not save the Desktop client JSON. Check the destination directory and permissions.");
  }
}
console.log("Desktop client JSON checked.");
