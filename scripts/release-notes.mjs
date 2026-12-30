// Checks that every version file agrees with the release version and prints that version's
// CHANGELOG.md section. Usage: node scripts/release-notes.mjs <version>
import fs from "node:fs";

const version = process.argv[2];
const readJson = (file) => JSON.parse(fs.readFileSync(file, "utf8"));
const fail = (message) => {
  console.error(message);
  process.exit(1);
};

if (!/^\d+\.\d+\.\d+$/.test(version ?? "")) fail(`Invalid version: ${version}`);

const manifest = readJson("manifest.json");
const lock = readJson("package-lock.json");
const found = {
  "manifest.json": manifest.version,
  "package.json": readJson("package.json").version,
  "package-lock.json": lock.version,
  "package-lock.json (root package)": lock.packages[""].version
};
for (const [file, value] of Object.entries(found)) {
  if (value !== version) fail(`${file} is ${value}, expected ${version}`);
}
if (readJson("versions.json")[version] !== manifest.minAppVersion) {
  fail(`versions.json does not map ${version} to ${manifest.minAppVersion}`);
}

const lines = fs.readFileSync("CHANGELOG.md", "utf8").split(/\r?\n/);
const start = lines.indexOf(`## ${version}`);
if (start < 0) fail(`CHANGELOG.md has no "## ${version}" section`);
const length = lines.slice(start + 1).findIndex((line) => line.startsWith("## "));
const notes = lines.slice(start + 1, length < 0 ? undefined : start + 1 + length).join("\n").trim();
if (!notes) fail(`CHANGELOG.md section ${version} is empty`);
console.log(notes);
