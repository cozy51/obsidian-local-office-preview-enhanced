import fs from "fs";
import process from "process";

const targetVersion = process.env.npm_package_version;
const minAppVersion = "1.5.0";

const manifest = JSON.parse(fs.readFileSync("manifest.json", "utf8"));
manifest.version = targetVersion;
manifest.minAppVersion = minAppVersion;
fs.writeFileSync("manifest.json", `${JSON.stringify(manifest, null, 2)}\n`);

const versions = JSON.parse(fs.readFileSync("versions.json", "utf8"));
versions[targetVersion] = minAppVersion;
fs.writeFileSync("versions.json", `${JSON.stringify(versions, null, 2)}\n`);
