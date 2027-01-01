const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");
const { spawnSync } = require("child_process");

const repo = process.env.GITHUB_REPOSITORY;
const tag = process.env.GITHUB_REF_NAME;
const notes = process.env.RELEASE_NOTES_FILE;
const files = ["main.js", "manifest.json", "styles.css"];
const temp = fs.mkdtempSync(path.join(os.tmpdir(), "obsidian-release-"));
const delay = Number(process.env.RELEASE_POLL_MS || 5000);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const hash = (buf) => crypto.createHash("sha256").update(buf).digest("hex");

function fail(message) { throw new Error(message); }
function run(args, binary = false) {
  const r = spawnSync("gh", args, { encoding: binary ? undefined : "utf8", maxBuffer: 64 * 1024 * 1024 });
  if (r.error) throw r.error;
  return r;
}
function must(args, binary = false) {
  const r = run(args, binary);
  if (r.status !== 0) fail("gh " + args.slice(0, 2).join(" ") + " failed: " + String(r.stderr || "").trim());
  return r.stdout;
}
function byTag() {
  const r = run(["api", "repos/" + repo + "/releases/tags/" + encodeURIComponent(tag)]);
  if (r.status === 0) return JSON.parse(r.stdout);
  if (/HTTP 404/.test(String(r.stderr))) return null;
  fail("Could not look up release " + tag + ": " + String(r.stderr).trim());
}
function byId(id) {
  return JSON.parse(must(["api", "repos/" + repo + "/releases/" + id]));
}
function includeDrafts() {
  const found = byTag();
  if (found) return found;
  const pages = JSON.parse(must(["api", "--paginate", "--slurp", "repos/" + repo + "/releases?per_page=100"]));
  return pages.flat().find((r) => r.tag_name === tag) || null;
}

async function main() {
  const local = {};
  for (const f of files) local[f] = hash(fs.readFileSync(f));

  let release = byTag();
  let created = false;
  if (!release) {
    const r = run(["release", "create", tag, "--repo", repo, "--title", tag, "--notes-file", notes, "--verify-tag", ...files]);
    if (r.status === 0) {
      created = true;
      release = byTag();
      if (!release) fail("Release " + tag + " was created but could not be read back.");
    } else {
      // Another publisher may have created the same release in the meantime.
      release = includeDrafts();
      if (!release) fail("Could not create release " + tag + ": " + String(r.stderr).trim());
      console.log("Release " + tag + " appeared while creating it; checking the existing release.");
    }
  }

  function inspect(current) {
    if (current.tag_name !== tag) fail("Unexpected release tag: " + current.tag_name);
    if (current.draft) fail("Release " + tag + " exists as a draft. It was left unchanged; publish or remove the draft before retrying.");
    const missing = [];
    const mismatches = [];
    for (const f of files) {
      const asset = (current.assets || []).find((a) => a.name === f);
      if (!asset) { missing.push(f); continue; }
      if (asset.state && asset.state !== "uploaded") {
        mismatches.push(f + " (upload state: " + asset.state + ")");
        continue;
      }
      let actual;
      if (asset.digest && asset.digest.startsWith("sha256:")) {
        actual = asset.digest.slice(7);
      } else {
        actual = hash(must(["api", "-H", "Accept: application/octet-stream", "repos/" + repo + "/releases/assets/" + asset.id], true));
      }
      if (actual !== local[f]) mismatches.push(f + " (published sha256 " + actual + ", built sha256 " + local[f] + ")");
    }
    if (mismatches.length) {
      fail("Existing release " + tag + " differs from this build. No existing assets were overwritten: " + mismatches.join("; "));
    }
    const extra = (current.assets || []).map((a) => a.name).filter((n) => !files.includes(n));
    if (extra.length) console.log("::warning::Release " + tag + " has additional assets, which were left unchanged: " + extra.join(", "));
    return missing;
  }

  let missing = inspect(release);
  if (missing.length && !created) {
    // Another publisher may still be uploading. Wait briefly before filling gaps.
    for (let i = 0; i < 3 && missing.length; i++) {
      await sleep(delay);
      release = byId(release.id);
      missing = inspect(release);
    }
  }
  for (const f of missing) {
    // Recheck immediately before uploading; never use --clobber.
    release = byId(release.id);
    const nowMissing = inspect(release);
    if (!nowMissing.includes(f)) continue;
    const r = run(["release", "upload", tag, f, "--repo", repo]);
    release = byId(release.id);
    const after = inspect(release);
    if (after.includes(f)) {
      fail("Could not upload " + f + " to release " + tag + ": " + String(r.stderr || "").trim());
    }
  }
  release = byId(release.id);
  missing = inspect(release);
  if (missing.length) fail("Release " + tag + " is missing assets: " + missing.join(", "));
  console.log((created ? "Created" : "Verified existing") + " release " + tag + ": all three plugin assets match this build. Existing release title and notes were preserved.");
}

main().catch((e) => {
  console.error("::error::" + e.message);
  process.exitCode = 1;
}).finally(() => {
  fs.rmSync(temp, { recursive: true, force: true });
});
