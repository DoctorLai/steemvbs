import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { root } from "./project.mjs";

// shields.io endpoint badge for the JavaScript share of GitHub's language byte counts.
export function javascriptBadge(languages) {
  const bytes = Object.values(languages);
  if (
    bytes.length === 0 ||
    bytes.some((value) => !Number.isSafeInteger(value) || value <= 0)
  ) {
    throw new Error("GitHub must return nonempty language byte counts.");
  }
  const total = bytes.reduce((sum, value) => sum + value, 0);
  return {
    schemaVersion: 1,
    label: "JavaScript",
    message: `${(((languages.JavaScript ?? 0) / total) * 100).toFixed(1)}%`,
    color: "f1e05a",
  };
}

export async function writeBadges({
  repository = process.env.GITHUB_REPOSITORY || "doctorlai/steemvbs",
  output = join(root, ".badges"),
} = {}) {
  if (!/^[\w.-]+\/[\w.-]+$/.test(repository)) {
    throw new Error("GITHUB_REPOSITORY must be owner/repository.");
  }
  const headers = { Accept: "application/vnd.github+json" };
  if (process.env.GITHUB_TOKEN) {
    headers.Authorization = `Bearer ${process.env.GITHUB_TOKEN}`;
  }
  const response = await fetch(
    `https://api.github.com/repos/${repository}/languages`,
    { headers, signal: AbortSignal.timeout(30_000) },
  );
  if (!response.ok) {
    throw new Error(`GitHub languages API failed: HTTP ${response.status}`);
  }
  const badge = javascriptBadge(await response.json());
  mkdirSync(output, { recursive: true });
  writeFileSync(
    join(output, "javascript.json"),
    `${JSON.stringify(badge, null, 2)}\n`,
  );
}

if (import.meta.main) await writeBadges();
