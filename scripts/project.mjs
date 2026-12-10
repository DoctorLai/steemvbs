import { readdirSync } from "node:fs";
import { join, relative } from "node:path";
import { fileURLToPath } from "node:url";

// Scripts run their CLI only when import.meta.main is true; older Node versions would silently do nothing.
if (typeof import.meta.main !== "boolean") {
  throw new Error("Use the Node.js version required by package.json engines.");
}

export const root = fileURLToPath(new URL("../", import.meta.url));

export function filesIn(directory) {
  return readdirSync(directory, { withFileTypes: true })
    .sort((a, b) => a.name.localeCompare(b.name, "en"))
    .flatMap((entry) => {
      const path = join(directory, entry.name);
      if (entry.isSymbolicLink()) {
        throw new Error(`Unexpected symbolic link: ${path}`);
      }
      return entry.isDirectory() ? filesIn(path) : [path];
    });
}

export function scriptPath(path) {
  return relative(root, path).replaceAll("/", "\\");
}
