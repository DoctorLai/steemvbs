import { existsSync, readFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { filesIn, root } from "./project.mjs";

export function lint(source = root) {
  const errors = [];
  for (const file of filesIn(join(source, "lib")).filter((file) =>
    file.endsWith(".vbs"),
  )) {
    if (!/^\s*Option Explicit\s*$/im.test(readFileSync(file, "utf8"))) {
      errors.push(`${file}: missing Option Explicit.`);
    }
  }
  for (const name of ["steem.wsf", "tests.wsf"]) {
    const path = join(source, name);
    const text = readFileSync(path, "utf8");
    const includes = [...text.matchAll(/<script\b[^>]*\bsrc="([^"]+)"/gi)];
    if (
      includes.length === 0 ||
      !/<job\b/i.test(text) ||
      !/<\/job>/i.test(text)
    ) {
      errors.push(`${name}: missing WSF job or source scripts.`);
    }
    for (const [, include] of includes) {
      const target = resolve(dirname(path), include.replaceAll("\\", "/"));
      if (!existsSync(target))
        errors.push(`${name}: missing source ${include}.`);
    }
  }
  if (errors.length > 0) throw new Error(errors.join("\n"));
}

if (import.meta.main) {
  lint();
  console.log("VBScript declarations and WSF source references checked.");
}
