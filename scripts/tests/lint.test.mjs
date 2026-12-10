import assert from "node:assert/strict";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { lint } from "../lint.mjs";

test("detects broken WSF includes and missing Option Explicit before native tests", () => {
  const source = mkdtempSync(join(tmpdir(), "steemvbs-lint-"));
  try {
    mkdirSync(join(source, "lib"));
    writeFileSync(join(source, "lib", "sample.vbs"), "' missing declaration\n");
    for (const file of ["steem.wsf", "tests.wsf"]) {
      writeFileSync(
        join(source, file),
        '<job><script src="lib\\missing.vbs"/></job>',
      );
    }
    assert.throws(() => lint(source), /Option Explicit[\s\S]*missing source/);
    writeFileSync(join(source, "lib", "sample.vbs"), "Option Explicit\n");
    writeFileSync(join(source, "lib", "missing.vbs"), "Option Explicit\n");
    assert.doesNotThrow(() => lint(source));
  } finally {
    rmSync(source, { recursive: true, force: true });
  }
});
