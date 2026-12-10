import assert from "node:assert/strict";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { unzipSync } from "fflate";
import { build } from "../build.mjs";
import { root } from "../project.mjs";

test("builds a reproducible usable source ZIP without development artifacts", () => {
  const temporary = mkdtempSync(join(tmpdir(), "steemvbs-build-"));
  const previousTimezone = process.env.TZ;
  try {
    process.env.TZ = "Pacific/Honolulu";
    const first = build({ output: join(temporary, "first") });
    const bytes = readFileSync(first.path);
    const entries = unzipSync(bytes);
    assert.ok(entries["steemvbs/steem.wsf"]);
    assert.ok(entries["steemvbs/lib/include.vbs"]);
    assert.ok(entries["steemvbs/lib/steem.vbs"]);
    assert.ok(entries["steemvbs/examples/account.vbs"]);
    assert.ok(entries["steemvbs/LICENSE"]);
    assert.deepEqual(
      Buffer.from(entries["steemvbs/lib/steem.vbs"]),
      readFileSync(join(root, "lib", "steem.vbs")),
    );
    assert.ok(
      Object.keys(entries).every(
        (file) => !/(node_modules|coverage|\.env|vbs_unit|tests\/)/.test(file),
      ),
    );
    process.env.TZ = "UTC";
    const second = build({ output: join(temporary, "second") });
    assert.deepEqual(readFileSync(second.path), bytes);
  } finally {
    if (previousTimezone === undefined) delete process.env.TZ;
    else process.env.TZ = previousTimezone;
    rmSync(temporary, { recursive: true, force: true });
  }
});
