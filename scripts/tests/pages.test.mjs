import assert from "node:assert/strict";
import {
  cpSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { buildPages } from "../pages.mjs";
import { root } from "../project.mjs";

function fixture(t, readme) {
  const source = mkdtempSync(join(tmpdir(), "steemvbs-pages-"));
  t.after(() => rmSync(source, { recursive: true, force: true }));
  cpSync(join(root, "site"), join(source, "site"), { recursive: true });
  writeFileSync(join(source, "README.md"), readme);
  return { source, output: join(source, "output") };
}

test("renders README Markdown with working section, repository, and image links", (t) => {
  const options = fixture(
    t,
    [
      "# SteemVBS",
      "",
      "[Requirements](#requirements)",
      "[Source](examples/account.vbs)",
      "[Contributing](./CONTRIBUTING.md#setup)",
      "[External](https://example.com/guide)",
      "[Email](mailto:maintainer@example.com)",
      "![Example](images/example.png)",
      "![Badge](https://img.shields.io/badge/test-pass-green)",
      "",
      "## Requirements",
      "",
      "Literal $& keeps its value.",
      "",
      "| Name | Description |",
      "| --- | --- |",
      "| `GetAccount` | Account object |",
      "",
      "```vbscript",
      'WScript.Echo "test"',
      "```",
      "",
      "## Requirements",
    ].join("\n"),
  );
  const path = buildPages(options);
  const html = readFileSync(path, "utf8");
  assert.match(html, /<h1 id="steemvbs">SteemVBS<\/h1>/);
  assert.match(html, /<h2 id="requirements">Requirements<\/h2>/);
  assert.match(html, /<h2 id="requirements-1">Requirements<\/h2>/);
  assert.match(html, /href="#requirements"/);
  assert.match(
    html,
    /href="https:\/\/github\.com\/doctorlai\/steemvbs\/blob\/main\/examples\/account\.vbs"/,
  );
  assert.match(
    html,
    /href="https:\/\/github\.com\/doctorlai\/steemvbs\/blob\/main\/CONTRIBUTING\.md#setup"/,
  );
  assert.match(html, /href="https:\/\/example\.com\/guide"/);
  assert.match(html, /href="mailto:maintainer@example\.com"/);
  assert.match(
    html,
    /src="https:\/\/raw\.githubusercontent\.com\/doctorlai\/steemvbs\/main\/images\/example\.png"/,
  );
  assert.match(
    html,
    /src="https:\/\/img\.shields\.io\/badge\/test-pass-green"/,
  );
  assert.match(html, /Literal \$&amp; keeps its value\./);
  assert.match(html, /<table>/);
  assert.match(html, /<td><code>GetAccount<\/code><\/td>/);
  assert.match(html, /<pre><code class="language-vbscript">/);
  assert.doesNotMatch(html, /<!-- README -->/);
  assert.deepEqual(readdirSync(options.output).sort(), [
    "index.html",
    "style.css",
  ]);
  assert.equal(readFileSync(buildPages(options), "utf8"), html);
});

test("rejects a layout that would omit the README", (t) => {
  const options = fixture(t, "# Documentation");
  writeFileSync(join(options.source, "site", "index.html"), "<main></main>");
  assert.throws(() => buildPages(options), /layout must contain/);
});
