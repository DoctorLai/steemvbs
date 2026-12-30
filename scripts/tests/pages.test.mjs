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

const sampleConfig = {
  googleAnalyticsEnabled: true,
  adsenseEnabled: true,
  adsenseClient: "ca-pub-1234567890123456",
};

function fixture(t, readme, config = sampleConfig) {
  const source = mkdtempSync(join(tmpdir(), "steemvbs-pages-"));
  t.after(() => rmSync(source, { recursive: true, force: true }));
  cpSync(join(root, "site"), join(source, "site"), { recursive: true });
  writeFileSync(join(source, "README.md"), readme);
  writeFileSync(join(source, "site.config.json"), JSON.stringify(config));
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
    "sitemap.xml",
    "style.css",
  ]);
  const canonical = html.match(/rel="canonical" href="([^"]+)"/)?.[1];
  const sitemap = readFileSync(join(options.output, "sitemap.xml"), "utf8");
  assert.ok(sitemap.includes(`<loc>${canonical}</loc>`));
  assert.equal(readFileSync(buildPages(options), "utf8"), html);
});

test("adds the Google scripts that site.config.json enables to the head", (t) => {
  const analytics =
    '<script async src="https://doctorlai.github.io/ga.js"></script>';
  const ads =
    '<script async src="https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-1234567890123456" crossorigin="anonymous"></script>';
  for (const [googleAnalyticsEnabled, adsenseEnabled] of [
    [true, true],
    [true, false],
    [false, true],
    [false, false],
  ]) {
    // A client ID is required only while AdSense is enabled.
    const config = { googleAnalyticsEnabled, adsenseEnabled };
    if (adsenseEnabled) config.adsenseClient = sampleConfig.adsenseClient;
    const html = readFileSync(
      buildPages(fixture(t, "# Documentation", config)),
      "utf8",
    );
    const [head, body] = html.split("</head>");
    assert.equal(head.includes(analytics), googleAnalyticsEnabled);
    assert.equal(head.includes(ads), adsenseEnabled);
    assert.doesNotMatch(body, /<script/);
  }
});

test("rejects invalid analytics and ads settings", (t) => {
  const invalid = [
    [
      { ...sampleConfig, googleAnalyticsEnabled: "false" },
      "googleAnalyticsEnabled",
    ],
    [{ ...sampleConfig, adsenseEnabled: undefined }, "adsenseEnabled"],
    ...[
      undefined,
      "",
      "pub-1234567890123456",
      "ca-pub-123",
      'ca-pub-1234567890123456" onload="alert(1)',
    ].map((adsenseClient) => [
      { ...sampleConfig, adsenseClient },
      "adsenseClient",
    ]),
  ];
  for (const [config, key] of invalid) {
    assert.throws(
      () => buildPages(fixture(t, "# Documentation", config)),
      new RegExp(`site\\.config\\.json: "${key}`),
    );
  }
});

test("rejects a layout that would omit the README or the head scripts", (t) => {
  const options = fixture(t, "# Documentation");
  const layout = join(options.source, "site", "index.html");
  writeFileSync(layout, "<head></head><main></main>");
  assert.throws(() => buildPages(options), /layout must contain the <!--/);
  writeFileSync(layout, "<main><!-- README --></main>");
  assert.throws(() => buildPages(options), /layout must contain <\/head>/);
});
