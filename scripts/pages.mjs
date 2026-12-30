import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { Marked } from "marked";
import { gfmHeadingId } from "marked-gfm-heading-id";
import { root } from "./project.mjs";

// Google Analytics for doctorlai.github.io. Other sites can load the same Google tag with
//   <script async src="https://doctorlai.github.io/ga.js"></script>
const googleAnalyticsUrl = "https://doctorlai.github.io/ga.js";
const adsenseUrl =
  "https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js";

// Invalid settings fail the build instead of silently changing what is deployed.
function headTags(config) {
  for (const key of ["googleAnalyticsEnabled", "adsenseEnabled"]) {
    if (typeof config[key] !== "boolean") {
      throw new Error(`site.config.json: "${key}" must be true or false.`);
    }
  }
  const tags = [];
  if (config.googleAnalyticsEnabled) {
    tags.push(`<script async src="${googleAnalyticsUrl}"></script>`);
  }
  if (config.adsenseEnabled) {
    if (!/^ca-pub-\d{16}$/.test(config.adsenseClient)) {
      throw new Error(
        'site.config.json: "adsenseClient" must be "ca-pub-" followed by 16 digits.',
      );
    }
    tags.push(
      `<script async src="${adsenseUrl}?client=${config.adsenseClient}" crossorigin="anonymous"></script>`,
    );
  }
  return tags;
}

export function buildPages({
  source = root,
  output = join(root, "dist", "pages"),
} = {}) {
  const readme = readFileSync(join(source, "README.md"), "utf8");
  const template = readFileSync(join(source, "site", "index.html"), "utf8");
  const tags = headTags(
    JSON.parse(readFileSync(join(source, "site.config.json"), "utf8")),
  );
  const placeholder = "<!-- README -->";
  if (!template.includes(placeholder)) {
    throw new Error(
      "The site layout must contain the <!-- README --> placeholder.",
    );
  }
  const headEnd = /([ \t]*)<\/head>/;
  if (!headEnd.test(template)) {
    throw new Error("The site layout must contain </head>.");
  }
  const markdown = new Marked(gfmHeadingId(), {
    gfm: true,
    walkTokens(token) {
      if (
        (token.type === "link" || token.type === "image") &&
        !/^(?:[a-z][a-z\d+.-]*:|[/#])/i.test(token.href)
      ) {
        const base =
          token.type === "image"
            ? "https://raw.githubusercontent.com/doctorlai/steemvbs/main/"
            : "https://github.com/doctorlai/steemvbs/blob/main/";
        token.href = new URL(token.href, base).href;
      }
    },
  });
  const html = template
    .replace(
      headEnd,
      (end, indent) => tags.map((tag) => `${indent}  ${tag}\n`).join("") + end,
    )
    .replace(placeholder, () => markdown.parse(readme));
  mkdirSync(output, { recursive: true });
  const path = join(output, "index.html");
  writeFileSync(path, html);
  for (const file of ["style.css", "sitemap.xml"]) {
    copyFileSync(join(source, "site", file), join(output, file));
  }
  return path;
}

if (import.meta.main) {
  const path = buildPages();
  console.log(`Built ${relative(root, path)} from README.md.`);
}
