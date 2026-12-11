import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { Marked } from "marked";
import { gfmHeadingId } from "marked-gfm-heading-id";
import { root } from "./project.mjs";

export function buildPages({
  source = root,
  output = join(root, "dist", "pages"),
} = {}) {
  const readme = readFileSync(join(source, "README.md"), "utf8");
  const template = readFileSync(join(source, "site", "index.html"), "utf8");
  const placeholder = "<!-- README -->";
  if (!template.includes(placeholder)) {
    throw new Error(
      "The site layout must contain the <!-- README --> placeholder.",
    );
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
  const html = template.replace(placeholder, () => markdown.parse(readme));
  mkdirSync(output, { recursive: true });
  const path = join(output, "index.html");
  writeFileSync(path, html);
  copyFileSync(join(source, "site", "style.css"), join(output, "style.css"));
  return path;
}

if (import.meta.main) {
  const path = buildPages();
  console.log(`Built ${relative(root, path)} from README.md.`);
}
