import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { zipSync } from "fflate";
import { filesIn, root } from "./project.mjs";

const documents = [
  "README.md",
  "LICENSE",
  "CHANGELOG.md",
  "CONTRIBUTING.md",
  "SECURITY.md",
  "SUPPORT.md",
  "PRIVACY.md",
  "steem.wsf",
];

export function build({ source = root, output = join(root, "dist") } = {}) {
  const { version } = JSON.parse(
    readFileSync(join(source, "package.json"), "utf8"),
  );
  const library = readFileSync(join(source, "lib", "steem.vbs"), "utf8");
  if (!library.includes(`Const Version = "${version}"`)) {
    throw new Error("package.json and lib/steem.vbs versions must match.");
  }
  const files = [
    ...documents.map((file) => join(source, file)),
    ...filesIn(join(source, "lib")).filter(
      (file) => file.endsWith(".vbs") && !file.endsWith("vbs_unit.vbs"),
    ),
    ...filesIn(join(source, "examples")).filter((file) =>
      file.endsWith(".vbs"),
    ),
  ];
  const archive = Object.fromEntries(
    files.map((file) => [
      `steemvbs/${relative(source, file).replaceAll("\\", "/")}`,
      // ZIP stores local wall-clock time; a UTC date can fall into 1979.
      [readFileSync(file), { mtime: new Date(1980, 0, 1) }],
    ]),
  );
  mkdirSync(output, { recursive: true });
  const path = join(output, `steemvbs-${version}.zip`);
  writeFileSync(path, zipSync(archive, { level: 9 }));
  return { path, count: files.length };
}

if (import.meta.main) {
  const result = build();
  console.log(`Built ${relative(root, result.path)} (${result.count} files).`);
}
