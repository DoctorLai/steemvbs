export const threshold = 80;

export function instrument(source, file, firstId = 0) {
  const procedures = [];
  const pattern =
    /^([ \t]*(?:(?:Public|Private)\s+)?(?:Default\s+)?(Function|Sub|Property\s+(?:Get|Let|Set))\s+(\w+)[^\r\n]*)(\r?\n|$)/gim;
  const code = source.replace(
    pattern,
    (match, declaration, kind, name, eol, offset) => {
      const id = firstId + procedures.length;
      const line = source.slice(0, offset).split("\n").length;
      // The hit call is inserted after the first physical line of the declaration.
      if (/\s_\s*$/.test(declaration)) {
        throw new Error(
          `${file}:${line}: keep procedure declarations on one line for coverage instrumentation.`,
        );
      }
      procedures.push({
        id,
        file,
        name: `${kind.replace(/\s+/g, " ")} ${name}`,
        line,
      });
      return `${declaration}${eol || "\n"}    SteemVBSCoverageHit ${id}\n`;
    },
  );
  return { code, procedures };
}

export function summarize(procedures, hits, minimum = threshold) {
  if (!Number.isFinite(minimum) || minimum < 0 || minimum > 100) {
    throw new Error("Coverage threshold must be between 0 and 100.");
  }
  if (procedures.length === 0) {
    throw new Error("No VBScript procedures were found.");
  }
  const files = [...new Set(procedures.map((entry) => entry.file))]
    .sort()
    .map((file) => {
      const entries = procedures.filter((entry) => entry.file === file);
      const covered = entries.filter((entry) => hits.has(entry.id)).length;
      return {
        file,
        covered,
        total: entries.length,
        percentage: (covered / entries.length) * 100,
        uncovered: entries
          .filter((entry) => !hits.has(entry.id))
          .map(({ name, line }) => ({ name, line })),
      };
    });
  const covered = files.reduce((total, file) => total + file.covered, 0);
  const percentage = (covered / procedures.length) * 100;
  return {
    metric: "VBScript procedures",
    threshold: minimum,
    covered,
    total: procedures.length,
    percentage,
    passed:
      percentage >= minimum &&
      files.every((file) => file.percentage >= minimum),
    files,
  };
}

export function markdownReport(summary) {
  const row = (label, value) =>
    `| ${value.percentage >= summary.threshold ? "\u{1f535}" : "\u{1f534}"} | ${label} | ${value.percentage.toFixed(2)}% (\u{1f3af} ${summary.threshold}%) | ${value.covered} / ${value.total} |`;
  return [
    "<!-- steemvbs-coverage -->",
    "## Coverage Report",
    "",
    "| Status | Category | Percentage | Covered / Total |",
    "| --- | --- | --- | --- |",
    row(summary.metric, summary),
    "",
    "### File Coverage",
    "",
    "| Status | File | Percentage | Covered / Total |",
    "| --- | --- | --- | --- |",
    ...summary.files.map((file) => row(`\`${file.file}\``, file)),
    "",
    "Measured by instrumenting procedure entry points in the actual VBScript library.",
    "Functions, Subs, and Property accessors are counted. This is not line, statement, or branch coverage.",
    "The threshold applies to the whole library and each measured file.",
    "",
  ].join("\n");
}
