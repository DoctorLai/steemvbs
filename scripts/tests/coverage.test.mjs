import assert from "node:assert/strict";
import { test } from "node:test";
import { instrument, markdownReport, summarize } from "../vbs-coverage.mjs";

test("instruments real declarations without matching comments or string contents", () => {
  const source = [
    "' Public Function NotAFunction",
    'Const sample = "Private Sub NotASub"',
    "Class Sample",
    "Public Default Function Init(value)",
    "    Set Init = Me",
    "End Function",
    "Private Property Get Value",
    "End Property",
    "End Class",
  ].join("\r\n");
  const result = instrument(source, "sample.vbs", 7);
  assert.deepEqual(
    result.procedures.map(({ id, line }) => ({ id, line })),
    [
      { id: 7, line: 4 },
      { id: 8, line: 7 },
    ],
  );
  assert.match(
    result.code,
    /Function Init\(value\)\r\n    SteemVBSCoverageHit 7\n/,
  );
  assert.equal((result.code.match(/SteemVBSCoverageHit/g) || []).length, 2);
  assert.throws(
    () =>
      instrument(
        "Public Function Split(a, _\r\n    b)\r\nEnd Function",
        "split.vbs",
      ),
    /split\.vbs:1: keep procedure declarations on one line/,
  );
});

test("enforces the actual threshold, including each file and unrounded percentages", () => {
  const entries = Array.from({ length: 10 }, (_, id) => ({
    id,
    file: id === 9 ? "untested.vbs" : "tested.vbs",
    name: `Function F${id}`,
    line: id + 1,
  }));
  const result = summarize(
    entries,
    new Set(entries.slice(0, 9).map(({ id }) => id)),
  );
  assert.equal(result.percentage, 90);
  assert.equal(result.passed, false);
  assert.deepEqual(result.files[1].uncovered, [
    { name: "Function F9", line: 10 },
  ]);
  assert.match(markdownReport(result), /VBScript procedures/);
  assert.match(
    markdownReport(result),
    /not line, statement, or branch coverage/,
  );
  assert.equal(
    summarize(entries, new Set(entries.map(({ id }) => id))).passed,
    true,
  );
  const boundary = entries.slice(0, 5);
  const fourHits = new Set([0, 1, 2, 3]);
  assert.equal(summarize(boundary, fourHits).passed, true);
  assert.equal(summarize(boundary, fourHits, 80.0001).passed, false);
  assert.throws(() => summarize([], new Set()), /No VBScript procedures/);
  assert.throws(() => summarize(entries, new Set(), -1), /threshold/);
});
