import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { basename, join, relative } from "node:path";
import { spawnSync } from "node:child_process";
import { filesIn, root, scriptPath } from "./project.mjs";
import { instrument, markdownReport, summarize } from "./vbs-coverage.mjs";

const library = [
  "utility.vbs",
  "vbsjson.vbs",
  "formatter.vbs",
  "signing.vbs",
  "steem.vbs",
];
const offlineLegacyTests = [
  "test_validate_account.vbs",
  "test_reputations.vbs",
  "test_createsuggestedpassword.vbs",
  "test_geturlfromcommentpermlink.vbs",
];
// A test that calls WScript.Quit 0 skips its remaining assertions yet exits successfully,
// so every generated runner prints this marker last.
const completed = "STEEMVBS-RUN-COMPLETED";
// Signing tests take several seconds each; slower CI runners need headroom.
const offlineSeconds = 120;
// Live tests make several sequential requests, each with a 30-second receive timeout.
const integrationSeconds = 300;

function xml(value) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll('"', "&quot;")
    .replaceAll("<", "&lt;");
}

export function runHost(
  file,
  { expectedFailure = false, args = [], seconds = offlineSeconds } = {},
) {
  const result = spawnSync(
    "cscript.exe",
    ["//nologo", `//T:${seconds}`, scriptPath(file), ...args],
    { cwd: root, encoding: "utf8", timeout: (seconds + 15) * 1000 },
  );
  if (result.error?.code === "ETIMEDOUT") {
    throw new Error(
      `${relative(root, file)}: no exit after ${seconds + 15} seconds.`,
    );
  }
  if (result.error) {
    throw new Error(
      `Cannot execute Windows Script Host. Use Windows with VBScript enabled (or WSL with cscript.exe interoperability).\n${result.error.message}`,
      { cause: result.error },
    );
  }
  if (
    result.status === null ||
    (expectedFailure ? result.status === 0 : result.status !== 0)
  ) {
    throw new Error(
      `${relative(root, file)}: unexpected exit ${result.status}\n${result.stdout}${result.stderr}`,
    );
  }
  return result;
}

// Runs scripts in one WSF job and returns their output. Instrumented runs pass the entered procedure IDs to
// onHits even when a test fails: WSH still runs the final block after a runtime error, so a failing test
// does not also show up as missing coverage.
function runScripts(
  directory,
  name,
  scripts,
  { coverage = false, seconds = offlineSeconds, onHits = () => {} } = {},
) {
  const runner = join(directory, `${name}.wsf`);
  const hitFile = join(directory, `${name}-hits.txt`);
  const bootstrap = coverage
    ? `Dim SteemVBSCoverageHits
Set SteemVBSCoverageHits = CreateObject("Scripting.Dictionary")
Sub SteemVBSCoverageHit(id)
    SteemVBSCoverageHits(CStr(id)) = True
End Sub`
    : "";
  const flush = coverage
    ? `Dim SteemVBSHit, SteemVBSOutput, SteemVBSFileSystem
Set SteemVBSFileSystem = CreateObject("Scripting.FileSystemObject")
Set SteemVBSOutput = SteemVBSFileSystem.CreateTextFile(SteemVBSFileSystem.BuildPath(SteemVBSFileSystem.GetParentFolderName(WScript.ScriptFullName), "${basename(hitFile)}"), True)
For Each SteemVBSHit In SteemVBSCoverageHits.Keys
    SteemVBSOutput.WriteLine SteemVBSHit
Next
SteemVBSOutput.Close`
    : "";
  writeFileSync(
    runner,
    `<job>
<script language="VBScript">
${bootstrap}
</script>
${scripts.map((file) => `<script language="VBScript" src="${xml(relative(directory, file).replaceAll("/", "\\"))}"/>`).join("\n")}
<script language="VBScript">
${flush}
WScript.Echo "${completed}"
</script>
</job>
`,
  );
  try {
    const result = runHost(runner, { seconds });
    if (!result.stdout.includes(completed)) {
      throw new Error(
        `stopped before completion (WScript.Quit)\n${result.stdout}${result.stderr}`,
      );
    }
    return result.stdout.replace(completed, "").trim();
  } finally {
    if (coverage && existsSync(hitFile)) {
      onHits(
        readFileSync(hitFile, "utf8")
          .split(/\r?\n/)
          .filter(Boolean)
          .map(Number),
      );
    }
  }
}

function checkLaunchers(directory, fail) {
  const first = join(directory, "first script.vbs");
  const second = join(directory, "second script.vbs");
  const failure = join(directory, "failure.vbs");
  const quit = join(directory, "quit.vbs");
  writeFileSync(first, 'Dim i\nFor i = 0 To 3\nNext\nWScript.Echo "first"\n');
  writeFileSync(second, 'WScript.Echo "second"\n');
  writeFileSync(failure, 'Err.Raise 1, "Fixture", "Expected failure"\n');
  writeFileSync(quit, 'WScript.Quit 0\nAssertTrue False, "unreachable"\n');
  const check = (label, action) => {
    try {
      action();
    } catch (error) {
      fail(label, error);
    }
  };
  for (const entry of ["steem.wsf", "tests.wsf"]) {
    for (const args of [[], ["tests\\missing-file.vbs"]]) {
      check(`${entry} ${args.join(" ") || "without arguments"}`, () =>
        runHost(join(root, entry), { expectedFailure: true, args }),
      );
    }
    check(`${entry} with two scripts`, () => {
      const { stdout } = runHost(join(root, entry), {
        args: [scriptPath(first), scriptPath(second)],
      });
      if (stdout.trim().replaceAll("\r", "") !== "first\nsecond") {
        throw new Error(`Each script must run once, in order: ${stdout}`);
      }
    });
    check(`${entry} with a failing script`, () =>
      runHost(join(root, entry), {
        args: [scriptPath(failure)],
        expectedFailure: true,
      }),
    );
  }
  check("early WScript.Quit detection", () => {
    let error;
    try {
      runScripts(directory, "quit", [join(root, "lib", "vbs_unit.vbs"), quit]);
    } catch (caught) {
      error = caught;
    }
    if (!/before completion/.test(error?.message)) {
      throw new Error("A test that exited early was reported as passing.");
    }
  });
  check("run_tests.cmd exit codes", () => {
    writeFileSync(
      join(directory, "run_tests.cmd"),
      readFileSync(join(root, "run_tests.cmd")),
    );
    mkdirSync(join(directory, "tests"));
    writeFileSync(join(directory, "tests", "test_fixture.vbs"), "");
    const batch = join(directory, "batch.wsf");
    writeFileSync(
      batch,
      `<job><script language="VBScript">
Dim shell, fso, command, code
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
command = "cmd.exe /d /s /c " & Chr(34) & Chr(34) & fso.BuildPath(fso.GetParentFolderName(WScript.ScriptFullName), "run_tests.cmd") & Chr(34) & Chr(34)
code = shell.Run(command, 0, True)
WScript.Echo "${completed}"
WScript.Quit code
</script></job>
`,
    );
    for (const status of [0, 1]) {
      writeFileSync(
        join(directory, "tests.wsf"),
        `<job><script language="VBScript">WScript.Quit ${status}</script></job>\n`,
      );
      const { stdout } = runHost(batch, { expectedFailure: status !== 0 });
      if (!stdout.includes(completed)) {
        throw new Error("run_tests.cmd did not finish.");
      }
    }
  });
}

export function runTests({ coverage = false, integration = false } = {}) {
  const directory = mkdtempSync(join(root, ".steemvbs-tmp-"));
  const procedures = [];
  const hits = new Set();
  let failures = 0;
  const fail = (label, error) => {
    failures++;
    console.error(`FAIL ${label}\n${error.message}`);
  };
  const tests = integration
    ? readdirSync(join(root, "tests"))
        .filter((name) => /^test_.*\.vbs$/.test(name))
        .sort()
        .map((name) => join(root, "tests", name))
    : [
        ...filesIn(join(root, "tests", "unit")).filter((file) =>
          /^test_.*\.vbs$/.test(basename(file)),
        ),
        ...offlineLegacyTests.map((name) => join(root, "tests", name)),
      ];
  try {
    const sources = library.map((file) => {
      const source = readFileSync(join(root, "lib", file), "utf8");
      const path = join(directory, file);
      if (coverage) {
        const result = instrument(source, `lib/${file}`, procedures.length);
        procedures.push(...result.procedures);
        writeFileSync(path, result.code);
      } else {
        writeFileSync(path, source);
      }
      return path;
    });
    const support = integration
      ? []
      : [join(root, "tests", "unit", "support.vbs")];
    for (const [index, test] of tests.entries()) {
      try {
        const output = runScripts(
          directory,
          `test-${index}`,
          [join(root, "lib", "vbs_unit.vbs"), ...sources, ...support, test],
          {
            coverage,
            seconds: integration ? integrationSeconds : offlineSeconds,
            onHits: (ids) => ids.forEach((id) => hits.add(id)),
          },
        );
        console.log(
          `PASS ${relative(root, test)}${output ? `\n${output}` : ""}`,
        );
      } catch (error) {
        fail(relative(root, test), error);
      }
    }
    if (!integration) checkLaunchers(directory, fail);
    if (coverage) {
      const summary = summarize(procedures, hits);
      mkdirSync(join(root, "coverage"), { recursive: true });
      writeFileSync(
        join(root, "coverage", "summary.json"),
        `${JSON.stringify(summary, null, 2)}\n`,
      );
      const report = markdownReport(summary);
      writeFileSync(join(root, "coverage", "report.md"), report);
      console.log(report);
      if (!summary.passed) {
        fail(
          "coverage",
          new Error(
            `Coverage is below ${summary.threshold}% overall or in a file.`,
          ),
        );
      }
    }
    if (failures > 0) {
      throw new Error(`${failures} check(s) failed.`);
    }
    console.log(`${tests.length} VBScript test files passed.`);
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
}

if (import.meta.main) {
  const options = process.argv.slice(2);
  if (
    options.some((option) => !["--coverage", "--integration"].includes(option))
  ) {
    throw new Error(
      "Usage: node scripts/test-vbs.mjs [--coverage | --integration]",
    );
  }
  if (options.includes("--coverage") && options.includes("--integration")) {
    throw new Error(
      "Live integration tests must not be used to satisfy offline coverage.",
    );
  }
  runTests({
    coverage: options.includes("--coverage"),
    integration: options.includes("--integration"),
  });
}
