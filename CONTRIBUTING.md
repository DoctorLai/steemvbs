# Contributing

SteemVBS runs under Windows Script Host. JavaScript is used only for development tooling.

## Setup

Use Windows with `cscript.exe`, the VBScript optional feature, and MSXML available. VBScript is deprecated by Microsoft and may be disabled or absent on newer Windows installations; follow your administrator's policy when enabling it. Node.js 22.20.0 or newer and npm are required for development, but not for running the library. CI checks the JavaScript tooling on Node 22 and 24 and runs the native tests on Windows Server 2022.

```shell
npm ci --ignore-scripts
npm run check
```

`.nvmrc` selects Node 22. WSL also works when Windows interoperability exposes `cscript.exe` and the Windows VBScript feature is installed. Other Linux and macOS environments can run `npm run test:tooling`, lint, formatting, and builds; native test commands fail explicitly without Windows Script Host.

## Commands

| Command                    | Behavior                                                                                                           |
| -------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| `npm run format`           | Formats Markdown, JSON, YAML, HTML, CSS, and JavaScript tooling with Prettier                                      |
| `npm run format:check`     | Checks those files without modifying them                                                                          |
| `npm run lint`             | Runs ESLint and checks library `Option Explicit` declarations and WSF source paths                                 |
| `npm test`                 | Runs tooling tests and deterministic native VBScript tests                                                         |
| `npm run coverage`         | Runs tooling and native tests; requires at least 80% VBScript procedure coverage overall and in each measured file |
| `npm run test:integration` | Runs the live tests against `api.steemit.com` and SteemDB, including broadcasts for `null` that the node rejects   |
| `npm run build`            | Creates `dist/steemvbs-<version>.zip`                                                                              |
| `npm run build:pages`      | Renders `README.md` as a static documentation site in `dist/pages/`                                                |
| `npm run check`            | Runs formatting checks, lint, offline tests with coverage, and the ZIP and Pages builds                            |
| `npm run ci`               | Alias for `npm run check`                                                                                          |
| `npm run badges`           | Fetches GitHub language byte totals and writes `.badges/javascript.json`                                           |
| `npm run fixtures:signing` | Regenerates `tests/fixtures/signing.json` with `condenser_api.get_transaction_hex` and the reference signer        |

Prettier does not reformat VBScript or WSF files. Preserve the existing VBScript style: tabs, except four spaces in the vendored `lib/vbsjson.vbs`. Keep executable scripts ASCII-compatible, and use JSON Unicode escapes or `ChrW` where needed. `.gitattributes` selects CRLF for Windows scripts and LF for tooling and documentation.

## Tests and coverage

Add native regression tests under `tests/unit/` using the assertions in `lib/vbs_unit.vbs`: `Assert`, `AssertTrue`, `AssertFalse`, `AssertNull`, `AssertNotNull`, `AssertEqual`, `AssertNotEqual`, `AssertEqualFloat`, and `AssertNotEqualFloat`. Assertions fail on `Null`, so a failed call that returns `Null` cannot pass silently. Check object results with `Is Nothing`, because `AssertNotNull` accepts `Nothing`. `support.vbs` provides a synchronous fake HTTP transport with method-keyed `Responses` and queued `Pages`, a UTC clock for time-dependent tests, and `ReadFixture`, which reads UTF-8 files from `tests/fixtures/`. The fixtures contain synthetic account data and signing cases. Never use real credentials or depend on account balances, votes, or follower counts in offline tests.

Each test file runs in its own Windows Script Host job and must reach its end; a test that calls `WScript.Quit` fails. Tests that call `SetLocale`, for example to check decimal-comma parsing, must restore the previous locale. Tests must not read the registry: GitHub's Windows runners could not read `HKLM\...\TimeZoneInformation\ActiveTimeBias`, so `support.vbs` gets UTC time from WMI.

The default suite also reuses the original offline validation, reputation, password-shape, and permlink tests. The network tests in `tests/` are opt-in. They check durable properties, such as follower lists matching follower counts, rather than account state from 2018. Include the method name and `GetError` in assertion messages, as the existing live tests do, so a failure shows the node's error. `run_tests.cmd` runs them without Node and stops on the first failure, and `cscript.exe //nologo tests.wsf tests\test_chain.vbs` runs one. Node errors and chain changes can still make them fail.

### Signing

`lib/signing.vbs` must match two sources that do not depend on it: transaction bytes from the node's `condenser_api.get_transaction_hex`, and signatures from `scripts/steem-reference.mjs`, which uses `@noble/curves` and `@noble/hashes`. `npm run fixtures:signing` writes both to `tests/fixtures/signing.json`, `npm run test:tooling` checks the fixture against noble, and `tests/unit/test_signing.vbs` checks the VBScript signer against the fixture. Add a fixture case when changing serialization, and regenerate the file only then; the other cases must not change.

Use only the published test key in the fixture. It is SHA-256 of `steemvbs test key` and controls no account. Never commit or paste a real private key, even a posting key. A live test may broadcast only for the `null` account, which has no keys, so the node always rejects the transaction. `tests/test_write.vbs` relies on the rejection message naming the public key that the node recovered from the signature.

Coverage instruments the entry of each Function, Sub, and Property accessor in `lib/steem.vbs`, `lib/signing.vbs`, `lib/utility.vbs`, `lib/formatter.vbs`, and `lib/vbsjson.vbs`. It measures procedure execution, not line, statement, or branch coverage. Test assertions and the script-loading helper are excluded. Procedures entered by a failing test still count, so a failure is reported as a failed test rather than also as missing coverage. Keep each procedure declaration on one line; the instrumentation rejects declarations continued with `_`. Both the instrumented and uninstrumented suites should pass when changing the runner or library.

Generated files live under `coverage/`; they are not committed or uploaded as workflow artifacts. CI adds the report to the job summary and updates one bot comment on same-repository pull requests. Fork and Dependabot pull requests receive the job summary only, because their tokens cannot write comments. Do not introduce `pull_request_target` execution of contributor code to bypass this restriction.

## Changes and releases

- Preserve existing method names, including the compatibility alias `GetDynamicGlobalPeroperties`.
- Keep live service requests synchronous. Surface request failures through `GetError`; never substitute successful-looking account data.
- Parse chain amounts and JSON numbers without locale-dependent conversion; use the existing `ToNumber`, `AssetAmount`, or public `ParseAmount` helpers.
- Validate RPC result shapes with `ResultObject` or `ResultArray` so malformed responses return `Nothing` or `Null` with a `GetError` message instead of raising a runtime error.
- Document new public methods in the README API reference and add an offline test and a live integration test.
- Add regression tests for behavior, not constants or trivial accessors.
- Keep `package.json` and the `Version` constant in `lib/steem.vbs` synchronized when changing the version; the build fails if they differ. Update the version and date in `README.md` and `CHANGELOG.md` too.
- Record user-visible changes in `CHANGELOG.md`. Do not modify the license or remove the JSON parser's author attribution.

The ZIP is a runtime source distribution containing the library, examples, and documentation. The npm package is private and is not published. Clone the repository for the development tooling and tests.

The language badge workflow writes generated JSON to the `badges` branch, never `main`. The first run on `main` creates that branch, so the JavaScript-percentage badge is unavailable until it finishes. GitHub Actions needs permission to write that branch.

## GitHub Pages

The documentation at [doctorlai.github.io/steemvbs/](https://doctorlai.github.io/steemvbs/) is generated from `README.md`; there is no separate copy to maintain. Edit `site/index.html` or `site/style.css` to change the layout. Section links stay on the page, and relative file links point to the source files on GitHub.

The build adds two Google scripts to the page's `<head>`: the [shared Google Analytics script](https://doctorlai.github.io/ga.js) for `doctorlai.github.io` and the Google AdSense loader. Configure them in [`site.config.json`](site.config.json):

| Key                      | Behavior                                                                         |
| ------------------------ | -------------------------------------------------------------------------------- |
| `googleAnalyticsEnabled` | `true` loads the shared Google Analytics script                                  |
| `adsenseEnabled`         | `true` loads Google AdSense                                                      |
| `adsenseClient`          | AdSense client ID, `ca-pub-` followed by 16 digits; required while AdSense is on |

The switches are independent, and `false` omits that script. The build fails if a switch is not `true` or `false`, or if AdSense is enabled without a valid client ID. Changes reach the site with the next deployment from `main`. [PRIVACY.md](PRIVACY.md) describes what these services receive.

Run `npm run build:pages`, then open `dist/pages/index.html` in a browser to preview the site. No Windows Script Host or live RPC endpoint is needed for this build. The preview loads the same Google scripts, but `ga.js` loads Google Tag Manager only on HTTPS pages, so Google Analytics does not count local previews.

In the repository's **Settings > Pages > Build and deployment**, set **Source** to **GitHub Actions** once. The `github-pages` environment must allow deployments from `main`. CI builds the site on pull requests but uploads and deploys the Pages artifact only on `main`, after both Node tooling jobs and the Windows tests with coverage pass. A push to `main` or a manual CI run on `main` publishes the site.

## Reporting problems

Use [GitHub issues](https://github.com/doctorlai/steemvbs/issues) for reproducible bugs and focused feature requests. Follow [SECURITY.md](SECURITY.md) for private security reports and [SUPPORT.md](SUPPORT.md) for usage questions.
