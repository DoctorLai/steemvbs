# Changelog

## Unreleased

### Added

- A static documentation site at `https://doctorlai.github.io/steemvbs/`, generated from the README with `npm run build:pages` and deployed to GitHub Pages after CI passes on `main`.
- Google Analytics, through the shared `doctorlai.github.io/ga.js` script, and Google AdSense on the documentation site. Each can be switched off in `site.config.json`, which also sets the AdSense client ID. `PRIVACY.md` describes what Google receives.
- A sitemap and links to the privacy policy and Google ad personalization settings in the documentation footer.

### Fixed

- `Utility.InArray` no longer trims the caller's variable.
- `examples/dynamic_properties.vbs` no longer fails with `Type mismatch` under Windows locales such as fr-FR and ru-RU.

## 0.0.3 - 2026-12-11

### Added

- `Vote` and `Comment`, which sign a transaction with a posting key and broadcast it with `condenser_api.broadcast_transaction_synchronous`, and the `DryRun` and `ChainId` properties. A dry run returns the signed transaction without broadcasting it.
- `lib/signing.vbs`, a VBScript implementation of SHA-256, HMAC-SHA-256, secp256k1, RFC 6979 nonces, canonical low-S signatures, WIF decoding, and transaction serialization for vote and comment operations. The private key is used only locally.
- `examples/vote.vbs` and `examples/comment.vbs`, which read the account and key from environment variables and broadcast only when `STEEMVBS_BROADCAST` is `1`.
- Signing tests against serialized bytes from `condenser_api.get_transaction_hex` and signatures from an independent reference signer built on `@noble/curves`, a development dependency. `npm run fixtures:signing` regenerates the fixtures.
- The live test `tests/test_write.vbs`, which broadcasts a vote and a comment for the `null` account. The node always rejects them, and the test checks that it recovered the published test key from each signature.

### Changed

- RPC errors in `GetError` start with the node's message, followed by the whole error object. Write rejections can be several kilobytes long, and the message was at the end.

## 0.0.2 - 2026-12-10

### Added

- Wallet methods: `GetAccount_Balance`, `GetAccount_SbdBalance`, `GetAccount_SavingsBalance`, `GetAccount_SavingsSbdBalance`, and `GetAccount_ResourceCredits`.
- Post methods: `GetAccount_Posts`, `GetContent`, and `GetActiveVotes`.
- Chain methods: `GetHeadBlockNumber`, `GetBlock`, and `GetWitness`.
- `GetAccount_Reputation`, which formats the account's raw reputation with `Formatter.Reputation`, and `ParseAmount`, which parses amounts such as `"1.234 SBD"` independently of the Windows locale.
- `examples/wallet.vbs`, `examples/posts.vbs`, and `examples/chain.vbs`, and live integration tests for the new methods.
- `Steem.ClearCache`, an injectable synchronous `Transport`, and correctly spelled `GetDynamicGlobalProperties`. The original misspelling remains an alias.
- npm commands for formatting, lint, offline tests, coverage, checks, and reproducible runtime source ZIPs.
- Windows-native CI with an 80% procedure coverage minimum overall and per measured library file, job summaries, and same-repository pull request coverage comments.
- Synthetic HTTP fixtures and regression tests for account queries, follower pagination, request errors, caching, calculations, JSON handling, locales, and assertions.
- Contributor, support, security, and privacy documentation; Dependabot updates; and a JavaScript-percentage badge generated on a separate `badges` branch.

### Changed

- `steemdb.com` no longer resolves. Follower lists, following lists, and both counts now come from `condenser_api` on the configured node, and `GetAccount_Recovery` reads the account object. The list methods read every page of 1,000 accounts. `GetAccount_FollowersMVest` still requires SteemDB.
- `GetAccountVests` uses the cached account like the other account helpers. `GetAccount_EffectiveSteemPower` and `GetAccount_UpvoteValue` make fewer requests.
- The JSON parser matches each token within a 1,024-character window instead of copying the rest of the response. Parsing 501 KB of posts took 12 seconds instead of 38, and listing 7,109 followers took 28 seconds instead of 41.
- The README documents every public method, and the outdated 2018 `run_tests.jpg` screenshot was removed.

### Fixed

- `Steem_Per_MVests` failed with `Type mismatch` against `api.steemit.com`, which returns legacy asset strings for the request it sent. That also broke `Vests_To_Steem`, `Steem_To_Vests`, `VestsToSp`, and `GetAccount_EffectiveSteemPower`. Both asset formats are accepted, and the request now sends `{}` params, which avoids intermittent `Bad Cast` errors.
- Numbers no longer depend on the Windows locale. Under a decimal-comma locale such as de-DE, JSON `42.5` was read as `425`, `"100.000000 VESTS"` as 100,000,000, and encoded numbers used commas.
- Voting power compared the UTC `last_vote_time` with local time, which was wrong outside UTC.
- `GetDynamicGlobalProperties` sends JSON-object parameters unchanged instead of wrapping parameters without `[` as an account name.
- HTTP open, header, send, status, and JSON errors produce diagnostics through `GetError`, including the first 200 characters of failed responses, on one line. Requests have finite resolve, connect, send, and receive timeouts.
- Helpers that make several requests keep the first failure in `GetError` instead of clearing it with later requests.
- Account lookups handle empty and malformed results and return `Nothing`. Other helpers return `Null` on failure; `GetAccountVests` no longer raises for a missing account.
- Account caches are invalidated when changing nodes or transports, and SteemDB cache entries are keyed by account.
- `CachedAccount` returns its object, and the recent-claims error path no longer assigns to the reward-fund function.
- `GetUrlFromCommentPermLink` returns an empty value for top-level permlinks instead of raising an error.
- Reputation formatting returns the baseline score of 25 for zero and small raw reputation values.
- JSON parsing handles nested empty objects, rejects trailing data and nonnumeric prefixes, and escapes encoded object keys.
- Script launchers process each file argument and report missing arguments or files with nonzero exit codes. The batch integration runner stops on failure.
- Assertions reject `Null` and `Empty` and preserve diagnostic messages.
- Live integration tests that asserted 2018 account state now check durable properties, such as follower lists matching follower counts.

### Compatibility

Method names, arguments, and successful return types are unchanged. The `Steem_Per_MVests` unit (STEEM per 1,000 VESTS) and the vote-value formula are unchanged.

## 0.0.1 - 2018-11-06

Initial library snapshot, with read-only Steem queries, SteemDB account helpers, utility functions, reputation formatting, examples, and live-network tests. This date identifies the last historical source commit, not a separately verified release.
