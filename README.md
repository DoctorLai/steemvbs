# SteemVBS

[![CI](https://github.com/doctorlai/steemvbs/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/doctorlai/steemvbs/actions/workflows/ci.yml)
[![Node.js](https://img.shields.io/badge/dynamic/json?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdoctorlai%2Fsteemvbs%2Fmain%2Fpackage.json&query=%24.engines.node&label=node&logo=node.js&color=339933)](package.json)
[![License](https://img.shields.io/github/license/doctorlai/steemvbs)](LICENSE)
[![Code style: Prettier](https://img.shields.io/badge/code_style-Prettier-f7b93e)](https://prettier.io/)
[![PRs welcome](https://img.shields.io/badge/PRs-welcome-brightgreen)](CONTRIBUTING.md)
[![Privacy policy](https://img.shields.io/badge/privacy-policy-blue)](PRIVACY.md)

<details>
<summary>Repository activity and languages</summary>

[![Stars](https://img.shields.io/github/stars/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs/stargazers)
[![Forks](https://img.shields.io/github/forks/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs/forks)
[![Watchers](https://img.shields.io/github/watchers/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs/watchers)
[![Open issues](https://img.shields.io/github/issues/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs/issues)
[![Open PRs](https://img.shields.io/github/issues-pr/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs/pulls)
[![Last commit](https://img.shields.io/github/last-commit/doctorlai/steemvbs/main)](https://github.com/doctorlai/steemvbs/commits/main)
[![Commit activity](https://img.shields.io/github/commit-activity/m/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs/graphs/commit-activity)
[![Repository size](https://img.shields.io/github/repo-size/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs)
[![Top language](https://img.shields.io/github/languages/top/doctorlai/steemvbs)](https://github.com/doctorlai/steemvbs)
[![JavaScript percentage](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdoctorlai%2Fsteemvbs%2Fbadges%2Fjavascript.json)](https://github.com/doctorlai/steemvbs/actions/workflows/badges.yml)

</details>

A Steem library written in VBScript for Windows Script Host. It reads accounts, wallets, followers, posts, blocks, and witnesses, converts between VESTS and STEEM, and estimates vote values. It can also vote and post: it signs those transactions in VBScript with a posting key and broadcasts them.

[Read the documentation on GitHub Pages](https://doctorlai.github.io/steemvbs/) | [Ask DeepWiki](https://deepwiki.com/doctorlai/steemvbs)

**Version: 0.0.3 (2026-12-11).** On that date, all 19 integration tests passed against `https://api.steemit.com`. `GetAccount_FollowersMVest` still fails, because its only data source, `steemdb.com`, no longer resolves; its test accepts that error. `Vote` and `Comment` were checked live only with transactions that the node verifies and then rejects ([how](#how-signing-is-tested)), not by publishing from a real account. Node.js is needed only for development tooling.

- [Requirements](#requirements)
- [Quick start](#quick-start)
- [Examples](#examples)
- [API reference](#api-reference)
- [Voting and commenting](#voting-and-commenting)
- [Development](#development)
- [Support and license](#support-and-license)

## Requirements

- Windows with `cscript.exe`, VBScript enabled, and `MSXML2.ServerXMLHTTP` available.
- A trusted Steem RPC endpoint for network methods. The default is `https://api.steemit.com`.
- No Node.js or npm dependencies to run the library.

Microsoft is deprecating VBScript, and some Windows installations disable or omit it. Follow your administrator's policy; this project does not enable it automatically.

## Quick start

Clone or download the repository, then run from its root:

```shell
cscript.exe //nologo steem.wsf examples\account.vbs
```

Put your script in a `.vbs` file and pass it to `steem.wsf`, which loads the library:

```vbscript
Dim client, account
Set client = New Steem
Set account = client.GetAccount("justyy")

If account Is Nothing Then
    WScript.Echo client.GetError
    WScript.Quit 1
End If

WScript.Echo account("name")
WScript.Echo client.GetAccount_Reputation("justyy")
WScript.Echo client.GetAccount_Balance("justyy")
```

`New Steem` uses `https://api.steemit.com`. To select another node, pass its URL or assign `Node`:

```vbscript
Dim client
Set client = (New Steem)("https://api.steemit.com")
' or, later:
client.Node = "https://api.steemit.com"
```

Network methods are synchronous, with 10-second resolve/connect timeouts and 30-second send/receive timeouts.

Strings keep non-ASCII text, but the console can garble it, as with the Chinese text in justyy's profile. To keep such text, write it to a UTF-16 file with `CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True)`.

## Examples

Run each script with `cscript.exe //nologo steem.wsf examples\<script>`. The account examples use justyy.

| Script                                                    | Shows                                                                 |
| --------------------------------------------------------- | --------------------------------------------------------------------- |
| [account.vbs](examples/account.vbs)                       | Voting power, reputation, profile, follower count, and witness votes  |
| [wallet.vbs](examples/wallet.vbs)                         | Balances, Steem Power, voting power, resource credits, and vote value |
| [posts.vbs](examples/posts.vbs)                           | Latest posts with payouts, votes, and comment counts                  |
| [chain.vbs](examples/chain.vbs)                           | Head block, the witness that signed it, and witness details           |
| [dynamic_properties.vbs](examples/dynamic_properties.vbs) | A raw RPC call for the median price                                   |
| [vote.vbs](examples/vote.vbs)                             | A signed 1% upvote, printed instead of broadcast by default           |
| [comment.vbs](examples/comment.vbs)                       | A signed reply, printed instead of broadcast by default               |

The vote and comment examples sign for your account when `STEEM_ACCOUNT` and `STEEM_POSTING_KEY` are set, and broadcast only when `STEEMVBS_BROADCAST` is `1`. Without the account settings, they sign for the `null` account with a published test key, and the node rejects the broadcast. See [Voting and commenting](#voting-and-commenting) before broadcasting from a real account.

## API reference

Methods that return an object (`GetAccount`, `GetContent`, `GetBlock`, `GetWitness`, `GetDynamicGlobalProperties`, `Vote`, and `Comment`) return `Nothing` on failure. Other network methods return `Null`. Check `GetError` before using a failed result. It describes the first failed request and is empty after a successful request or cache hit. Objects are `Scripting.Dictionary` instances with the RPC field names, and lists are VBScript arrays.

Amounts such as `"1.234 STEEM"` are parsed with `.` decimals, whatever the Windows locale.

### Accounts

| Method                          | Successful result                                                       |
| ------------------------------- | ----------------------------------------------------------------------- |
| `GetAccount(name)`              | Account object                                                          |
| `GetAccount_Profile(name)`      | Profile's `about` text, or an empty string                              |
| `GetAccount_Reputation(name)`   | Reputation score, e.g. 69.833 for a raw reputation of 95832978796820    |
| `GetAccount_Recovery(name)`     | Recovery account name                                                   |
| `GetAccount_WitnessVotes(name)` | Array of witness account names                                          |
| `GetAccount_VotingPower(name)`  | Voting power percentage, regenerated since the last vote, capped at 100 |

Voting power uses the legacy `voting_power` field and regenerates 20% per day from the UTC `last_vote_time`.

### Wallet

| Method                                    | Successful result                                                |
| ----------------------------------------- | ---------------------------------------------------------------- |
| `GetAccount_Balance(name)`                | Liquid STEEM                                                     |
| `GetAccount_SbdBalance(name)`             | Liquid SBD                                                       |
| `GetAccount_SavingsBalance(name)`         | STEEM in savings                                                 |
| `GetAccount_SavingsSbdBalance(name)`      | SBD in savings                                                   |
| `GetAccount_VestingShares(name)`          | Owned VESTS as a string, e.g. `"100.000000"`                     |
| `GetAccount_DelegatedVestingShares(name)` | Delegated VESTS as a string                                      |
| `GetAccount_ReceivedVestingShares(name)`  | Received VESTS as a string                                       |
| `GetAccountVests(name)`                   | Owned plus received minus delegated VESTS                        |
| `GetAccount_EffectiveSteemPower(name)`    | `GetAccountVests(name)` converted to STEEM                       |
| `GetAccount_ResourceCredits(name)`        | Resource credit percentage, regenerated since the last RC update |

Balances and Steem Power are numbers; the three vesting-share methods keep their historical string results. Resource credits regenerate fully in five days.

### Followers

| Method                            | Successful result                                       |
| --------------------------------- | ------------------------------------------------------- |
| `GetAccount_Followers(name)`      | Array of all follower names                             |
| `GetAccount_Following(name)`      | Array of all followed account names                     |
| `GetAccount_FollowersCount(name)` | Follower count from `condenser_api.get_follow_count`    |
| `GetAccount_FollowingCount(name)` | Following count from `condenser_api.get_follow_count`   |
| `GetAccount_FollowersMVest(name)` | SteemDB's follower vesting total; currently unavailable |

The list methods read every page of 1,000 accounts from `condenser_api.get_followers` or `get_following`. Large lists are slow because the JSON parser runs in VBScript: listing justyy's 7,109 followers took 28 seconds on 2026-12-10. The count can differ from the list length by a few accounts; justyy's follower count was 7,108.

`GetAccount_FollowersMVest` queries `https://steemdb.com/api/`, not `Node`. It returns `Null`, with a DNS error in `GetError`, while `steemdb.com` does not resolve.

### Posts and votes

| Method                             | Successful result                                                                    |
| ---------------------------------- | ------------------------------------------------------------------------------------ |
| `GetAccount_Posts(name, limit)`    | Array of the account's latest posts, newest first, without reblogs; `limit` is 1–100 |
| `GetContent(author, permlink)`     | Post or comment object; `Nothing` if it does not exist                               |
| `GetActiveVotes(author, permlink)` | Array of votes with `voter`, `percent`, `rshares`, and `time`                        |

Posts have fields such as `title`, `body`, `created`, `pending_payout_value`, `children` (comment count), and `active_votes`. `GetContent` also returns `net_votes`; post lists do not. Read amounts with `ParseAmount(post("pending_payout_value"))`.

Every post includes its votes and full body, so lists grow quickly. On 2026-12-10, 10 of justyy's posts were 116 KB and took 3 seconds to parse; 40 posts were 501 KB and took 12 seconds.

### Chain and witnesses

| Method               | Successful result                                                                                       |
| -------------------- | ------------------------------------------------------------------------------------------------------- |
| `GetHeadBlockNumber` | Latest block number                                                                                     |
| `GetBlock(num)`      | Block object with `witness`, `timestamp`, and `transactions`; `Nothing` if it has not been produced     |
| `GetWitness(name)`   | Witness object with `owner`, `url`, `votes`, `running_version`, and `total_missed`; `Nothing` otherwise |

Block timestamps are UTC.

### Conversions and vote values

| Method                                  | Successful result                                       |
| --------------------------------------- | ------------------------------------------------------- |
| `Steem_Per_MVests`                      | STEEM per 1,000 VESTS (historical unit; see below)      |
| `Vests_To_Steem(vests)`                 | STEEM for the given VESTS                               |
| `Steem_To_Vests(steem)`                 | VESTS for the given STEEM                               |
| `VestsToSp(vests)`                      | Same as `Vests_To_Steem`                                |
| `GetRewardFund`                         | Reward balance string without ` STEEM`                  |
| `GetRecentClaims`                       | `recent_claims` as returned by the node                 |
| `GetMedianPrice`                        | SBD per STEEM from the median price feed                |
| `GetAccount_UpvoteValue(name, vp, pct)` | Estimated SBD value of a vote at `vp`% power and `pct`% |

Despite its name, `Steem_Per_MVests` has always returned STEEM per 1,000 VESTS; multiply it by 1,000 for STEEM per million VESTS. The conversion methods account for this. On 2026-12-10, 1 STEEM converted to 1,605.9 VESTS.

`GetAccount_UpvoteValue` keeps the library's linear formula, `rshares / recent_claims * reward_balance * price`. The reward fund currently reports a `convergent_linear` author reward curve, which the formula does not apply, so treat the result as an estimate. It is not financial advice.

### Raw RPC

`GetDynamicGlobalProperties(api, params, id)` calls any RPC method and returns the whole response object. `params` can be a JSON array or object string, which is sent unchanged, or an account name, which is sent as the legacy `[[name]]` parameter. Empty parameters are omitted. The original spelling, `GetDynamicGlobalPeroperties`, remains supported.

This lists the first three accounts justyy delegates to, a call without a wrapper method:

```vbscript
Dim client, response, delegation
Set client = New Steem
Set response = client.GetDynamicGlobalProperties("condenser_api.get_vesting_delegations", "[""justyy"","""",3]", 1)
If response Is Nothing Then
    WScript.Echo client.GetError
Else
    For Each delegation In response("result")
        WScript.Echo delegation("delegatee") & ": " & client.ParseAmount(delegation("vesting_shares")) & " VESTS"
    Next
End If
```

Send `"{}"` for appbase `database_api` methods without parameters. When they were omitted, `api.steemit.com` rejected 7 of 80 sampled `database_api.get_dynamic_global_properties` calls with `Bad Cast`.

### Client settings, caching, and errors

| Member                 | Behavior                                                                                    |
| ---------------------- | ------------------------------------------------------------------------------------------- |
| `(New Steem)(url)`     | Creates a client for `url`; `New Steem` uses `https://api.steemit.com`                      |
| `Node`                 | Gets or sets the RPC endpoint; an empty string selects the default                          |
| `Cache`                | `True` by default; `False` bypasses cache reads                                             |
| `ClearCache`           | Clears the cached account and SteemDB responses                                             |
| `CachedAccount`        | Cached account object, or `Nothing`                                                         |
| `CachedAccountSteemDB` | Last raw SteemDB response, or `Null`                                                        |
| `GetError`             | Diagnostic for the last failure, or an empty string                                         |
| `GetVersion`           | Library version, e.g. `0.0.3`                                                               |
| `Transport`            | Set-only; replaces MSXML with a compatible synchronous object, or `Nothing` for the default |

`GetAccount` always sends a request. Other methods that read the account object (account, balance, vesting-share, Steem Power, recovery, and reputation methods) reuse the last account response for the same account, ignoring case. Assigning `Node` or `Transport` clears the caches. Follower, resource-credit, post, chain, and conversion requests are not cached.

Failed HTTP responses report the status and the first 200 characters of the body. RPC errors start with the node's message, followed by the whole error object. A transport set with `Set client.Transport = adapter` must implement `setTimeouts`, `open`, `setRequestHeader`, `send`, `status`, and `responseText`; the offline tests use one. Read methods need no credentials. `Vote` and `Comment` take a private key, which is used only to sign locally.

### Utilities

```vbscript
Dim util, format, client, json, value
Set util = New Utility
Set format = New Formatter
Set client = New Steem
Set json = New VbsJson

WScript.Echo util.ValidateAccountName("justyy")
WScript.Echo format.Reputation(95832978796820)
WScript.Echo util.GetUrlFromCommentPermLink("re-tvb-re-justyy-re-tvb-45qr3w-20171011t144205534z")
WScript.Echo client.ParseAmount("14.161 SBD")

Set value = json.Decode("{""tags"":[""steem"",""vbscript""],""votes"":2}")
WScript.Echo value("tags")(1) & " " & json.Encode(value)
```

| Member                                          | Behavior                                                                                           |
| ----------------------------------------------- | -------------------------------------------------------------------------------------------------- |
| `Utility.ValidateAccountName(name)`             | Empty for a valid account name; otherwise a validation message                                     |
| `Utility.InArray(needle, array)`                | Whether the array contains `needle`, ignoring surrounding spaces                                   |
| `Utility.GetUrlFromCommentPermLink(link)`       | Parent post URL for historical `re-author-...` reply permlinks; empty for other permlinks          |
| `Utility.CreateSuggestedPassword`               | 32 random letters and digits from VBScript's non-cryptographic `Rnd`                               |
| `Formatter.Reputation(raw)`                     | Reputation score from a raw reputation number or string                                            |
| `Steem.ParseAmount(value)`                      | Number from `"1.234 SBD"`, a number, or an appbase asset object, independent of the Windows locale |
| `VbsJson.Decode(text)`, `VbsJson.Encode(value)` | JSON objects become `Scripting.Dictionary` instances and arrays become VBScript arrays, and back   |

**Do not use `CreateSuggestedPassword` for wallet keys or security-sensitive passwords.** It is kept for compatibility.

## Voting and commenting

`Vote` and `Comment` build a transaction, sign it in VBScript with a posting key, and broadcast it to `Node` with `condenser_api.broadcast_transaction_synchronous`. Only the signed transaction leaves the computer. The library does not send, log, or store the key.

| Member                                                                                           | Behavior                                                                                                                                                  |
| ------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Vote(voter, author, permlink, weight, postingKey)`                                              | Votes `weight` percent, from -100 to 100, rounded to 0.01. Negative weights downvote; 0 removes an earlier vote                                           |
| `Comment(author, permlink, parentAuthor, parentPermlink, title, body, jsonMetadata, postingKey)` | Publishes a reply, or a post when `parentAuthor` is empty and `parentPermlink` is the main tag. Reusing an author's `permlink` edits that post or comment |
| `DryRun`                                                                                         | `False` by default. When `True`, `Vote` and `Comment` return the signed transaction instead of broadcasting it                                            |
| `ChainId`                                                                                        | Chain ID as 64 hexadecimal characters. The default, 64 zeros, is Steem's mainnet                                                                          |

A broadcast returns after the transaction is included in a block. The result has the transaction `id`, `block_num`, `trx_num`, and `expired`. On failure, `Vote` and `Comment` return `Nothing`, and `GetError` gives the reason: an invalid key or weight, a request failure, or the node's rejection, such as voting too often or running out of resource credits.

```vbscript
Dim client, key, result
key = CreateObject("WScript.Shell").Environment("PROCESS")("STEEM_POSTING_KEY")
Set client = New Steem
Set result = client.Vote("youraccount", "steemit", "firstpost", 50, key)
If result Is Nothing Then
    WScript.Echo client.GetError
Else
    WScript.Echo "Voted in block " & result("block_num")
End If
```

Before broadcasting from a real account:

- **Use the posting key**, a WIF string starting with `5`. Owner and active keys also satisfy posting authority, but they control funds and account recovery. Read the key from the environment or a protected file, not from the script or its command line.
- **Votes and comments are public and permanent.** A vote can be changed and a comment edited, but the chain keeps the history. Votes use voting mana, and every transaction uses resource credits.
- **Use `DryRun` to check a transaction first.** A transaction expires 60 seconds after the head block it references.
- **Check before retrying a timed-out broadcast.** The node may have accepted it, so use `GetActiveVotes` or `GetContent` first.
- **Signing takes about a second.** On the development machine, 20 signatures took 0.53 to 2.13 seconds, with a median of 0.59. SteemVBS produces the stricter canonical signatures that steem-js also produces. That form rejects about half of the RFC 6979 nonces, so some signatures take two or more attempts. Hashing a 10 KB body adds about 0.2 seconds.

Titles and bodies can contain any Unicode text, including emoji; requests escape non-ASCII characters. WSH reads `.vbs` files in the system ANSI code page, so build other text with `ChrW` or read it from a UTF-8 file with `ADODB.Stream`. Other operations, such as transfers, follows, reblogs, and beneficiaries, are not supported.

### How signing is tested

`lib/signing.vbs` implements SHA-256, HMAC-SHA-256, secp256k1, RFC 6979 nonces, low-S canonical signatures, WIF decoding, and serialization of vote and comment operations. The offline tests compare it against two independent sources: serialized bytes from the node's `condenser_api.get_transaction_hex`, and signatures from a reference signer built on [`@noble/curves`](https://github.com/paulmillr/noble-curves), a development dependency only. The cases in [`tests/fixtures/signing.json`](tests/fixtures/signing.json) include a downvote, Unicode text with a surrogate pair, a body longer than 127 bytes, and signatures that needed up to four nonces.

The live test [`tests/test_write.vbs`](tests/test_write.vbs) signs a vote and a comment for the `null` account with the published fixture key. `null` has no keys, so the node always rejects these transactions. Its error names the public key it recovered from the signature, and the test checks that this is the fixture key, which confirms serialization and signing end to end without changing the chain.

The signer is not constant-time; see [SECURITY.md](SECURITY.md).

## Development

With Node.js 22.20.0 or newer and npm installed:

```shell
npm ci --ignore-scripts
npm test
npm run coverage
npm run check
npm run build
```

`check` runs format checks, lint, offline tests with an **80% minimum procedure coverage overall and per measured library file**, and the ZIP and Pages builds. Coverage is measured in native VBScript, not inferred from JavaScript tooling tests. It does not measure line or branch coverage. Run native tests on Windows, or on WSL with working `cscript.exe` interoperability.

The live tests in `tests\` call `api.steemit.com` and are not part of offline CI. Run them all with `npm run test:integration` or `run_tests.cmd`, or one at a time with `tests.wsf`, which loads the library and the assertions:

```shell
cscript.exe //nologo tests.wsf tests\test_wallet.vbs
```

`build` creates `dist/steemvbs-0.0.3.zip`, a reproducible archive of the library, examples, and documentation. CI uploads this ZIP as the source distribution. Coverage appears in the job summary and, for same-repository pull requests, in a bot comment. Fork and Dependabot pull requests get the summary only.

`npm run build:pages` renders this README as a static site in `dist/pages/`, with the Google Analytics and AdSense scripts enabled in [site.config.json](site.config.json). After all CI checks pass on `main`, CI deploys it to [doctorlai.github.io/steemvbs/](https://doctorlai.github.io/steemvbs/). See [GitHub Pages setup](CONTRIBUTING.md#github-pages) for the one-time repository setting, local preview, and these settings.

Full commands, coverage details, and contribution guidance are in [CONTRIBUTING.md](CONTRIBUTING.md). The JavaScript-percentage badge is generated from GitHub language byte counts and committed only to the `badges` branch after a workflow run on `main`.

## Support and license

- [Support](SUPPORT.md) and [issue tracker](https://github.com/doctorlai/steemvbs/issues)
- [Security](SECURITY.md) and [privacy](PRIVACY.md)
- [Changelog](CHANGELOG.md) and [contributing](CONTRIBUTING.md)
- [MIT license](LICENSE); the bundled JSON parser retains its original author attribution
