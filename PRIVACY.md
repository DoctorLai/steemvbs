# Privacy

SteemVBS does not include analytics, advertising, telemetry, browser storage, or a hosted backend.

## Network requests

Calling a `Steem` network method sends the requested public account name or RPC parameters to the configured Steem RPC endpoint. The default is `https://api.steemit.com`. `GetAccount_FollowersMVest` also queries `https://steemdb.com/api/`, which did not resolve on 2026-12-10.

These third-party operators receive your IP address and request data and apply their own logging and privacy policies. Do not include secrets or private information in account names or RPC parameters. Read-only blockchain data may itself be public.

## Local data

The library caches account responses in memory for the lifetime of the `Steem` instance. `ClearCache` removes cached responses, and `Cache = False` bypasses reads from the cache. The library does not write those responses to disk. Your own scripts may print or save data.

Offline tests use synthetic fixtures and a fake transport. Development tools create local coverage output and source ZIP archives. CI publishes a coverage summary, may post a coverage comment on a pull request, and retains the source ZIP as a build artifact. It does not upload raw coverage files.

GitHub, npm, and badge providers handle requests made when visiting the repository or installing development dependencies under their own policies.
