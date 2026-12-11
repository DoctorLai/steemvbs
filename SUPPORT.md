# Support

Read the [README](README.md) for examples and [CONTRIBUTING.md](CONTRIBUTING.md) for development and tests.

For bugs or usage questions, [open an issue](https://github.com/doctorlai/steemvbs/issues/new). Include:

- The SteemVBS version or commit, Windows version, and `cscript.exe` version.
- The command, a minimal script, and the complete error message, including `Steem.GetError` for failed requests.
- The RPC endpoint and whether the problem also occurs with caching disabled.

Remove private keys, credentials, and private information before posting. If a key was exposed, change it in your wallet. Use [SECURITY.md](SECURITY.md) for vulnerability reports.

The library calls Steem RPC methods on the configured node, and `GetAccount_FollowersMVest` calls the third-party SteemDB API, which stopped resolving by December 2026. These services can change or become unavailable independently of this repository. The live integration tests check current behavior; they are not availability guarantees. No hosted service or response-time commitment is provided.
