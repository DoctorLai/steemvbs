# Security

## Supported versions

Security fixes are applied to the latest code on `main`. Earlier snapshots are not maintained separately. Upgrade to the latest source distribution before reporting a problem.

## Reporting a vulnerability

Use [GitHub private vulnerability reporting](https://github.com/doctorlai/steemvbs/security/advisories/new) if the repository has it enabled. If it is unavailable, open an issue requesting a private reporting channel without disclosing the vulnerability details. Do not include passwords, private keys, access tokens, or personal account data in public issues.

Include the affected revision, Windows and Script Host versions, a minimal reproduction, and the expected behavior through the private channel. There is no guaranteed response time.

## Safe use

- This library provides read-only queries. It does not sign or broadcast transactions.
- Never pass private keys or wallet passwords to examples, RPC methods, logs, or bug reports.
- `Utility.CreateSuggestedPassword` uses VBScript's non-cryptographic `Rnd` generator. It is retained for compatibility and must not be used to generate wallet keys or security-sensitive passwords.
- Use trusted HTTPS RPC nodes. The node operator receives your request and can return incorrect data.
- Treat legacy vote-value estimates as historical calculations, not financial advice or current-chain guarantees.
- Run only trusted `.vbs` and `.wsf` files. Windows Script Host executes them with your user's permissions; `Include` is not a sandbox.
- VBScript is deprecated by Microsoft. Do not bypass an organization's policy that disables Windows Script Host.
