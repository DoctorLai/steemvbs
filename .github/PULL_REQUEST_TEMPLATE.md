## Changes

Describe the behavior changed and the reason. Link any related issue.

## Verification

- [ ] `npm ci --ignore-scripts` and `npm run check` pass on Windows with VBScript enabled.
- [ ] Added focused offline regression tests for changed behavior.
- [ ] Existing public method names and successful return values remain compatible.
- [ ] Updated relevant documentation and the changelog.
- [ ] No credentials, private account data, or live-network dependencies were added to tests.
- [ ] Signing changes pass the reference tests. Fixtures were regenerated with `npm run fixtures:signing` only if serialization changed. Live tests sign only for the `null` account with the published test key.

Note any live integration tests run separately, including the endpoint and any failures.
