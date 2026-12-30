# Privacy

The SteemVBS library does not include analytics, advertising, telemetry, browser storage, or a hosted backend. The [documentation site](#documentation-site) loads Google Analytics and Google AdSense.

## Network requests

Calling a `Steem` network method sends the requested public account name or RPC parameters to the configured Steem RPC endpoint. The default is `https://api.steemit.com`. `GetAccount_FollowersMVest` also queries `https://steemdb.com/api/`, which did not resolve on 2026-12-10.

These third-party operators receive your IP address and request data and apply their own logging and privacy policies. Do not include secrets or private information in account names or RPC parameters. Read-only blockchain data may itself be public.

`Vote` and `Comment` send a signed transaction to the configured node, which relays it to the Steem network. Once it is in a block, the voter or author, the target post, and any title, body, and metadata are public and permanent; editing a comment adds a new version. The private key is not transmitted.

## Local data

The library caches account responses in memory for the lifetime of the `Steem` instance. `ClearCache` removes cached responses, and `Cache = False` bypasses reads from the cache. The library does not write those responses or private keys to disk. Your own scripts may print or save data.

Offline tests use synthetic fixtures, a fake transport, and a published test key that controls no account. Development tools create local coverage output and source ZIP archives. CI publishes a coverage summary, may post a coverage comment on a pull request, and retains the source ZIP as a build artifact. It does not upload raw coverage files.

GitHub, npm, and badge providers handle requests made when visiting the repository or installing development dependencies under their own policies.

## Documentation site

The documentation site at `https://doctorlai.github.io/steemvbs/` is hosted on GitHub Pages. Visiting it sends requests to GitHub and, for the README's badge images, to the badge providers. The site also loads two Google services, each of which can be turned off in `site.config.json`:

- **Google Analytics** measures visits. The [shared script](https://doctorlai.github.io/ga.js) from `doctorlai.github.io` loads Google Tag Manager from `www.googletagmanager.com` on HTTPS pages.
- **Google AdSense** shows ads using Google's script from `pagead2.googlesyndication.com`.

Google may receive your IP address, browser and device details, and the page URL. It may use cookies or similar technologies to measure visits and ad performance. Google and its advertising partners may use cookies to personalize ads based on your previous visits to this site or other sites, subject to applicable consent choices.

You can [opt out of personalized Google ads](https://adssettings.google.com/partnerads) and [manage your choices for other participating ad providers](https://youradchoices.com/control). You may still see non-personalized ads.

See [how Google uses information from sites or apps that use its services](https://policies.google.com/technologies/partner-sites), [Google's advertising privacy information](https://policies.google.com/technologies/ads), and the [Google Privacy Policy](https://policies.google.com/privacy).
