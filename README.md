# USS-Daniel Portal

Public static frontend for the customer diagnostics intake flow. This repo
holds **no customer data** — it's just the page, script download, and client
JS. All customer registrations, uploads, the access-code check, and the
`ACCESS_CODES` secret live in the private
[USS-Daniel](https://github.com/ahmedadeyemi-cts/USS-Daniel) repo, triggered
via its `intake.yml` GitHub Actions workflow.

Served via GitHub Pages from this repo's root.

See the [USS-Daniel README](https://github.com/ahmedadeyemi-cts/USS-Daniel#readme)
for setup (access codes secret, the fine-grained PAT that goes in `config.js`
here, and the security notes about that token being publicly visible).
