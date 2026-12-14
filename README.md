# Canary Outlook integration

Source, tests and build tools for two separate Outlook integrations:

| Component | Purpose | Installation |
| --- | --- | --- |
| [Outlook browser add-in](src/outlook-addin/) | Work with Canary from inside Outlook, including filing email and attaching documents. | Canary hosts a pinned web bundle; install its manifest in supported Outlook clients. |
| [Classic Outlook desktop helper](desktop-helper/README.md) | Open Canary's stored `.eml` copy directly in classic Outlook, even if the original mailbox message is unavailable. | Install the Windows helper for each user who needs this action. |

The helper does not install the add-in, and the add-in does not install the helper. Authentication and mail APIs remain in Canary CMS. This repository change does not deploy either component.

## Desktop helper

See the [helper guide](desktop-helper/README.md) for requirements, setup, updates, troubleshooting and removal. Build and test on Windows with .NET Framework 4.8 or later:

```powershell
./desktop-helper/build.ps1
```

This runs 35 checks and produces `desktop-helper/build/CanaryClassicOutlook.zip`. The current helper is unsigned and supports classic Outlook only. The [source record](desktop-helper/SOURCE.md) identifies the working build imported here.

## Add-in build and test

Requires Node.js 20 or later; core tests and build have no npm dependencies.

```sh
npm test
CANARY_PUBLIC_URL=https://canary.example.org npm run build
```

`dist/site/` contains the static site fragment. `dist/bundle.json`, `hosting.mjs` and `lock.json` are the CMS build input. The lock records this repository's commit and SHA-256 digests. Build from a clean committed checkout when updating the CMS pin. Without CANARY_PUBLIC_URL the manifest retains its existing template origin, as the CMS did previously.

## Hosting contract

Preserve `/outlook-addin/manifest.xml`, the task/compose/command pages, `/outlook-addin/auth-callback.html`, `/icons/icon{16,32,64,80,128}.png`, and `/.well-known/microsoft-officeaddins-allowed.json` on the existing CMS HTTPS origin. Manifest identity, version 1.0.30.0, permissions, Office.js CDN reference, runtime query versions and callback paths are unchanged. Do not install the same add-in ID at a new origin as part of this source move.

The server's authentication, Graph and mail-plugin APIs, `/connect/mail-plugin` UI and nginx routing remain in canarycms. Shared icon copies are included to make this build self-contained; changes require coordination with CMS branding.

## Update the CMS pin

1. Review source changes and run tests here.
2. Commit, then build from the clean checkout.
3. Copy dist/bundle.json, dist/hosting.mjs and dist/lock.json into the CMS `frontend/vendor/canary-outlook/` directory in a reviewed change. Do not edit generated public/outlook-addin files.
4. Run the CMS frontend build and tests with its existing CANARY_PUBLIC_URL. The adapter verifies the pin, stages assets before Vite, then renders and checks the full hosted bundle after Vite.

GitHub Actions is currently disabled at repository level. A [Windows helper workflow](.github/workflows/classic-outlook.yml) is prepared for builds and downloadable artifacts if Actions is enabled later; it does not publish releases or deploy anything. No deployment, Microsoft admin registration or live mailbox testing is automated by this repository. Optional browser fixtures require Playwright and Chromium; see tests/browser.cjs. The source licence remains in SOURCE-LICENSE.txt.
