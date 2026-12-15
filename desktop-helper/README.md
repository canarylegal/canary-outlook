# Outlook desktop helper

This Windows helper opens Canary's stored `.eml` copy directly in Classic or New Outlook. It does not depend on the original message still existing in the mailbox, Microsoft Graph, or a running web add-in. The web app uses the `canary-outlook:` protocol after obtaining its existing short-lived, file-scoped download token.

**This helper supports Classic and New Outlook on Windows. It does not launch Outlook on the web or macOS.** Install it once for each Windows user account that needs to open saved Canary emails. The browser add-in is separate: it provides filing and attachment features inside Outlook; this helper opens the stored email copy from Canary.

The imported build was confirmed to open a saved email in classic Outlook on Windows against the Ashbourne & Finch demo. Its 35 automated Windows checks passed in Core before this source import. Further acceptance testing is required before wider distribution; the full acceptance checklist below has not been certified. CI does not have Outlook installed and cannot prove that an Outlook window opens.

## Install on a test Windows computer

1. Use `CanaryOutlook.zip` built from a reviewed revision of this repository, or the `outlook-desktop-helper` artifact when GitHub Actions is enabled. Extract the ZIP to a folder before running it. See [Build](#build) below.
2. Run `CanaryOutlook.exe`. Enter your Canary HTTPS origin, e.g. `https://demo.canarylegalsoftware.co.uk`. Choose **Classic Outlook** or **New Outlook**. Classic uses the detected `OUTLOOK.EXE`; New Outlook is detected through its installed Microsoft package and registered `.eml` handler.
3. Choose **Install helper**. This registers the protocol for the current Windows user only. Existing installations default to Classic until explicitly switched. The previous Classic executable setting is retained when switching to New Outlook. No administrator rights, Microsoft password, mailbox permissions or PowerShell execution-policy changes are required.
4. With the matching Core frontend deployed, select Mail program → Outlook in Canary. Open a stored email and choose **Open in Outlook**. Accept the browser's external-application prompt.

The build is currently unsigned. Follow your organisation's normal software approval/signing process; do not disable Windows protections. A signed installer is needed for general distribution.

## Acceptance test

Use a disposable, non-confidential email with a known sender, timestamp, body, inline image and attachment. Check opening when Outlook is already running and when it is closed, and when the original email has been removed from the mailbox. Verify the email opens for reading, preserves its content and attachments, and does not create a mailbox item or send anything. Repeat with a saved sent email. Reject the browser prompt once and verify the preview remains usable. Test an expired link, a revoked case permission, and a wrong configured origin. Confirm the separate Download .eml button still works.

The web page cannot prove an external program opened successfully; it reports only that it dispatched the request. The helper displays the failed step (download, Internet-zone marking or Outlook launch) and safe Windows/network error codes without including tokens, URLs, paths or email contents. Download errors include the HTTP status when available.

To update the helper, close any error dialog, extract the new build into a separate folder and run it. Choose **Install helper** again; this replaces the installed executable and keeps the Canary site address. The helper targets .NET Framework 4.8 and uses Windows device-path syntax to retain the Internet-zone marker without legacy path parsing rejecting the NTFS stream.

## Troubleshooting

- **Setup fails with `0x80070020`:** another process has the installed helper open. Close all helper setup/error windows. If necessary, end remaining `CanaryOutlook.exe` processes in Task Manager, then run the newly extracted helper and choose **Install helper** again. Do not replace files while the old helper is running. Outlook and the browser can remain open.
- **Nothing launches from Canary:** check that the helper is installed for the current Windows account, that Canary's mail preference is Outlook desktop, and that the browser permits the `canary-outlook:` handoff. The website can confirm dispatch only, not that Outlook opened.
- **Download error:** reopen the email in Canary to obtain a fresh opening link. Check this PC's connection and retain the HTTP/network code shown by the helper. Do not share signed opening links.
- **Internet-file protection error:** check access to the local Canary cache. The helper retains Windows Internet-zone handling; do not disable security protections to work around it.
- **Outlook launch error:** open your selected Outlook normally. For Classic, rerun setup and check the `OUTLOOK.EXE` path. For New Outlook, confirm it is installed for this Windows account and can open `.eml` files through Windows Open with. Retain the Windows error code if it persists.

## Boundaries and retention

Only the configured HTTPS origin and the precise `/api/cases/{uuid}/files/{uuid}/eml-open?token={JWT}` endpoint are allowed. Redirects, credentials in URLs, alternate commands, extra parameters and non-email responses are rejected. Downloads are capped at 100 MB. Existing server authentication, case access and expiry rules apply. No persistent API token is stored.

The exact email bytes are stored under `%LOCALAPPDATA%\Canary\ClassicOutlook\Cache`, with random filenames and an Internet-zone marker. Classic uses `OUTLOOK.EXE /eml` with a fixed command and no command interpreter. New Outlook uses Windows `ShellExecuteEx` with an explicit `.eml` ProgID whose AppUserModelID matches Microsoft's Outlook package. It does not use the default `.eml` application, hard-code a versioned WindowsApps path, or pass executable arguments. Windows security prompts and Internet-zone checks remain enabled. Copies older than 24 hours are removed on the next opening request; files Outlook still holds are retried later. Copies remain on an inactive computer until the helper is used again or uninstalled.

Run the installed `CanaryOutlook.exe --uninstall` to remove its protocol registration, configuration and unlocked cached copies. Then delete the helper folder. It does not change the default `.eml` association or Outlook security settings.

## Build

On Windows with .NET Framework 4.8 or later, run `./desktop-helper/build.ps1`. This uses the OS framework compiler, without package downloads. Run it from the repository root using Windows PowerShell. It compiles and runs all 66 checks before producing `desktop-helper/build/CanaryOutlook.zip`. Build output is ignored by Git.

The same command is prepared in [the Windows workflow](../.github/workflows/classic-outlook.yml). Actions is currently disabled at repository level, so no workflow or artifact is produced here until it is enabled. The Node.js add-in build does not include or distribute this helper. See [source provenance](SOURCE.md) for the imported version and its existing Windows test run.

## New Outlook validation and unattended setup

Version 1.1.0 adds the New Outlook choice while retaining the existing protocol, scoped-download validation, Internet-zone marker and cache retention. The `ClassicOutlook` folder name is kept for upgrade compatibility.

On an authorised test machine, `CanaryOutlook.exe --install-new https://your-canary-origin.example` installs for the current user without the setup form. It requires New Outlook's registered `.eml` support and refuses to take over a protocol owned by another application. Normal interactive setup supports both clients. Back up the installed helper and configuration before replacing a working installation. No default associations or Office policies are changed.

Windows acceptance (15 December 2026): New Outlook 1.2026.1201.200 opened a synthetic MIME message with the expected sender, body and attachment visible. The complete Canary **Open in Outlook** flow also opened an existing stored QA email with accented characters, paragraph spacing and its `.eml` attachment intact. The downloaded copy retained its Internet-zone marker. All 66 automated checks passed. File activation success alone is not a claim that reply, forward or mailbox filing were tested. Classic launch argument tests remain unchanged; the existing Classic app was not reconfigured or restarted.
