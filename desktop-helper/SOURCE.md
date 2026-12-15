# Helper source provenance

The current helper is version 1.1.0 and supports both Classic and New Outlook. It replaces the Classic-only implementation in this directory; there is one maintained helper source and one `CanaryOutlook.zip` build.

The original Classic implementation came from `canarylegal/canarycms` commit `db327c59897d0a223fb544c8a991ab212bfea0cb`, directory `deploy/classic-outlook/`. The New Outlook implementation, tests and build script come unchanged from local development commit `1358436c6740e7f4530db41e9a4fa67b9fe407ca` (`Support opening stored emails in New Outlook on Windows`). It adds explicit Windows file-association activation, client selection, backward-compatible settings and 31 additional checks, for 66 checks in total.

Core's browser handoff and short-lived, file-scoped download endpoint remain in Core. No Core or deployment changes are needed for this source replacement. Existing helper installations use the same protocol and configuration directory; missing client selection defaults to Classic, and users can select New Outlook in setup. The original directory name is retained for upgrade compatibility.

See the helper README for the Windows acceptance results and outstanding acceptance checklist. Build ZIPs from reviewed source; do not commit opaque binaries. The existing repository licence notices apply.
