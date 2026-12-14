# Helper source provenance

Imported from `canarylegal/canarycms` commit `db327c59897d0a223fb544c8a991ab212bfea0cb`, directory `deploy/classic-outlook/`.

`CanaryOutlook.cs`, `Tests.cs` and `build.ps1` are copied without changes. The documentation is adapted to this repository. Core's browser handoff and short-lived, file-scoped download endpoint remain in Core; this PR does not remove or modify its existing helper copy or deploy anything.

The uploaded `CanaryClassicOutlookv2.zip` was identical to the tested upstream build:

- SHA-256: `32be675197f5affe8d1c780d418cb5780d7036703164fa1ad1b7f73005724604`
- [Windows build and 35 passing checks](https://github.com/canarylegal/canarycms/actions/runs/49191199173)
- User confirmed saved-email opening in classic Outlook on Windows after closing the old helper before updating.

This PR replaces the opaque ZIP in the source tree with its source, tests and build instructions. Generate future ZIPs from reviewed commits; distribute them as build artifacts or reviewed releases rather than committing binaries. No release or new licence grant is made by this import. The repository's existing licence notices apply.
