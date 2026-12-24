# Security

## Supported versions

Only the [latest release](https://github.com/henedl/clipgen/releases/latest) gets fixes.

## Reporting a vulnerability

Report it privately through
[Security → Report a vulnerability](https://github.com/henedl/clipgen/security/advisories/new).
Do not open a public issue.

Include the clipgen version, your operating system, and steps to reproduce.

## Scope

clipgen runs on your own machine, and recordings and transcripts stay on disk. Its web tools
are served on `127.0.0.1` unless you share them on your network (Settings → Collaboration, or
`--host`). Sharing has no passwords: anyone who can reach the computer can open the study.
Reports that matter most:

- A web page or a file (spreadsheet, video, manifest) that makes clipgen run code or
  read or write outside its input and output folders. A `Filename` row may name a video
  elsewhere, except while sharing.
- The in-app updater accepting a download it should reject.
- PII redaction leaving text it claims to hide.

## Verifying a download

Release files after v0.19.0 carry a build provenance attestation, signed by the GitHub
Actions run that built them:

```sh
gh attestation verify clipgen-<version>-macos.dmg --repo henedl/clipgen
```
