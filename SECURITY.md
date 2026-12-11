# Security Policy

## Supported versions

Security fixes target the latest 0.1.x release.

## Reporting a vulnerability

Please report suspected vulnerabilities privately through the repository's
**Security → Advisories → Report a vulnerability** flow, or by opening a minimal
issue that asks for a private channel (do not include workbook contents or
personal data in a public issue).

## Boundary

- The Host actions are admitted by DSH's own Connection service (Host/Origin
  fence and browser session cookie).
- A relative path stays inside the Session workspace; an absolute path is the
  file the Sidebar opened. The plugin never creates, moves or deletes any other
  file.
- The Python sidecar reads the workbook locally; it makes no network calls and
  uploads nothing.
- Writes are version-guarded and atomic. A file changed outside the editor is
  reported as `conflict` instead of being overwritten.
- The package rejects unsafe zip part names, oversized packages and suspicious
  compression ratios before parsing a workbook.
