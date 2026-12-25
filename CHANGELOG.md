# Changelog

## 0.1.2 — 2026-12-25

- Added optional automatic signature insertion for new messages, replies, and forwards.
- Added the Outlook event runtime with synchronous handler registration followed by explicit `Office.onReady()` initialization. The explicit readiness call fixed the observed case where Outlook logged a registered handler but did not invoke it.
- Added silent NAA and Graph profile retrieval for automatic insertion while retaining interactive NAA in the task pane.
- Added configurable Aptos-first typography, contact styles, embedded logo and circular profile photo handling, and signature/image size safeguards.
- Added generic, privacy-safe event diagnostics controlled by `debug` for detailed progress logs.
- Added an Oracle static build under `/zignero/`, a separate test manifest, and an origin-root event NAA allowlist. Existing diagnostic and Microsoft reference publications remain separate.
- Confirmed Outlook Web and Outlook for Mac manually. New Outlook for Windows and Classic Outlook for Windows remain unverified.
