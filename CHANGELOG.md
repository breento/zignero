# Changelog

## Unreleased — v0.1.3 HTML compatibility

- Reworked the universal signature layout to use table-cell spacing instead of text-element margins, with explicit point-based line heights derived from configured font sizes.
- Added limited MSO line-height and table-spacing rules for Classic Outlook's Word-based renderer, without fixed text-cell heights or a client-specific template.
- Centered contact icon and text cells vertically, removed icon-cell top padding, and kept matching line heights and compact row spacing.
- Added rendering regressions for spacing, line heights, icon alignment, and the signature size limit. Manual confirmation of the latest icon alignment in Classic Outlook is still pending.
- Updated the compatibility matrix with Windows 11 ARM results: New Outlook manual/automatic insertion and formatting work; Classic Outlook manual insertion works, automatic insertion remains unresolved.

## 0.1.2 — 2026-12-25

- Added optional automatic signature insertion for new messages, replies, and forwards.
- Added the Outlook event runtime with synchronous handler registration followed by explicit `Office.onReady()` initialization. The explicit readiness call fixed the observed case where Outlook logged a registered handler but did not invoke it.
- Added silent NAA and Graph profile retrieval for automatic insertion while retaining interactive NAA in the task pane.
- Added configurable Aptos-first typography, contact styles, embedded logo and circular profile photo handling, and signature/image size safeguards.
- Added generic, privacy-safe event diagnostics controlled by `debug` for detailed progress logs.
- Added an Oracle static build under `/zignero/`, a separate test manifest, and an origin-root event NAA allowlist. Existing diagnostic and Microsoft reference publications remain separate.
- Confirmed Outlook Web and Outlook for Mac manually. New Outlook for Windows and Classic Outlook for Windows remain unverified.
