# Changelog

## Unreleased — v0.1.3

- Reworked the universal signature layout to use table-cell spacing instead of text-element margins, with explicit point-based line heights derived from configured font sizes.
- Added limited MSO line-height and table-spacing rules for Classic Outlook's Word-based renderer, without fixed text-cell heights or a client-specific template.
- Centered contact icon and text cells vertically, removed icon-cell top padding, and kept matching line heights and compact row spacing. Manual Classic Outlook testing found a small vertical icon alignment offset remains.
- Added browser-independent JPEG/PNG avatar processing for the JavaScript-only Classic Outlook event runtime, retaining the existing Canvas route in browser runtimes.
- Replaced the PNG codec that required missing `TextEncoder`/`TextDecoder` globals with pinned UPNG 2.2.2 and removed the duplicate Pako 1 dependency. Added PNG chunk CRC validation to retain input integrity checking.
- Manually tested Classic Outlook on Windows 11 ARM: automatic event activation, silent NAA, Graph profile and photo retrieval, and full automatic signature insertion with a circular transparent avatar succeeded.
- Added regression coverage for browserless JPEG processing, PNG transparency and CRC validation, color reduction, output size, and signature insertion. Retained reproducible isolated Classic diagnostic, JPEG, and PNG probes.
- Updated the compatibility matrix with the tested New Outlook and Classic Outlook Windows 11 ARM results. Other Windows configurations are not represented as tested.

## 0.1.2 — 2026-12-25

- Added optional automatic signature insertion for new messages, replies, and forwards.
- Added the Outlook event runtime with synchronous handler registration followed by explicit `Office.onReady()` initialization. The explicit readiness call fixed the observed case where Outlook logged a registered handler but did not invoke it.
- Added silent NAA and Graph profile retrieval for automatic insertion while retaining interactive NAA in the task pane.
- Added configurable Aptos-first typography, contact styles, embedded logo and circular profile photo handling, and signature/image size safeguards.
- Added generic, privacy-safe event diagnostics controlled by `debug` for detailed progress logs.
- Added an Oracle static build under `/zignero/`, a separate test manifest, and an origin-root event NAA allowlist. Existing diagnostic and Microsoft reference publications remain separate.
- Confirmed Outlook Web and Outlook for Mac manually. New Outlook for Windows and Classic Outlook for Windows remain unverified.
