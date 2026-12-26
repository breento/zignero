# Changelog

## 0.1.3 — 2026-12-26

- Reworked the universal signature layout to use table-cell spacing instead of text-element margins, with explicit point-based line heights derived from configured font sizes.
- Added limited MSO line-height and table-spacing rules for Classic Outlook's Word-based renderer, without fixed text-cell heights or a client-specific template.
- Centered contact icon and text cells vertically, removed icon-cell top padding, and kept matching line heights and compact row spacing. Manual testing found the layout acceptable in Classic Outlook and Outlook Web; client rendering is not pixel-identical.
- Unified preview, manual insertion, and automatic insertion on the browser-independent JPEG/PNG avatar engine. Removed the legacy Canvas avatar path.
- Added browser-independent JPEG logo conversion with the pinned JPEG and UPNG codecs. PNG logos retain their original bytes after CRC and dimension validation. WebP and GIF logo conversion keeps the existing browser Canvas path, with the established logoless fallback where Canvas is unavailable.
- Replaced the PNG codec that required missing `TextEncoder`/`TextDecoder` globals with pinned UPNG 2.2.2 and removed the duplicate Pako 1 dependency. Added PNG chunk CRC validation to retain input integrity checking.
- Manually tested preview, manual insertion, and automatic insertion in Outlook Web, New Outlook for Windows, Classic Outlook for Windows, and Outlook for Mac.
- Retained regression coverage for browserless JPEG processing, PNG transparency and CRC validation, color reduction, output size, avatar and logo fallbacks, and signature insertion. Kept reproducible isolated Classic event and codec probes.
- Documented that the tested Classic runtime lacks `TextEncoder` and `TextDecoder`, and that UPNG remains a maintenance risk requiring review before upgrades.
- Kept native `setSignatureAsync()` for signature replacement. New Outlook and Classic Outlook exposed no reliable read-only marker for a manually edited active signature; Outlook Web and New Outlook can still append a duplicate after reinsertion. The task pane now advises users to remove an edited signature first.

## 0.1.2 — 2026-12-25

- Added optional automatic signature insertion for new messages, replies, and forwards.
- Added the Outlook event runtime with synchronous handler registration followed by explicit `Office.onReady()` initialization. The explicit readiness call fixed the observed case where Outlook logged a registered handler but did not invoke it.
- Added silent NAA and Graph profile retrieval for automatic insertion while retaining interactive NAA in the task pane.
- Added configurable Aptos-first typography, contact styles, embedded logo and circular profile photo handling, and signature/image size safeguards.
- Added generic, privacy-safe event diagnostics controlled by `debug` for detailed progress logs.
- Added an Oracle static build under `/zignero/`, a separate test manifest, and an origin-root event NAA allowlist. Existing diagnostic and Microsoft reference publications remain separate.
- Confirmed Outlook Web and Outlook for Mac manually. New Outlook for Windows and Classic Outlook for Windows remain unverified.
