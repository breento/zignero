# Zignero

The current application/package version remains 0.1.2. The tested Classic Outlook runtime and avatar support are documented under Unreleased for a future 0.1.3 release.

Zignero is a static Outlook add-in that creates a personalized Microsoft 365 email signature. It supports manual insertion and optional automatic insertion when a message is composed. There is no application backend.

## Compatibility

| Outlook client | Status |
| --- | --- |
| Outlook Web | Tested: manual and automatic insertion, NAA, Graph profile, images, and received message rendering |
| Outlook for Mac | Tested: manual and automatic insertion, NAA, Graph profile, images, and received message rendering |
| New Outlook for Windows (Windows 11 ARM) | Tested: manual and automatic insertion, including formatting and images |
| Classic Outlook for Windows (Windows 11 ARM) | Tested: manual and automatic insertion, NAA, Graph profile and photo, and full signature with embedded avatar. Contact icons retain a small vertical alignment offset. |

## Signature rendering in Classic Outlook

Zignero keeps one universal signature template. The layout uses presentation tables and explicit table-cell padding instead of relying on margins on text `div` elements. Vertical spacing is specified in points, and text line heights are derived from the configured font sizes. `mso-line-height-rule:exactly` and zero Word table spacing are used where they help Classic Outlook's Word-based renderer. Contact icons are 12 × 12 pixels and their cells use middle vertical alignment with the same line height as the adjacent text. Text cells have no fixed heights, so longer contact values can wrap.

Manual comparison on Outlook Web and Classic Outlook found the overall signature layout nearly identical after the spacing changes. A small vertical alignment offset remains between contact icons and their text in Classic Outlook. Automatic event insertion has since been tested separately and works in the listed Windows 11 ARM environment.

## Classic Outlook event runtime and avatar

Classic Outlook's JavaScript-only event runtime was manually tested on Windows 11 ARM. Automatic event activation, silent NAA, Graph profile and photo retrieval, and insertion of the complete signature with a circular transparent avatar all succeeded. The existing Canvas route remains in use when its browser APIs are available; the event runtime uses the shared browser-independent pixel engine when they are absent.

That runtime has no `TextEncoder` or `TextDecoder`. The former PNG codec attempted to initialize those globals when its module loaded. The pinned UPNG 2.2.2 codec works without them; Pako's UTF-8 helpers use their own fallback. PNG chunk CRCs are checked by Zignero before decode. The codec is not updated frequently, so review its source, dependency audit, and Classic runtime behavior before changing the pinned version. Pako 2.2.0 is its sole transitive dependency.

The JPEG and PNG codec probes are kept as isolated troubleshooting tools. The PNG probe uses synthetic pixels, inserts its generated PNG, and does not use NAA or Graph. Build both with `npm run build:classic-codec-probes`; outputs go under ignored `publish/classic-jpeg-probe/` and `publish/classic-png-probe/`. The separate Graph/NAA Classic diagnostic add-in is built with `npm run build:classic-diagnostics`.

## How it works

- The task pane and event runtime are static HTML and JavaScript. Vite bundles the TypeScript application and the event runtime as an IIFE.
- Office.js is loaded from Microsoft's CDN. MSAL.js uses Nested App Authentication (NAA) to get a delegated token; the browser calls Microsoft Graph directly for the user's profile and optional photo.
- The only Graph permission is delegated `User.Read`. No client secret, backend, or authentication fallback is used.
- The HTML signature template is rendered from validated `public/config.json` settings. Profile fields are HTML-escaped and links and image URLs are validated.
- The logo and profile photo are converted to embedded PNG data. The renderer enforces the 30,000-character signature limit and the image-size limits.
- Manual insertion uses Outlook's `setSignatureAsync`. Automatic insertion is controlled by `insertion.automatic`, `newMessages`, `replies`, and `forwards` in the organization config. The checked-in Oracle test config enables all three compose types. The code fallback remains disabled if insertion settings are missing.

## Event runtime initialization

The runtime registers `onNewMessageComposeHandler` synchronously with `Office.actions.associate()`, then calls `Office.onReady()` explicitly. In the Outlook runtime investigation, registration completed and logged successfully without that explicit readiness call, but Outlook did not invoke the compose handler. Adding `Office.onReady()` immediately after registration made the event arrive. Keep this order: registration first, readiness call second. Initialization failures are caught and logged by generic category; they do not prevent the event handler's `finally` block from calling `event.completed()`.

Startup and event boundary logs contain only generic status text. More detailed progress logs are enabled by `debug: true`; failures log only a stage and category. Tokens, profile values, Graph response bodies, photos, and signature HTML are never logged. Debug defaults to `false`.

## Local development

Use a current Node.js LTS and npm. Set the public Entra application and tenant IDs in a local `.env.local` file:

```sh
cp .env.example .env.local
# Set VITE_ENTRA_CLIENT_ID and VITE_ENTRA_TENANT_ID in .env.local
npm install
npx office-addin-dev-certs install
npm run dev
```

The local origin is `https://localhost:3001`. Sideload `manifest.xml` using Outlook's custom add-in UI. `.env.local` is ignored by Git; the IDs are public SPA identifiers, not credentials.

## Entra and NAA

Use the existing Entra SPA app registration and keep the client ID and tenant ID in `.env.local` for local builds. Add these SPA redirect URIs:

```text
brk-multihub://localhost:3001
brk-multihub://static.onbreento.nl
```

NAA uses the origin only: the Oracle redirect has no `/zignero/` path. Keep the existing delegated Microsoft Graph `User.Read` permission and grant tenant consent if the organization requires it. Do not configure a client secret. The production build embeds the public client and tenant IDs into its JavaScript bundle.

For event-runtime SSO/NAA, the origin-root file `/.well-known/microsoft-officeaddins-allowed.json` must list each exact event JavaScript URL. The current Oracle test build prepares `publish/origin-root/.well-known/microsoft-officeaddins-allowed.json` with the production runtime and the separate Classic diagnostic runtime:

```text
https://static.onbreento.nl/zignero/launch-event.js
https://static.onbreento.nl/zignero/classic-diagnostics/launch-event.js
```

The file belongs at the webroot origin (`/srv/www/static.onbreento.nl/public/.well-known/`), not under `/zignero/`. The localhost file under `public/.well-known/` remains for development.

## Build and Oracle publication

Run the checks and ordinary production build with:

```sh
npm test
npm run typecheck
npm run build
npm run validate:manifest
npm run validate:troubleshooting
npm audit
```

`npm run build:oracle` builds the regular add-in with Vite base `/zignero/`, then prepares a filtered static publication in `publish/zignero/`. It includes only the task pane, event runtime, required bundles, logo, icons, and config. It does not include diagnostic probes or the Microsoft reference sample. It replaces only `publish/zignero/` and leaves other publication folders intact. The generated `publish/` directory and `dist/` are ignored by Git. Set `ZIGNERO_EVENT_DIAGNOSTICS=1` only for an explicitly requested troubleshooting build; normal builds leave debug disabled.

```sh
npm run build:oracle
npx office-addin-manifest validate manifest-oracle.xml
```

The Oracle URLs use `https://static.onbreento.nl/zignero/`. Vite's `/zignero/` base is used for application bundles and config fetches; `launch-event.html` uses a relative `launch-event.js` path. The publication config points the logo to `/zignero/assets/logo.png`.

To copy the prepared files to Oracle from the repository root, stage with SCP and then copy with sudo. These commands do not remove other files or sibling publications:

```sh
ssh -i ~/.ssh/oracle-ed25519 ubuntu@10.0.3.132 'mkdir -p /tmp/zignero-v012'
scp -i ~/.ssh/oracle-ed25519 -r ./publish/zignero ubuntu@10.0.3.132:/tmp/zignero-v012/
scp -i ~/.ssh/oracle-ed25519 ./publish/origin-root/.well-known/microsoft-officeaddins-allowed.json ubuntu@10.0.3.132:/tmp/zignero-v012/microsoft-officeaddins-allowed.json
ssh -i ~/.ssh/oracle-ed25519 ubuntu@10.0.3.132 'sudo install -d /srv/www/static.onbreento.nl/public/zignero /srv/www/static.onbreento.nl/public/.well-known && sudo cp -a /tmp/zignero-v012/zignero/. /srv/www/static.onbreento.nl/public/zignero/ && sudo cp -a /tmp/zignero-v012/microsoft-officeaddins-allowed.json /srv/www/static.onbreento.nl/public/.well-known/microsoft-officeaddins-allowed.json'
```

Sideload `manifest-oracle.xml` to test the hosted app. It keeps the established Oracle-test GUID. `manifest.xml` keeps the regular add-in GUID and localhost URLs. The Oracle test URL is internal-only behind the existing Caddy and Traefik setup; this release procedure does not change that infrastructure. For organization-wide use, central deployment through the Microsoft 365 admin center remains the production option for event-based activation.

## Security and configuration

- `index.html` and `public/launch-event.html` keep a restrictive CSP. It allows only the app origin, Office.js, the required Microsoft Ajax host, Graph, and Entra endpoints used by the app.
- NAA is silent in the event runtime. If authentication is unavailable, the handler logs a generic category and completes; the task pane retains its interactive sign-in path.
- `public/config.json` contains organization settings and no credentials. Keep `debug` false in releases. Its `insertion.automatic` value is true for the current Oracle test config.
- Profile fields are escaped before HTML rendering. Website and image URLs are HTTPS or same-origin paths. Images are processed in memory and embedded; no photo or profile content is persisted.
- Do not commit `.env.local`, generated `dist/` or `publish/` files, tokens, or user profile data.

## Troubleshooting resources

The minimum probe (`manifest-diagnostic*.xml`, `public/diagnostics/`), Classic event and codec probes, and Microsoft Set Signature reference (`manifest-microsoft-reference*.xml`, `public/microsoft-reference/`) are separate troubleshooting tools. They are excluded from `publish/zignero/`. Microsoft sample files remain byte-for-byte unchanged and retain their upstream MIT license and attribution in `MICROSOFT-REFERENCE-TEST.md`.

If the event runtime starts but the compose handler does not run, verify the installed manifest and the runtime requests, then check the `Office.actions.associate()` / `Office.onReady()` order in the event bundle. `event.completed()` is called in `finally` on every handler path. Remove and re-sideload after manifest changes; refresh Outlook after static file changes. The diagnostic notification probe is separate from dispatch: its `Notification failed` log indicates a synchronous notification API exception, and that probe does not affect the production handler.

See [Microsoft event-based activation guidance](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation), [NAA configuration](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/create-sso-office-add-ins-aspnet?view=outlook-js-1.2), and [event SSO allowlist guidance](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/use-sso-in-event-based-activation).
