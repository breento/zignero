# Zignero 0.1.2

Zignero is a static Outlook add-in that creates a personalized Microsoft 365 email signature. It supports manual insertion and optional automatic insertion when a message is composed. There is no application backend.

## Compatibility

| Outlook client | Status |
| --- | --- |
| Outlook Web | Tested: manual and automatic insertion, NAA, Graph profile, images, and received message rendering |
| Outlook for Mac | Tested: manual and automatic insertion, NAA, Graph profile, images, and received message rendering |
| New Outlook for Windows | Not yet manually tested |
| Classic Outlook for Windows | Not yet manually tested; its JavaScript-only event runtime has no browser canvas APIs required by the current image preparation path |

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

For event-runtime SSO/NAA, the origin-root file `/.well-known/microsoft-officeaddins-allowed.json` must list the exact event JavaScript URL. The Oracle build prepares `publish/origin-root/.well-known/microsoft-officeaddins-allowed.json` with only:

```text
https://static.onbreento.nl/zignero/launch-event.js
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

`npm run build:oracle` builds the regular add-in with Vite base `/zignero/`, then prepares a filtered static publication in `publish/zignero/`. It includes only the task pane, event runtime, required bundles, logo, icons, and config. It does not include the diagnostic probe or Microsoft reference sample. It replaces only `publish/zignero/` and leaves `publish/diagnostics/` and `publish/microsoft-reference/` intact. The generated `publish/` directory and `dist/` are ignored by Git.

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

The minimum probe (`manifest-diagnostic*.xml`, `public/diagnostics/`) and the Microsoft Set Signature reference (`manifest-microsoft-reference*.xml`, `public/microsoft-reference/`) are separate troubleshooting tools. They are excluded from `publish/zignero/`. Microsoft sample files remain byte-for-byte unchanged and retain their upstream MIT license and attribution in `MICROSOFT-REFERENCE-TEST.md`.

If the event runtime starts but the compose handler does not run, verify the installed manifest and the runtime requests, then check the `Office.actions.associate()` / `Office.onReady()` order in the event bundle. `event.completed()` is called in `finally` on every handler path. Remove and re-sideload after manifest changes; refresh Outlook after static file changes. The diagnostic notification probe is separate from dispatch: its `Notification failed` log indicates a synchronous notification API exception, and that probe does not affect the production handler.

See [Microsoft event-based activation guidance](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation), [NAA configuration](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/create-sso-office-add-ins-aspnet?view=outlook-js-1.2), and [event SSO allowlist guidance](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/use-sso-in-event-based-activation).
