# Zignero

Zignero 0.1.1 is a static Outlook add-in for generating and manually inserting a personalized Microsoft 365 email signature. It is independent of Breenzio. This MVP does not insert signatures automatically.

## Architecture

- `manifest.xml` is the Outlook add-in-only manifest. It works in Outlook on the web, new Outlook for Windows, and Outlook for Mac; Microsoft's unified manifest is not currently supported on Mac.
- `src/auth/graph.ts` uses MSAL.js Nested App Authentication (NAA) and Microsoft Graph delegated access. The only Graph permission is `User.Read`.
- `src/signature/` contains the profile/config types, validated JSON settings, HTML template, circular PNG processing, and a renderer with no Office.js dependency.
- `src/outlook/insert.ts` checks the message format and uses the signature-specific `setSignatureAsync` API. It replaces the existing signature while leaving the rest of the message intact.
- `preview.html` uses the same renderer with fictional profiles and needs no sign-in.

## Requirements and client support

Supported targets are Outlook on the web, new Outlook for Windows, and Outlook for Mac. NAA 1.1 is currently supported in Outlook web, Outlook for Windows (Microsoft 365 build 18025.20000 or later), and Outlook for Mac 16.89 (24090815) or later. Outlook.com and Gmail mailboxes do not support NAA for Outlook add-ins. The add-in checks NAA at runtime and reports an update requirement; it does not use a legacy auth fallback.

`setSignatureAsync` is Mailbox requirement set 1.10. Zignero checks that API before insertion and reports when the current build does not provide it. It is limited to 30,000 characters, works on message compose items in Outlook web and new Outlook for Windows, and may not support every compose item behavior equally on every client. Insertion checks HTML format first. The signature API replaces the current signature, so repeated use updates it without stacking duplicates and preserves message text outside the signature.

## Local development

Use a current Node.js LTS and npm.

```sh
npm install
npx office-addin-dev-certs install
npm run dev
```

Outlook requires the add-in website to use HTTPS and trust its development certificate. `office-addin-dev-certs` creates and installs a local development certificate; approve its OS trust prompt. The Vite server then uses that certificate at `https://localhost:3000`. Update the same origin in `manifest.xml` and the Entra redirect URI if you use another port or hostname. The host-provided Office.js library is loaded from Microsoft's CDN.

The standalone preview is available at `https://localhost:3000/preview.html`. It offers complete, sparse, and long-text fictional profiles, an immediate contact-style selector, and a narrow task-pane width toggle. Preview controls affect only the current preview; they do not write to `public/config.json`.

## Entra ID app registration

1. Register a single-page application in Microsoft Entra ID for your tenant (single-tenant is recommended for an organization-owned deployment).
2. Add the SPA redirect URI `brk-multihub://localhost:3000` (replace the host/port with the add-in origin). This is the NAA broker redirect.
3. Add Microsoft Graph **delegated** permission `User.Read`. Grant tenant consent if your organization requires admin consent.
4. Copy `.env.example` to `.env.local` and set `VITE_ENTRA_CLIENT_ID` and `VITE_ENTRA_TENANT_ID`.
5. Do not add a client secret. Client IDs are public identifiers, not credentials.

`User.Read` provides `/me` profile fields and `/me/photo/$value`. Profile fields may be absent according to the user's directory data. A missing or oversized photo is treated as an optional field.

## Sideloading

For Outlook on the web and new Outlook for Windows, use the Outlook add-ins management UI: **Get Add-ins / My add-ins / Add a custom add-in / Add from file**, then select `manifest.xml`. For Outlook for Mac, use **Tools > Add-ins** (or **Get Add-ins > My add-ins**) and add the manifest if custom add-ins are enabled by the tenant. Microsoft 365 admin policy may block user sideloading. Keep the Vite HTTPS server running while using the development manifest.

The manifest is compose-only and exposes one task pane button. It does not declare event-based activation or automatic insertion.

## Organization configuration and template

Edit `public/config.json` for organization name, website, fallback address, logo path, accent color, contact style, greeting, template key, and image dimensions. Use fictional examples in source control. The config validator accepts HTTPS website URLs, same-origin asset paths, six-digit hex colors, and image dimensions from 16 to 512 pixels. Existing config files without `contactStyle` default to `icons`; old `primaryColor` values are accepted when `accentColor` is absent.

```json
{
  "contactStyle": "icons",
  "accentColor": "#526E7B"
}
```

Supported contact styles are `icons`, `bullets`, and `none`. The default template uses a 64 × 64 px avatar, 14 px avatar-to-text gap, 16 px bold name, 13 px role and contact text, and a 150 px logo (43 px high to preserve its ratio). Contacts appear as business phone, mobile phone, email, organization website, then postal address. Duplicate phone numbers are removed; `officeLocation` is not used as a postal address. The configured organization address is used when directory address fields are empty.

The five contact symbols are small (12 × 12 px), monochrome PNG data URIs stored with the signature engine. They are recognizable handset, mobile, envelope, globe, and map-pin shapes. This avoids emoji font variance and external image requests; the five icon payloads add well under 2 KB. Their neutral ink color is fixed to `#526E7B` for reliable static PNG rendering. The configured accent color is used for bullet mode and link text. PNG data URIs are supported for Outlook body content, but clients may sanitize or alter images; verify them in Outlook and received messages.

Edit `src/signature/template.html` for the email-safe markup. Keep table layout and inline CSS for broad mail compatibility. User data is HTML-escaped. `src/signature/engine.ts` can also be used from a browser or another host without Office.js.

Microsoft documents that `setSignatureAsync` does not support inline CSS. The template's browser preview retains its intended appearance, while Outlook may discard some styling when the API inserts the signature. The task pane uses this API because its signature-specific replace behavior prevents duplicates and preserves surrounding draft content. Confirm the result in real Outlook builds; a future alternative using cursor insertion would preserve inline CSS but cannot guarantee duplicate-free insertion without risking the user's selection or body content.

## Images and email rendering

The user's Graph photo is downloaded in memory, cropped into an actual circular PNG with transparent corners, and embedded as a Base64 data URI. The company logo is a same-origin PNG. No personal data or tokens are written to storage or logged. PNG is used because SVG is not supported in Outlook mail signatures.

Microsoft documents inline Base64 images in Outlook compose bodies, but final rendering still depends on recipient mail clients and message sanitization. External hosted images can be blocked or proxied by recipients' clients; CID attachment support involves extra attachment calls and client-specific behavior. This MVP chooses inline PNG data to keep the signature self-contained and avoid a backend. Verify image rendering and delivered message size in each target Outlook client before organization-wide use. A 30,000-character API limit and 256 KB per image-data limit are enforced.

## Static hosting and security

The production output is static files (`dist/`) and can be served over HTTPS by a generic static host. NAA uses the public SPA client directly; Microsoft Graph calls are made from the task pane, so there is no verified backend requirement. A production deployment must register its HTTPS origin and `brk-multihub://<host>` redirect with Entra ID and update manifest URLs. CSP allows only the app origin, Microsoft Office.js, Entra ID, Graph, and inline styles required by rendered email preview. There is no telemetry.

## Commands

- `npm run dev` — local Vite development server
- `npm run build` — TypeScript check and production build
- `npm run typecheck` — strict TypeScript check
- `npm test` — Vitest suite

Automated checks do not replace sideload testing in Outlook. Confirm NAA consent, photo retrieval, insertion/replacement, and sent-message image rendering in each supported client.

## Known limitations and next steps

- The Entra app registration and tenant consent must be supplied by the organization.
- NAA and `setSignatureAsync` have minimum Outlook versions; older clients receive an actionable unsupported message.
- `setSignatureAsync` does not support inline CSS, which can reduce styling fidelity in the composed message.
- Plain-text compose items cannot render this visual signature.
- Hosted logo origin must be permitted by the deployment CSP. Current signature references are same-origin.
- Email clients can alter HTML and image rendering after send.
- Next, validate the manifest and exercise auth/insertion/image behavior in current Outlook web, new Outlook for Windows, and Outlook for Mac builds.

## Microsoft documentation

- [Outlook add-in support on Mac and unified manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/compare-outlook-add-in-support-in-outlook-for-mac)
- [Nested App Authentication requirement set](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/common/nested-app-auth-requirement-sets)
- [Authentication options for Outlook add-ins](https://learn.microsoft.com/en-us/outlook/add-ins/authentication)
- [Get or set the body of a message](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/insert-data-in-the-body)
- [Office.Body signature API](https://learn.microsoft.com/en-us/javascript/api/outlook/office.body)
- [Inline Base64 images and attachments](https://learn.microsoft.com/en-us/outlook/add-ins/add-and-remove-attachments-to-an-item-in-a-compose-form)
