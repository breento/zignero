# Microsoft-referenceproef voor Outlook Web

Deze proef serveert de event-runtime van Microsofts officiële `outlook-set-signature`-sample lokaal, zonder de runtimebestanden te wijzigen. Bron: [`Office-Add-in-samples`](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/outlook-set-signature), commit `37c85205ce2bf89816ae7278ea789dfd611641dd`.

## Starten en sideloaden

1. Start vanuit de repository-root de bestaande server met `npm run dev`. Controleer dat `https://localhost:3001/microsoft-reference/src/runtime/HTML/autorunweb.html` zonder certificaatwaarschuwing opent. Houd de server actief.
2. Verwijder eerst de eerder geïnstalleerde, gehoste **Office Add-ins signature sample** uit Outlook, zodat twee identieke event handlers niet tegelijk afgaan.
3. Open Outlook Web en ga naar **Get Add-ins → My add-ins → Add a custom add-in → Add from file**. Kies `manifest-microsoft-reference.xml` uit deze repository.
4. Maak een nieuw bericht. Bij een schone add-inconfiguratie hoort de samplemelding te verschijnen: “Please set your signature with the Office Add-ins sample.” De JavaScript-handler hoort `checkSignature` te registreren.
5. Controleer in de netwerkanalyse dat Outlook de drie lokale bestanden ophaalt: `autorunweb.html`, `autorunshared.js` en `autorunweb.js` onder `/microsoft-reference/`. De twee JavaScriptbestanden en HTML moeten byte voor byte overeenkomen met de vastgelegde Microsoft-commit.
6. Verwijder na afloop de lokaal geïnstalleerde reference-add-in via **My add-ins**.

Het referentiemanifest behoudt Microsofts eventconfiguratie en overige externe taskpane- en icon-URL’s. Alleen de event-HTML- en JavaScript-runtime-URL’s wijzen naar localhost. De GUID is uniek: `C284B517-3207-4690-AB49-532CF43FFDBA`.

## Manifestvergelijking

De lokale manifestkopie behoudt Microsofts oorspronkelijke `ReadWriteMailbox`-toestemming en alle overige oorspronkelijke velden. Vergeleken met de vastgelegde bron verschillen alleen de add-in-GUID en de twee URL’s voor de event-HTML- en JavaScript-runtime.

## Gehoste en lokale HTTP-respons

Op 24 december 2026 zijn de headers van de drie runtimebestanden vergeleken. Zowel GitHub Pages als Vite lokaal antwoorden met HTTP 200. Geen van beide antwoorden bevat een `Content-Security-Policy`-responseheader; de onveranderde Microsoft-HTML bevat ook geen CSP-meta-element.

| Header | `officedev.github.io` | `localhost:3001` |
| --- | --- | --- |
| HTML Content-Type | `text/html; charset=utf-8` | `text/html;charset=utf-8` |
| JavaScript Content-Type | `application/javascript; charset=utf-8` | `text/javascript` |
| Cache-Control | `max-age=600` | `no-cache` |
| `Access-Control-Allow-Origin` | `*` | Niet aanwezig |
| CSP | Niet aanwezig | Niet aanwezig |

De inhoudstypes zijn geldige JavaScript- en HTML-MIME-types. De ontbrekende CORS-header op localhost hoort voor deze same-origin scriptlading geen rol te spelen. De grootste response-headerafwijkingen zijn caching en de GitHub CORS-header; de page policy is gelijk doordat op geen van beide responses CSP wordt gezet.

## Validatie

Valideer het aparte manifest handmatig met:

```sh
npx office-addin-manifest validate manifest-microsoft-reference.xml
```

Deze proef toetst specifiek of de ongewijzigde Microsoft-runtime ook vanaf de lokale HTTPS-origin door Outlook Web wordt geactiveerd. De bestaande Zignero-runtime, manifest, authenticatie en signature-code worden hiervoor niet aangepast.
