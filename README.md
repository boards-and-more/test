# Product Reply Assistant (v2, Version 1.0.0.2) · Übergabe an die IT

Outlook-Demo-Add-in für Boards & More (früher „Produktantwort vorbereiten“). Oberfläche jetzt **englisch**, geführt in 3 Schritten: *Find article number → Check product details → Open reply draft*. Ausschließlich **fiktive Produktdaten**, kein Live-PIM, kein automatischer Versand, nur `ReadItem`.

## Update auf v2 (GitHub Pages: `https://boards-and-more.github.io/test/public/`)

1. Den **Inhalt** des Ordners `public/` aus diesem Paket in denselben GitHub-Pages-Ordner `test/public/` hochladen und **alle alten Dateien ersetzen** (gleiche Dateinamen; `icons/` mit ersetzen).
2. **Ca. 10 Minuten warten**, bis GitHub Pages den Cache aktualisiert hat. Prüfen: `https://boards-and-more.github.io/test/public/taskpane.html` im Browser öffnen – die Seite muss „Product Reply Assistant“ zeigen (nicht mehr „Produktantwort vorbereiten“). Sonst noch warten bzw. Browser-Cache leeren.
3. In Outlook im Web das **alte Add-in entfernen** ([Add-ins-Dialog](https://aka.ms/olksideload) → *Meine Add-ins* → *Benutzerdefinierte Add-ins* → „Produktantwort vorbereiten“ → Entfernen).
4. **Neues Manifest hinzufügen**: *Benutzerdefiniertes Add-in hinzufügen → Aus Datei hinzufügen →* `dist/manifest.xml` (identisch mit `Outlook-Add-in-Product-Reply-v2.xml`). Outlook-Tab einmal neu laden.
5. **Testen**: Testmail öffnen, deren Text mit der Zeile `BNM-PILOT-TEST` beginnt und `44222-5211` enthält → Schaltfläche **Prepare product reply** → *Find article number* → *Use this article* → *Open reply draft*. Unter der Mail öffnet sich ein normaler, editierbarer Antwortentwurf (niederländisch). **Nicht senden**, verwerfen.

Behoben in v2: Der Testmarker wurde nur erkannt, wenn er *exakt* in der allerersten Textzeile stand. Outlook liefert Klartext-/Gmail-Mails oft mit Leerzeilen, Einrückung, geschützten Leerzeichen oder vorangestelltem Hinweis „externer Absender“ – dadurch blieb „Antwort öffnen“ dauerhaft gesperrt. Jetzt zählt `BNM-PILOT-TEST` als eigene Zeile innerhalb der ersten 5 nicht-leeren Zeilen (Leerraum wird ignoriert). Zusätzlich: Rückfall auf die synchrone Outlook-API, klare Fehlermeldung mit Outlook-Begründung, keine Checkbox mehr.

## Inhalt

| Pfad | Zweck |
| --- | --- |
| `public/` | Statische Web-Dateien des Add-ins (HTML, JS-Module, CSS, Icons). **Nur dieser Ordnerinhalt wird gehostet.** |
| `manifest.template.xml` | Manifestvorlage mit Platzhalter `{{BASE_URL}}`. Nicht installierbar. |
| `tools/build-manifest.mjs` | Offline-Werkzeug: prüft die HTTPS-Basis-URL und schreibt `dist/manifest.xml`. Kein Netzwerkzugriff. |
| `test/` | Regressionstests der Add-in-Logik, Tests des Manifest-Werkzeugs, XML-Prüfung und synthetische Testnachricht. |

Voraussetzungen auf dem IT-Arbeitsplatz: Node.js 22+ und Python 3.10+. Keine npm-/pip-Pakete und keine Anmeldung nötig.

## 1 · Host festlegen

- Einen **vorhandenen, von der IT freigegebenen HTTPS-Host** verwenden, dessen Zertifikat auf den verwalteten Geräten bereits als vertrauenswürdig gilt. Kein Selbstsignieren, kein manuelles Vertrauen einer neuen CA, keine Browser-Flags oder Ausnahmen.
- Erforderlich ist ein DNS-Name mit HTTPS. `localhost`, IP-Adressen, `http://` und Beispiel- oder lokale Domains (`.local`, `.test`, `example.com` …) lehnt das Werkzeug ab.
- Outlook im Web muss den Host und Microsofts Office.js-CDN `https://officeapis.public.onecdn.static.microsoft` erreichen können.

## 2 · Statische Dateien bereitstellen

Den **Inhalt** von `public/` unverändert in einen Ordner auf dem Host kopieren, z. B. so, dass `taskpane.html` und `icons/64.png` direkt unter der Basis-URL erreichbar sind. Vorlage, `tools/`, `test/` und `dist/` nicht hochladen.

Webserver-Einstellungen für diesen Ordner:

- Content-Type: `.html` → `text/html; charset=utf-8`, **`.mjs` → `text/javascript`**, `.css` → `text/css`, `.png` → `image/png`. Bei einem falschen MIME-Typ, z. B. `application/octet-stream`, lädt der Browser die JS-Module nicht.
- Empfohlene Header (dieselben wie im bisherigen lokalen Pilot):
  - `Content-Security-Policy: default-src 'none'; script-src 'self' https://officeapis.public.onecdn.static.microsoft; style-src 'self'; img-src 'self'; connect-src 'self'; base-uri 'none'; form-action 'none'; object-src 'none'`
  - `X-Content-Type-Options: nosniff`
  - `Referrer-Policy: no-referrer`
  - `Cache-Control: no-store` für `.html`/`.mjs`/`.css`
- Outlook zeigt den Aufgabenbereich in einem eingebetteten Frame an. Für diesen **neuen, dedizierten Host bzw. Pfad** braucht es eine von der IT freigegebene Einbettungsregel, die nur die autorisierten Outlook-Ursprünge der Organisation zulässt (z. B. per `frame-ancestors` gemäß interner Richtlinie). Keine beliebige Einbettung erlauben und keine bestehende Einschränkung der Organisation entfernen. **Gibt es keine freigegebene Konfiguration, hier abbrechen** und nichts lockern. Die übrige CSP nicht lockern.
- Outlook kann Abfrageparameter anhängen, z. B. `?_host_Info=…`. Der Server muss die Datei trotzdem ausliefern; bei statischem Hosting ist das Standard.
- Nur `GET`/`HEAD`, kein Verzeichnislisting. Live-PIM bleibt aus (`public/config.mjs`: `mode: 'demo'`, `enableLivePim: false`); kein `/api/`-Endpunkt nötig.

## 3 · Manifest erzeugen (offline)

Im entpackten Paketordner ausführen:

```sh
BASIS_URL='https://FREIGEGEBENER-HOST/ORDNER/'   # durch die freigegebene Adresse ersetzen
node tools/build-manifest.mjs "$BASIS_URL"
python3 test/check_manifest.py
```

- Die Basis-URL ist der **Ordner**, in dem `taskpane.html` liegt. Ein fehlender abschließender `/` wird ergänzt. Dateinamen, Parameter, `#`, Zugangsdaten, `..`, Prozentkodierung und Sonderzeichen werden abgelehnt.
- Das Werkzeug ersetzt alle 8 URLs: Icons 16/32/64/80/128, `commands.html` (FunctionFile) und `taskpane.html` (Aufgabenbereich, auch `SourceLocation`). Bei einem Fehler wird nichts geschrieben.
- Ergebnis: `dist/manifest.xml`. Add-in-ID `7f2df0ed-3e4d-4413-8df6-91ab14b89541` und Berechtigung `ReadItem` bleiben unverändert. v2: Version **`1.0.0.2`**, Sprache `en-US`, Name „Product Reply Assistant“, Schaltfläche „Prepare product reply“.

## 4 · Hosting prüfen, bevor das Manifest verteilt wird

1. Jede vom Werkzeug ausgegebene URL im verwalteten Browser öffnen: Sie muss **ohne Zertifikatswarnung** laden. `taskpane.html` zeigt außerhalb von Outlook erwartungsgemäß „Product Reply Assistant“ mit einem Hinweis, dass Outlook nicht verbunden ist.
2. Header stichprobenartig prüfen (Content-Type `text/javascript`, CSP vorhanden, Einbettungsregel wie freigegeben):

   ```sh
   curl -sI "${BASIS_URL}taskpane.mjs"
   ```

## 5 · Lokales Manifest ersetzen (erst nach erfolgreicher Prüfung)

1. Nur mit IT-Freigabe und in einem **dedizierten Testpostfach**.
2. Die bisher installierte lokale Version (gleiche ID, Adressen `https://localhost:3000`) im [Outlook-Add-ins-Dialog](https://aka.ms/olksideload) unter **Meine Add-ins → Benutzerdefinierte Add-ins** entfernen.
3. **Benutzerdefiniertes Add-in hinzufügen → Aus Datei hinzufügen →** `dist/manifest.xml` wählen. Alternativ nach dem internen Freigabeprozess über das Microsoft 365 Admin Center bereitstellen. Siehe [Microsoft-Anleitung](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing).

## 6 · Prüfung in Outlook

- Nur mit einer **Testmail** (z. B. `test/pilot-message.eml` oder eine selbst geschickte Mail). Der Text muss mit der Zeile `BNM-PILOT-TEST` beginnen (Leerzeilen/Einrückung davor sind ok) und `44222-5211` enthalten. **Keine Kundennachricht.**
- **Prepare product reply → Find article number → Use this article → Open reply draft.** Ohne Testmarker zeigt das Add-in die fiktiven Daten, sperrt aber das Öffnen und erklärt warum.
- Das Add-in versendet und speichert nichts und ändert keine Empfänger. Die Testantwort **verwerfen, nicht senden**. Kein PIM-Zugriff.
- Rückbau: Add-in im Add-ins-Dialog entfernen und die Dateien vom Host löschen.

## Tests

```sh
node --test test/pilot.test.mjs test/build-manifest.test.mjs
python3 test/check_manifest.py          # nach Schritt 3
```

`pilot.test.mjs` prüft das Add-in-Verhalten (Leselogik, Testmarker inkl. Leerzeilen/Einrückung/NBSP, Vorauswahl bei genau einem Artikel, Öffnen über die asynchrone API, Rückfall auf die synchrone API, Fehlermeldung, kein Versand, Live-PIM aus). `build-manifest.test.mjs` prüft URL-Validierung und -Ersetzung, einschließlich der Ablehnung von localhost, Loopback- und anderen IP-Adressen sowie ungültigen Eingaben. Die XML-Prüfung kontrolliert Struktur, Berechtigung, Verweise, Icons und unerlaubte APIs. Sie ersetzt weder Microsofts Manifestvalidierung noch einen Outlook-Test.

## Sicherheit

Paket ohne Zertifikate, private Schlüssel, Zugangsdaten oder lokalen Server. Keine Telemetrie, kein Browser-Speicher. Der Nachrichtentext bleibt im Add-in. Live-PIM erst nach separater Freigabe von Gateway, Authentifizierung und Datenschutz.
