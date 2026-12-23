# Italienisch-Übersetzer für Outlook – Einrichtung

Das Add-in fügt beim Schreiben einer Mail einen Button **„Italienisch“** hinzu.
Ein Klick übersetzt deinen deutschen Text und setzt die italienische Fassung
**darunter** – mit derselben Formatierung (fett, kursiv, Farben, Listen, Schrift),
aber **vor** Signatur und zitiertem Mailverlauf.

Funktioniert im **neuen Outlook**, in **Outlook im Web** und im **klassischen Outlook (Microsoft 365)**.

Einrichtung einmalig, ca. 20–30 Minuten. Drei Teile:

1. Kostenlosen Übersetzungsschlüssel holen (Microsoft Azure)
2. Dateien kostenlos ins Internet stellen (GitHub Pages)
3. Add-in in Outlook hinzufügen

---

## Teil 1: Übersetzungsschlüssel holen (Azure Translator)

Die Übersetzung macht der Microsoft-Übersetzungsdienst. Der Tarif **F0** ist kostenlos
(2 Millionen Zeichen pro Monat – das sind viele hundert Mails).

1. Gehe auf **https://portal.azure.com** und melde dich mit deinem Microsoft-Konto an.
   Falls du noch kein Azure-Konto hast, musst du eines anlegen (Microsoft verlangt dabei
   zur Identitätsprüfung eine Kreditkarte; der F0-Tarif kostet aber nichts).
2. Oben in die Suche **„Translator“** eingeben → **Translators** → **+ Erstellen**.
3. Ausfüllen:
   - **Ressourcengruppe:** „Neu erstellen“, z. B. `uebersetzer`
   - **Region:** `West Europe`
   - **Name:** frei wählbar, z. B. `mein-uebersetzer-123`
   - **Tarif:** **Free F0**
4. **Überprüfen + erstellen** → **Erstellen**. Nach ca. 1 Minute: **Zu Ressource wechseln**.
5. Links auf **Schlüssel und Endpunkt** klicken. Notiere dir:
   - **SCHLÜSSEL 1** (lange Zeichenfolge)
   - **Standort/Region** (z. B. `westeurope`)

> Den Schlüssel nie weitergeben – er ist wie ein Passwort für deinen Übersetzungsdienst.

---

## Teil 2: Dateien im Internet (GitHub Pages)

Die Dateien liegen bereits im Repository **https://github.com/rupobk/outlook_ital**,
und die `manifest.xml` zeigt schon auf **https://rupobk.github.io/outlook_ital**.

Falls GitHub Pages noch nicht aktiv ist:
1. Im Repository auf **Settings** → links **Pages**.
2. Bei **Source** „Deploy from a branch“, bei **Branch** `main` und `/ (root)` wählen → **Save**.
3. Nach 1–2 Minuten testen: **https://rupobk.github.io/outlook_ital/taskpane.html**
   sollte die Einstellungsseite zeigen.

Die `manifest.xml` für Teil 3 kannst du direkt hier herunterladen:
**https://rupobk.github.io/outlook_ital/manifest.xml** (Rechtsklick → „Speichern unter“).

---

## Teil 3: Add-in in Outlook hinzufügen

**Neues Outlook oder Outlook im Web**

1. Im Browser **https://aka.ms/olksideload** öffnen (öffnet Outlook im Web mit dem Add-in-Fenster).
   Alternativ in Outlook: **Apps** bzw. **Add-Ins abrufen**.
2. Links **Meine Add-Ins**.
3. Ganz unten bei **Benutzerdefinierte Add-Ins**: **+ Benutzerdefiniertes Add-In hinzufügen**
   → **Aus Datei hinzufügen…** → die `manifest.xml` wählen → **Installieren**.

**Klassisches Outlook**

1. **Start** → **Add-Ins abrufen** (oder **Datei → Add-Ins verwalten**).
2. Weiter wie oben ab Schritt 2.

Das Add-in steht danach automatisch in allen deinen Outlook-Versionen mit diesem Konto zur Verfügung.

### Schlüssel eintragen

1. **Neue E-Mail** öffnen.
2. Oben im Menüband (ggf. unter **…** oder **Apps**) auf **Übersetzer-Einstellungen** klicken.
3. **Schlüssel 1** und **Region** (z. B. `westeurope`) eintragen → **Speichern** → **Testen**.
   Erscheint „Funktioniert! Ergebnis: Buongiorno …“, ist alles bereit.

---

## Benutzung

1. Mail ganz normal auf Deutsch schreiben.
2. Auf **Italienisch** klicken.
3. Unter deinem Text erscheint eine Trennlinie und darunter die italienische Übersetzung.
4. Der Betreff wird ergänzt, z. B. „Angebot“ zu „Angebot - Offerta“.

**Italienisch → Deutsch**
- **Mail lesen:** Italienische Mail öffnen und auf **Deutsch** klicken. Rechts erscheinen Betreff und Text auf Deutsch, die Mail selbst bleibt unverändert. Bilder werden dort nicht angezeigt.
- **Mail schreiben:** Text auf Italienisch schreiben und auf **Deutsch** klicken. Die deutsche Übersetzung erscheint darunter, der Betreff wird ergänzt.

**Tipps**
- **Text geändert?** Die alte Übersetzung löschen und den Button erneut klicken.
- Die Übersetzung vor dem Senden kurz überfliegen – Maschinen­übersetzung ist gut, aber nicht perfekt.

## Probleme?

| Meldung / Problem | Lösung |
|---|---|
| Button fehlt | **Italienisch** erscheint nur beim **Schreiben** einer Mail, **Deutsch** auch beim **Lesen**. Im neuen Outlook evtl. unter **…** bzw. **Apps** suchen. |
| „Schlüssel oder Region ist falsch (401)“ | In den Einstellungen Schlüssel und Region prüfen (Region muss zur Azure-Ressource passen). |
| „Fehler 429“ | Freikontingent für diesen Monat aufgebraucht oder zu viele Klicks kurz hintereinander. |
| „Benutzerdefinierte Add-Ins“ fehlt | Bei Firmenkonten hat die IT das Hinzufügen eigener Add-Ins oft gesperrt – dann muss die IT es freigeben oder zentral verteilen. |

## Datenschutz

Der Mailtext wird zur Übersetzung an den **Microsoft-Übersetzungsdienst (Azure)** geschickt –
denselben Dienst, den auch Outlooks eingebaute Übersetzung nutzt. Bei Region
`West Europe` wird in Europa verarbeitet. Der Schlüssel wird in deinen
Outlook-Einstellungen (Postfach) gespeichert, nicht auf GitHub.
