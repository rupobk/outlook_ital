/* global Office, itGetSettings, itTranslateHtmlParts */
/* Knöpfe beim Schreiben: "Italienisch" (de → it) und "Deutsch" (it → de).
   Die Übersetzung wird unter dem eigenen Text eingefügt. */

var IT_NOTIFY_ID = "itTranslate";

/* Trennlinie zwischen deutschem und italienischem Text */
var IT_SEPARATOR =
  '<p style="margin:0">&nbsp;</p>' +
  '<hr style="border:none;border-top:1px solid #c8c8c8;margin:6px 0">' +
  '<p style="margin:0">&nbsp;</p>';

/* Hier beginnt in Outlook typischerweise die Signatur oder der zitierte Mailverlauf.
   Alles davor ist "dein" Text und wird übersetzt. */
var IT_STOP_SELECTORS = [
  "#mail-editor-reference-message-container",   // neues Outlook / Web: eingeklappter Verlauf bei Antworten
  "#appendonsend",                              // neues Outlook / Web: Beginn des Verlaufs
  "#divRplyFwdMsg",                             // Antwort-/Weiterleitungskopf
  "[id^='Signature']", "#Signature",            // Signatur (neues Outlook / Web)
  "#ms-outlook-mobile-signature",
  "a[name='_MailAutoSig']",                     // Signatur (klassisches Outlook)
  "div[style*='border-top:solid #E1E1E1']",     // Antwortkopf (klassisches Outlook)
  "div[style*='border-top:solid #B5C4DF']",
  "div[style*='border-top: solid #E1E1E1']"
];

var IT_INLINE_TAGS = { A: 1, SPAN: 1, B: 1, I: 1, U: 1, FONT: 1, STRONG: 1, EM: 1, IMG: 1, BR: 1, "O:P": 1 };

var IT_TO_ITALIAN = { from: "de", to: "it", name: "Italienische", progress: "Übersetze ins Italienische …" };
var IT_TO_GERMAN = { from: "it", to: "de", name: "Deutsche", progress: "Übersetze ins Deutsche …" };

Office.onReady(function () { /* bereit */ });

/* ---------- Hilfsfunktionen ---------- */

function itAsync(obj, method) {
  var args = Array.prototype.slice.call(arguments, 2);
  return new Promise(function (resolve, reject) {
    args.push(function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
      else reject(new Error(r.error ? r.error.message : "Unbekannter Fehler"));
    });
    obj[method].apply(obj, args);
  });
}

function itNotify(kind, message) {
  var item = Office.context.mailbox.item;
  var T = Office.MailboxEnums.ItemNotificationMessageType;
  var details = { type: T[kind], message: String(message).slice(0, 150) };
  if (kind === "InformationalMessage") { details.icon = "Icon.16x16"; details.persistent = false; }
  return itAsync(item.notificationMessages, "replaceAsync", IT_NOTIFY_ID, details).catch(function () {});
}

function itHasText(html) {
  var d = new DOMParser().parseFromString("<div>" + html + "</div>", "text/html");
  return (d.body.textContent || "").replace(/\u00a0/g, " ").trim().length > 0;
}

function itEscapeText(t) {
  return t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/* Zerlegt HTML in Teile (für lange Mails), damit die Übersetzungsgrenze nicht überschritten wird. */
function itSplitParts(container) {
  var parts = [];
  container.childNodes.forEach(function (n) {
    if (n.nodeType === 1) parts.push(n.outerHTML);
    else if (n.nodeType === 3 && n.textContent.trim()) parts.push(itEscapeText(n.textContent));
  });
  return parts;
}

function itFindStop(body) {
  var first = null;
  IT_STOP_SELECTORS.forEach(function (sel) {
    var el;
    try { el = body.querySelector(sel); } catch (e) { el = null; }
    if (el && (!first || (el.compareDocumentPosition(first) & Node.DOCUMENT_POSITION_FOLLOWING))) first = el;
  });
  if (!first) return null;
  // Bei Inline-Elementen (z. B. Signatur-Lesezeichen) auf den umgebenden Absatz gehen
  while (first.parentNode && first.parentNode !== body && IT_INLINE_TAGS[first.tagName]) first = first.parentNode;
  return first;
}

/* Klassisches Outlook für Windows braucht das ganze Dokument (Formatvorlagen im <head>),
   das neue Outlook und Outlook im Web nur den Inhalt des Mailtexts. */
function itIsClassicOutlook() {
  var d = Office.context.diagnostics;
  return !!d && d.platform === Office.PlatformType.PC && d.host !== "newOutlookWindows";
}

/* Bei Antworten im neuen Outlook / Web nur die eigene Antwort lesen und schreiben,
   nicht den eingeklappten Verlauf. Andere Versionen ignorieren die Angabe. */
function itBodyOptions(extra) {
  var o = extra || {};
  var modes = Office.MailboxEnums.BodyMode;
  if (modes && Office.context.requirements.isSetSupported("Mailbox", "1.15")) o.bodyMode = modes.HostConfig;
  return o;
}

function itGetBody(item) {
  return itAsync(item.body, "getAsync", Office.CoercionType.Html, itBodyOptions());
}

/* Nur Buchstaben und Ziffern, damit Outlooks HTML-Umbauten den Vergleich nicht stören */
function itPlain(html) {
  var d = new DOMParser().parseFromString("<div>" + html + "</div>", "text/html");
  d.querySelectorAll("style, script").forEach(function (e) { e.remove(); });
  return d.body.textContent.replace(/[^0-9a-z\u00c0-\u024f]/gi, "").toLowerCase();
}

function itCount(text, part) { return part ? text.split(part).length - 1 : 0; }

/* Prüft im Mailtext selbst, ob die Übersetzung wirklich dazugekommen ist. Verglichen werden
   mehrere kurze Stücke, damit einzelne Änderungen durch Outlook nicht stören. */
async function itWasInserted(item, before, translatedHtml) {
  var wanted = itPlain(translatedHtml), old = itPlain(before);
  var LEN = 30, COUNT = 5, pieces = [];
  if (wanted.length <= LEN) pieces.push(wanted);
  else for (var p = 0; p < COUNT; p++) {
    var start = Math.floor(p * (wanted.length - LEN) / (COUNT - 1));
    pieces.push(wanted.slice(start, start + LEN));
  }
  for (var i = 0; i < 4; i++) {
    if (i) await new Promise(function (resolve) { setTimeout(resolve, 400); });
    var now = itPlain(await itGetBody(item));
    var found = pieces.filter(function (x) { return itCount(now, x) > itCount(old, x); }).length;
    if (found * 2 > pieces.length) return true;
  }
  return false;
}

/* Kurze Angabe zur Outlook-Version für Fehlermeldungen */
function itVersionInfo() {
  var d = Office.context.diagnostics || {};
  return " [v6, " + [d.platform, d.host, d.version].filter(Boolean).join(" ") + "]";
}

/* ---------- Übersetzung ---------- */

async function itTranslateBody(item, settings, dir) {
  var html = await itGetBody(item);
  var doc = new DOMParser().parseFromString(html, "text/html");
  var body = doc.body;
  var stop = itFindStop(body);

  // Deutschen Text (alles vor Signatur/Verlauf) inklusive Formatierung herauskopieren
  var range = doc.createRange();
  range.setStart(body, 0);
  if (stop) range.setEndBefore(stop); else range.setEnd(body, body.childNodes.length);
  var holder = doc.createElement("div");
  holder.appendChild(range.cloneContents());

  // Klassisches Outlook packt alles in <div class="WordSection1">: nicht verschachteln, sondern darin einfügen
  var section = body.querySelector("div.WordSection1");
  var copied = holder.querySelector("div.WordSection1");
  if (copied) {
    while (copied.firstChild) copied.parentNode.insertBefore(copied.firstChild, copied);
    copied.remove();
  }

  if (!itHasText(holder.innerHTML)) throw new Error("Kein Text zum Übersetzen gefunden.");

  var translated = (await itTranslateHtmlParts(itSplitParts(holder), settings, dir.from, dir.to)).join("");

  // Trennlinie + Übersetzung direkt unter dem deutschen Text einfügen
  var tmp = doc.createElement("div");
  tmp.innerHTML = IT_SEPARATOR + translated;
  var frag = doc.createDocumentFragment();
  while (tmp.firstChild) frag.appendChild(tmp.firstChild);
  if (stop) stop.parentNode.insertBefore(frag, stop); else (section || body).appendChild(frag);

  var newHtml = itIsClassicOutlook() ? "<!DOCTYPE html>" + doc.documentElement.outerHTML : body.innerHTML;
  await itAsync(item.body, "setAsync", newHtml, itBodyOptions({ coercionType: Office.CoercionType.Html }));
  if (await itWasInserted(item, html, translated)) return dir.name + " Übersetzung unter deinem Text eingefügt.";

  // Zweiter Weg: an der Cursorposition einfügen
  await itAsync(item.body, "setSelectedDataAsync", IT_SEPARATOR + translated,
    { coercionType: Office.CoercionType.Html });
  if (await itWasInserted(item, html, translated)) return dir.name + " Übersetzung an der Cursorposition eingefügt.";

  throw new Error("Outlook hat den Text nicht in die Mail übernommen." + itVersionInfo());
}

/* Betreff: "Angebot" wird zu "Angebot - Offerta". Kürzel wie AW:/WG: bleiben vorne stehen.
   Steht die Übersetzung schon da, bleibt der Betreff unverändert. */
async function itTranslateSubject(item, settings, dir) {
  var subject = ((await itAsync(item.subject, "getAsync")) || "").trim();
  var prefix = subject.match(/^(?:(?:AW|WG|RE|FW|FWD|R|I)\s*:\s*)*/i)[0];
  var text = subject.slice(prefix.length).trim();
  if (!text) return "";

  // Ganzer Betreff plus die Teile links und rechts von jedem " - ", um eine vorhandene
  // Übersetzung zu erkennen, egal in welcher Reihenfolge die Sprachen stehen
  var candidates = [text];
  for (var i = text.indexOf(" - "); i !== -1; i = text.indexOf(" - ", i + 1)) {
    candidates.push(text.slice(0, i), text.slice(i + 3));
  }
  var results = (await itTranslateHtmlParts(candidates.map(itEscapeText), settings, dir.from, dir.to)).map(function (h) {
    return new DOMParser().parseFromString(h, "text/html").body.textContent.trim();
  });
  var same = function (a, b) { return a.trim().toLowerCase() === b.trim().toLowerCase(); };
  for (var k = 1; k < candidates.length; k += 2) {
    if (same(results[k], candidates[k + 1]) || same(results[k + 1], candidates[k])) return "";
  }
  if (!results[0] || results[0] === text) return "";

  var combined = prefix + text + " - " + results[0];
  if (combined.length > 255) throw new Error("zu lang");   // Obergrenze von Outlook
  await itAsync(item.subject, "setAsync", combined);
  return " Betreff ergänzt.";
}

async function itRun(event, dir) {
  var item = Office.context.mailbox.item;
  try {
    var settings = itGetSettings();
    if (!settings.key) {
      await itNotify("ErrorMessage", "Bitte zuerst unter „Übersetzer-Einstellungen“ deinen Azure-Schlüssel eintragen.");
      return;
    }
    await itNotify("ProgressIndicator", dir.progress);

    // Eine Markierung wird bewusst nicht ausgewertet: Outlook meldet teils markierten Text,
    // obwohl nichts markiert ist, und verwirft dann das Einfügen ohne Fehlermeldung.
    var done = await itTranslateBody(item, settings, dir);

    // Ein Problem beim Betreff soll die eingefügte Übersetzung nicht als Fehler erscheinen lassen
    try { done += await itTranslateSubject(item, settings, dir); }
    catch (e) { done += " Betreff nicht übersetzt: " + e.message; }

    await itNotify("InformationalMessage", done);
  } catch (err) {
    await itNotify("ErrorMessage", "Übersetzung fehlgeschlagen: " + (err && err.message ? err.message : err));
  } finally {
    if (event && event.completed) event.completed();
  }
}

function translateToItalian(event) { return itRun(event, IT_TO_ITALIAN); }
function translateToGerman(event) { return itRun(event, IT_TO_GERMAN); }

/* Funktionen für Outlook registrieren (klassisch + neu) */
if (typeof window !== "undefined") {
  window.translateToItalian = translateToItalian;
  window.translateToGerman = translateToGerman;
}
Office.onReady(function () {
  if (Office.actions && Office.actions.associate) {
    Office.actions.associate("translateToItalian", translateToItalian);
    Office.actions.associate("translateToGerman", translateToGerman);
  }
});
