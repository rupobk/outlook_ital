/* global Office, itGetSettings, itTranslateHtmlParts */
/* Button "Italienisch": übersetzt den deutschen Text und fügt ihn darunter ein. */

var IT_NOTIFY_ID = "itTranslate";

/* Trennlinie zwischen deutschem und italienischem Text */
var IT_SEPARATOR =
  '<p style="margin:0">&nbsp;</p>' +
  '<hr style="border:none;border-top:1px solid #c8c8c8;margin:6px 0">' +
  '<p style="margin:0">&nbsp;</p>';

/* Hier beginnt in Outlook typischerweise die Signatur oder der zitierte Mailverlauf.
   Alles davor ist "dein" Text und wird übersetzt. */
var IT_STOP_SELECTORS = [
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

/* ---------- Übersetzung ---------- */

async function itTranslateSelection(item, selectedHtml, settings) {
  var translated = (await itTranslateHtmlParts([selectedHtml], settings)).join("");
  await itAsync(item, "setSelectedDataAsync", selectedHtml + IT_SEPARATOR + translated,
    { coercionType: Office.CoercionType.Html });
}

async function itTranslateBody(item, settings) {
  var html = await itAsync(item.body, "getAsync", Office.CoercionType.Html);
  var doc = new DOMParser().parseFromString(html, "text/html");
  var body = doc.body;
  var stop = itFindStop(body);

  // Deutschen Text (alles vor Signatur/Verlauf) inklusive Formatierung herauskopieren
  var range = doc.createRange();
  range.setStart(body, 0);
  if (stop) range.setEndBefore(stop); else range.setEnd(body, body.childNodes.length);
  var holder = doc.createElement("div");
  holder.appendChild(range.cloneContents());

  if (!itHasText(holder.innerHTML)) throw new Error("Kein Text zum Übersetzen gefunden.");

  var translatedParts = await itTranslateHtmlParts(itSplitParts(holder), settings);

  // Trennlinie + Übersetzung direkt unter dem deutschen Text einfügen
  var tmp = doc.createElement("div");
  tmp.innerHTML = IT_SEPARATOR + translatedParts.join("");
  var frag = doc.createDocumentFragment();
  while (tmp.firstChild) frag.appendChild(tmp.firstChild);
  if (stop) stop.parentNode.insertBefore(frag, stop); else body.appendChild(frag);

  await itAsync(item.body, "setAsync", "<!DOCTYPE html>" + doc.documentElement.outerHTML,
    { coercionType: Office.CoercionType.Html });
}

async function translateToItalian(event) {
  var item = Office.context.mailbox.item;
  try {
    var settings = itGetSettings();
    if (!settings.key) {
      await itNotify("ErrorMessage", "Bitte zuerst unter „Übersetzer-Einstellungen“ deinen Azure-Schlüssel eintragen.");
      return;
    }
    await itNotify("ProgressIndicator", "Übersetze ins Italienische …");

    var selected = null;
    try {
      var sel = await itAsync(item, "getSelectedDataAsync", Office.CoercionType.Html);
      if (sel && sel.sourceProperty !== "subject" && sel.data && itHasText(sel.data)) selected = sel.data;
    } catch (e) { selected = null; }

    if (selected) await itTranslateSelection(item, selected, settings);
    else await itTranslateBody(item, settings);

    await itNotify("InformationalMessage", "Italienische Übersetzung eingefügt.");
  } catch (err) {
    await itNotify("ErrorMessage", "Übersetzung fehlgeschlagen: " + (err && err.message ? err.message : err));
  } finally {
    if (event && event.completed) event.completed();
  }
}

/* Funktion für Outlook registrieren (klassisch + neu) */
if (typeof window !== "undefined") window.translateToItalian = translateToItalian;
Office.onReady(function () {
  if (Office.actions && Office.actions.associate) Office.actions.associate("translateToItalian", translateToItalian);
});
