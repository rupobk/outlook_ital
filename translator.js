/* global Office */
/* Gemeinsame Funktionen: Einstellungen lesen und HTML über Azure Translator übersetzen. */

var IT_AZURE_ENDPOINT = "https://api.cognitive.microsofttranslator.com/translate";

function itGetSettings() {
  var rs = Office.context.roamingSettings;
  return {
    key: (rs.get("azureKey") || "").trim(),
    region: (rs.get("azureRegion") || "").trim()
  };
}

/* Übersetzt ein einzelnes Paket von HTML-Teilen (max. ~45.000 Zeichen). */
async function itTranslateBatch(parts, settings, from, to) {
  var url = IT_AZURE_ENDPOINT + "?api-version=3.0&to=" + to + (from ? "&from=" + from : "") + "&textType=html";
  var headers = {
    "Content-Type": "application/json; charset=UTF-8",
    "Ocp-Apim-Subscription-Key": settings.key
  };
  if (settings.region) headers["Ocp-Apim-Subscription-Region"] = settings.region;

  var res = await fetch(url, {
    method: "POST",
    headers: headers,
    body: JSON.stringify(parts.map(function (p) { return { Text: p }; }))
  });

  if (!res.ok) {
    var msg = "Fehler " + res.status;
    try {
      var j = await res.json();
      if (j && j.error && j.error.message) msg += ": " + j.error.message;
    } catch (e) { /* ignorieren */ }
    if (res.status === 401) msg = "Schlüssel oder Region ist falsch (Fehler 401). Bitte Einstellungen prüfen.";
    if (res.status === 429) msg = "Zu viele Anfragen oder Freikontingent aufgebraucht (Fehler 429).";
    throw new Error(msg);
  }

  var data = await res.json();
  return data.map(function (d) { return d.translations[0].text; });
}

/* Übersetzt beliebig viele HTML-Teile und teilt sie dabei in passende Pakete auf.
   from: Ausgangssprache, leer = automatisch erkennen. */
async function itTranslateHtmlParts(parts, settings, from, to) {
  var MAX_CHARS = 45000, MAX_ITEMS = 900;
  var out = [], batch = [], size = 0;
  for (var i = 0; i < parts.length; i++) {
    var p = parts[i];
    if (batch.length && (size + p.length > MAX_CHARS || batch.length >= MAX_ITEMS)) {
      out = out.concat(await itTranslateBatch(batch, settings, from, to));
      batch = []; size = 0;
    }
    batch.push(p); size += p.length;
  }
  if (batch.length) out = out.concat(await itTranslateBatch(batch, settings, from, to));
  return out;
}
