/* global Office, itGetSettings, itTranslateHtmlParts */
/* Knopf "Deutsch" beim Lesen: zeigt Betreff und Text der Mail rechts auf Deutsch an.
   Die Mail selbst bleibt unverändert. */

var RD_MAX_UNIT = 10000;   // größte Texteinheit, die am Stück übersetzt wird

/* Keine Skripte und keine Inhalte aus dem Internet laden (z. B. Zählpixel) */
var RD_CSP = "default-src 'none'; style-src 'unsafe-inline'; img-src data:";

function rdStatus(text, isError) {
  var s = document.getElementById("status");
  s.textContent = text;
  s.className = isError ? "err" : "";
  s.hidden = !text;
}

function rdEscape(t) { return t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }

/* Sammelt Abschnitte mit Text. Zu große Elemente werden in ihre Kinder zerlegt. */
function rdCollect(node, units) {
  Array.prototype.slice.call(node.childNodes).forEach(function (n) {
    if (n.nodeType === 3) {
      while (n.data.length > RD_MAX_UNIT) {   // sehr langer Text: möglichst am Satzende trennen
        var cut = n.data.lastIndexOf(". ", RD_MAX_UNIT) + 1 || n.data.lastIndexOf(" ", RD_MAX_UNIT);
        var rest = n.splitText(cut > 0 ? cut : RD_MAX_UNIT);
        if (n.data.trim()) units.push(n);
        n = rest;
      }
      if (n.data.trim()) units.push(n);
      return;
    }
    if (n.nodeType !== 1 || !n.textContent.trim()) return;
    if (n.outerHTML.length <= RD_MAX_UNIT || !n.childNodes.length) units.push(n);
    else rdCollect(n, units);
  });
  return units;
}

async function rdTranslateDocument(doc, settings) {
  doc.querySelectorAll("script, iframe, object, embed, meta, link, base, form > input[type=hidden]")
    .forEach(function (e) { e.remove(); });
  // Bilder aus Mail und Internet lassen sich hier nicht anzeigen
  doc.querySelectorAll("img").forEach(function (e) {
    if (!/^data:/i.test(e.getAttribute("src") || "")) e.remove();
  });
  doc.body.querySelectorAll("style").forEach(function (e) { doc.head.appendChild(e); });

  var units = rdCollect(doc.body, []);
  var parts = units.map(function (n) { return n.nodeType === 3 ? rdEscape(n.textContent) : n.outerHTML; });
  var out = await itTranslateHtmlParts(parts, settings, "", "de");
  units.forEach(function (n, i) {
    var t = doc.createElement("template");
    t.innerHTML = out[i];
    n.parentNode.replaceChild(t.content, n);
  });
}

function rdGetBody(item) {
  return new Promise(function (resolve, reject) {
    item.body.getAsync(Office.CoercionType.Html, function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
      else reject(new Error(r.error ? r.error.message : "Mailtext nicht lesbar"));
    });
  });
}

async function rdRun() {
  try {
    var settings = itGetSettings();
    if (!settings.key) {
      rdStatus("Es fehlt noch dein Azure-Schlüssel. Öffne eine neue E-Mail und trage ihn unter „Übersetzer-Einstellungen“ ein.", true);
      return;
    }
    rdStatus("Übersetze ins Deutsche …");
    var item = Office.context.mailbox.item;
    var subject = (item.subject || "").trim();
    if (subject) {
      var html = (await itTranslateHtmlParts([rdEscape(subject)], settings, "", "de"))[0];
      document.getElementById("subject").textContent =
        new DOMParser().parseFromString(html, "text/html").body.textContent;
    }

    var doc = new DOMParser().parseFromString(await rdGetBody(item), "text/html");
    await rdTranslateDocument(doc, settings);

    doc.head.insertAdjacentHTML("afterbegin",
      '<meta http-equiv="Content-Security-Policy" content="' + RD_CSP + '"><base target="_blank">' +
      "<style>body{font-family:'Segoe UI',sans-serif;font-size:14px;margin:12px 14px;overflow-wrap:anywhere}</style>");
    document.getElementById("mail").srcdoc = "<!DOCTYPE html>" + doc.documentElement.outerHTML;
    rdStatus("");
  } catch (e) {
    rdStatus("Übersetzung fehlgeschlagen: " + (e && e.message ? e.message : e), true);
  }
}

Office.onReady(rdRun);
