/* Seitenleiste: liest Betreff + Postfach, zeigt die Termine und setzt sie in die Mail ein. */
(function () {
  "use strict";
  var K = window.Kurstermine;
  var daten = null;
  var item = null;
  var el = {};
  var letzterBetreff = null, stabilerBetreff = null, letzterEingesetzt = null;

  function $(id) { return document.getElementById(id); }

  function meldung(t, art) {
    el.meldung.textContent = t || "";
    el.meldung.className = art || "";
  }

  function asyncCall(fn) {
    return new Promise(function (ok, fehler) {
      fn(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) ok(r.value);
        else fehler(new Error(r.error && r.error.message || "Outlook-Fehler"));
      });
    });
  }

  function option(sel, wert, text) {
    var o = document.createElement("option");
    o.value = wert; o.textContent = text;
    sel.appendChild(o);
  }

  function kursListe() {
    var liste = ((daten[el.standort.value] || {})[el.kurs.value]) || [];
    var grenze = new Date(); grenze.setDate(grenze.getDate() - 60);
    return liste
      .filter(function (e) { return K.parseDatum(e.beginn) >= grenze; })
      .sort(function (a, b) { return K.parseDatum(a.beginn) - K.parseDatum(b.beginn); });
  }

  function fuelleBeginn(gewaehlt) {
    el.beginn.innerHTML = "";
    var liste = kursListe();
    if (!liste.length) option(el.beginn, "", "– keine Termine hinterlegt –");
    liste.forEach(function (e) { option(el.beginn, e.beginn, e.beginn); });
    if (gewaehlt) el.beginn.value = gewaehlt.beginn;
    vorschau();
  }

  function aktuellerEintrag() {
    var b = el.beginn.value;
    return kursListe().filter(function (e) { return e.beginn === b; })[0] || null;
  }

  function vorschau() {
    var e = aktuellerEintrag();
    el.vorschau.innerHTML = "";
    if (!e) {
      var p = document.createElement("p"); p.className = "leer";
      p.textContent = "Kein Termin ausgewählt.";
      el.vorschau.appendChild(p);
      el.einsetzen.disabled = true;
      return;
    }
    K.zeilen(e, el.kurs.value).forEach(function (z) {
      var p = document.createElement("p"); p.textContent = z; el.vorschau.appendChild(p);
    });
    el.einsetzen.disabled = false;
  }

  function einsetzen() {
    var e = aktuellerEintrag();
    if (!e) return Promise.resolve();
    var html = Office.CoercionType.Html;
    return asyncCall(function (cb) { item.body.getAsync(html, cb); })
      .then(function (alt) {
        var neu = K.passeHtmlAn(alt, K.zeilen(e, el.kurs.value), K.parseDatum(e.beginn));
        return asyncCall(function (cb) { item.body.setAsync(neu, { coercionType: html }, cb); });
      })
      .then(function () {
        letzterEingesetzt = el.standort.value + "|" + el.kurs.value + "|" + e.beginn;
        meldung("Termine für " + e.beginn + " eingesetzt.", "ok");
      })
      .catch(function (f) { meldung(f.message, "fehler"); });
  }

  // Betreff auswerten: Kurs + Datum setzen, ggf. automatisch einsetzen
  function werteBetreffAus(betreff, automatisch) {
    var kurs = K.kursAusBetreff(betreff);
    if (kurs) el.kurs.value = kurs;
    var datum = K.datumAusBetreff(betreff);
    var treffer = datum ? K.findeKurs(daten, el.standort.value, el.kurs.value, datum) : null;
    fuelleBeginn(treffer);

    if (!datum) { meldung("Kein Datum im Betreff gefunden.", ""); return; }
    if (!treffer) {
      meldung("Kein " + K.KURSE[el.kurs.value].label + "-Kurs am " + datum.tag + "." + datum.monat + ". in " + el.standort.value + " hinterlegt.", "fehler");
      return;
    }
    var schluessel = el.standort.value + "|" + el.kurs.value + "|" + treffer.beginn;
    if (automatisch && el.auto.checked && schluessel !== letzterEingesetzt) einsetzen();
    else meldung("Kurs am " + treffer.beginn + " gefunden.", "");
  }

  // Outlook meldet Betreff-Änderungen nicht -> alle 1,5 s nachsehen.
  // Erst auswerten, wenn der Betreff einen Takt lang gleich geblieben ist (nicht mitten im Tippen).
  function beobachteBetreff() {
    asyncCall(function (cb) { item.subject.getAsync(cb); }).then(function (b) {
      if (b !== letzterBetreff) { letzterBetreff = b; return; }
      if (b !== stabilerBetreff) { stabilerBetreff = b; werteBetreffAus(b, true); }
    }).catch(function () {}).then(function () { setTimeout(beobachteBetreff, 1500); });
  }

  function ermittleStandort() {
    var vonPostfach = item.from && item.from.getAsync
      ? asyncCall(function (cb) { item.from.getAsync(cb); }).then(function (v) { return K.standortAusPostfach(v && v.emailAddress); }).catch(function () { return null; })
      : Promise.resolve(null);
    return vonPostfach.then(function (s) {
      if (s) return s;
      return asyncCall(function (cb) { item.body.getAsync(Office.CoercionType.Text, cb); })
        .then(K.standortAusText).catch(function () { return null; });
    });
  }

  function start() {
    el = {
      standort: $("standort"), kurs: $("kurs"), beginn: $("beginn"),
      vorschau: $("vorschau"), einsetzen: $("einsetzen"), auto: $("auto"), meldung: $("meldung")
    };
    item = Office.context.mailbox && Office.context.mailbox.item;
    if (!item || !item.body || !item.subject || !item.subject.getAsync) {
      meldung("Bitte eine neue Mail oder Antwort öffnen.", "fehler");
      el.einsetzen.disabled = true;
      return;
    }

    K.STANDORTE.forEach(function (s) { option(el.standort, s, s); });
    Object.keys(K.KURSE).forEach(function (k) { option(el.kurs, k, K.KURSE[k].label); });

    el.standort.addEventListener("change", function () { werteBetreffAus(stabilerBetreff || "", false); });
    el.kurs.addEventListener("change", function () { fuelleBeginn(null); });
    el.beginn.addEventListener("change", vorschau);
    el.einsetzen.addEventListener("click", einsetzen);

    fetch("termine.json?v=" + Date.now(), { cache: "no-store" })
      .then(function (r) { if (!r.ok) throw new Error("Terminliste nicht erreichbar."); return r.json(); })
      .then(function (d) { daten = d; return ermittleStandort(); })
      .then(function (s) {
        if (s) el.standort.value = s;
        beobachteBetreff();
      })
      .catch(function (f) { meldung(f.message, "fehler"); });
  }

  Office.onReady(start);
})();
