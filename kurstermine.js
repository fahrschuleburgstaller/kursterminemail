/* Kurstermine-Logik: Betreff lesen, Termin finden, Text bauen, Mail-HTML anpassen.
   Ohne Outlook-Abhängigkeit, damit sie im Browser getestet werden kann. */
(function (root) {
  "use strict";

  var STANDORTE = ["Ried", "Schärding", "Andorf", "Altheim"];

  var KURSE = {
    B: { label: "B / L17", einheit: ["Abend", "Abende"] },
    AM: { label: "AM (Moped)", einheit: ["Abend", "Abende"] }
  };

  // Postfach -> Standort
  var POSTFACH = {
    "ried@": "Ried",
    "schaerding@": "Schärding",
    "andorf@": "Andorf",
    "altheim@": "Altheim"
  };

  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function fmt(d) { return pad(d.getDate()) + "." + pad(d.getMonth() + 1) + "."; }
  function fmtJahr(d) { return fmt(d) + d.getFullYear(); }
  function gleicherTag(a, b) {
    return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
  }

  // "14.12.2026" -> Date
  function parseDatum(s) {
    var m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(String(s).trim());
    if (!m) throw new Error("Ungültiges Datum in termine.json: " + s);
    return new Date(+m[3], +m[2] - 1, +m[1]);
  }

  // Kursart aus Betreff: AM vor B prüfen
  function kursAusBetreff(betreff) {
    // Groß geschrieben prüfen, sonst wird "Kurs am 14.12." zu AM
    if (/\bAM\b/.test(betreff) || /moped/i.test(betreff)) return "AM";
    if (/L17/i.test(betreff) || /\bB\b/.test(betreff)) return "B";
    return null;
  }

  // Erstes Datum im Betreff: "14.12." oder "14.12.2026" oder "14.12.26"
  function datumAusBetreff(betreff) {
    var m = /(\d{1,2})\.(\d{1,2})\.(\d{2,4})?/.exec(betreff || "");
    if (!m) return null;
    var tag = +m[1], monat = +m[2];
    if (tag < 1 || tag > 31 || monat < 1 || monat > 12) return null;
    var jahr = m[3] ? (m[3].length === 2 ? 2000 + +m[3] : +m[3]) : null;
    return { tag: tag, monat: monat, jahr: jahr };
  }

  function standortAusPostfach(adresse) {
    var a = String(adresse || "").toLowerCase();
    for (var k in POSTFACH) if (a.indexOf(k) === 0) return POSTFACH[k];
    return null;
  }

  // "Kurs am 14.12.2026 in Ried im Innkreis" -> Ried
  function standortAusText(text) {
    var m = /Kurs\s+am\s+[\d.]+\s+in\s+([A-Za-zÄÖÜäöüß]+)/i.exec(text || "");
    if (!m) return null;
    var w = m[1].toLowerCase().replace("ae", "ä");
    for (var i = 0; i < STANDORTE.length; i++) if (STANDORTE[i].toLowerCase() === w) return STANDORTE[i];
    return null;
  }

  // "14.12.-18.12." mit Bezugsjahr -> Liste von Dates (Jahreswechsel wird erkannt)
  function erweitereTage(eintraege, beginn) {
    var tage = [];
    var jahr = beginn.getFullYear(), letzterMonat = beginn.getMonth();
    function datum(t, m) {
      if (m - 1 < letzterMonat) jahr++;
      letzterMonat = m - 1;
      return new Date(jahr, m - 1, t);
    }
    eintraege.forEach(function (e) {
      var teile = String(e).split("-").map(function (s) { return s.trim(); }).filter(Boolean);
      var von = /^(\d{1,2})\.(\d{1,2})\.?$/.exec(teile[0]);
      if (!von) throw new Error("Ungültiger Termin in termine.json: " + e);
      var start = datum(+von[1], +von[2]);
      if (teile.length === 1) { tage.push(start); return; }
      var bis = /^(\d{1,2})\.(\d{1,2})\.?$/.exec(teile[1]);
      if (!bis) throw new Error("Ungültiger Termin in termine.json: " + e);
      var ende = datum(+bis[1], +bis[2]);
      for (var d = new Date(start); d <= ende; d.setDate(d.getDate() + 1)) tage.push(new Date(d));
    });
    return tage;
  }

  function kalenderwoche(d) {
    var t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
    var tag = t.getUTCDay() || 7;
    t.setUTCDate(t.getUTCDate() + 4 - tag);
    var jahrStart = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
    return t.getUTCFullYear() + "-" + Math.ceil(((t - jahrStart) / 86400000 + 1) / 7);
  }

  // Aufeinanderfolgende Tage zu "14.12.-18.12." zusammenfassen
  function bereiche(tage) {
    var out = [], start = tage[0], vor = tage[0];
    for (var i = 1; i <= tage.length; i++) {
      var d = tage[i];
      var folgetag = d && (d - vor) / 86400000 === 1;
      if (!folgetag) {
        out.push(gleicherTag(start, vor) ? fmt(start) : fmt(start) + "-" + fmt(vor));
        start = d;
      }
      vor = d;
    }
    return out;
  }

  function verbinde(liste) {
    if (liste.length <= 1) return liste.join("");
    return liste.slice(0, -1).join(", ") + " und " + liste[liste.length - 1];
  }

  // Termin-Eintrag -> die drei Zeilen unter "Kurstermine:"
  function zeilen(eintrag, kurs) {
    if (eintrag.zeilen) return eintrag.zeilen.slice();
    var beginn = parseDatum(eintrag.beginn);
    var tage = erweitereTage(eintrag.termine, beginn);
    var wochen = {};
    tage.forEach(function (d) { wochen[kalenderwoche(d)] = 1; });
    var nw = Object.keys(wochen).length;
    var einheit = (KURSE[kurs] || KURSE.B).einheit;
    var z1 = (nw === 1 ? "1 Woche" : nw + " Wochen") + ", " + tage.length + " " + (tage.length === 1 ? einheit[0] : einheit[1]);
    var out = [z1, verbinde(bereiche(tage))];
    if (eintrag.zeit) out.push("jeweils von " + eintrag.zeit);
    return out;
  }

  // Passenden Kurs in der Liste finden. Ohne Jahr: nächster Termin ab heute-60 Tage.
  function findeKurs(daten, standort, kurs, datum, heute) {
    var liste = ((daten[standort] || {})[kurs]) || [];
    heute = heute || new Date();
    var grenze = new Date(heute); grenze.setDate(grenze.getDate() - 60);
    var treffer = liste.filter(function (e) {
      var b = parseDatum(e.beginn);
      if (b.getDate() !== datum.tag || b.getMonth() + 1 !== datum.monat) return false;
      return datum.jahr ? b.getFullYear() === datum.jahr : b >= grenze;
    });
    treffer.sort(function (a, b) { return parseDatum(a.beginn) - parseDatum(b.beginn); });
    return treffer[0] || null;
  }

  // ---------- HTML der Mail anpassen ----------

  var BLOCK = "p,div,h1,h2,h3,h4,h5,h6,li,td";

  function text(el) { return (el.textContent || "").replace(/ /g, " ").replace(/\s+/g, " ").trim(); }

  function istBlattBlock(el) { return !el.querySelector(BLOCK); }

  // Blöcke ohne weitere Blöcke darin, in Dokumentreihenfolge
  function blaetter(doc) {
    return Array.prototype.filter.call(doc.body.querySelectorAll(BLOCK), istBlattBlock);
  }

  function setzeText(el, zeile) {
    // <br> entfernen, ersten Textknoten befüllen, restliche Textknoten leeren (Formatierung bleibt)
    Array.prototype.slice.call(el.querySelectorAll("br")).forEach(function (br) { br.parentNode.removeChild(br); });
    var walker = el.ownerDocument.createTreeWalker(el, 4 /* SHOW_TEXT */, null, false);
    var knoten = [], n;
    while ((n = walker.nextNode())) knoten.push(n);
    var erster = knoten.filter(function (k) { return k.nodeValue.trim(); })[0] || knoten[0];
    if (!erster) { el.appendChild(el.ownerDocument.createTextNode(zeile)); return; }
    knoten.forEach(function (k) { k.nodeValue = k === erster ? zeile : ""; });
  }

  var STOPP = /^(Ausbildungsinhalt|Kosten|Zusätzliche Kosten|Unterlagen|Mit freundlichen)/i;

  // Gibt neues HTML zurück oder wirft einen Fehler mit verständlicher Meldung
  function passeHtmlAn(html, neueZeilen, beginnDatum) {
    var doc = new DOMParser().parseFromString(html, "text/html");
    var bl = blaetter(doc);

    var kopf = -1;
    for (var i = 0; i < bl.length; i++) if (/^Kurstermine\s*:?$/i.test(text(bl[i]))) { kopf = i; break; }
    if (kopf < 0) throw new Error('Im Text fehlt die Überschrift "Kurstermine:".');

    var erste = -1, letzte = -1;
    for (var j = kopf + 1; j < bl.length; j++) {
      var t = text(bl[j]);
      if (STOPP.test(t)) break;
      if (t) { if (erste < 0) erste = j; letzte = j; }
    }
    if (erste < 0) throw new Error('Unter "Kurstermine:" steht kein Text, den ich ersetzen kann.');

    var vorlage = bl[erste];
    var eltern = vorlage.parentNode;
    var neu = neueZeilen.map(function (z) {
      var c = vorlage.cloneNode(true);
      setzeText(c, z);
      return c;
    });
    neu.forEach(function (c) { eltern.insertBefore(c, vorlage); });
    for (var k = erste; k <= letzte; k++) if (bl[k].parentNode) bl[k].parentNode.removeChild(bl[k]);

    // "Kurs am 14.12.2026" im Einleitungssatz
    if (beginnDatum) {
      var walker = doc.createTreeWalker(doc.body, 4, null, false), n;
      while ((n = walker.nextNode())) {
        if (/Kurs\s+am\s+\d{1,2}\.\d{1,2}\.(\d{2,4})?/.test(n.nodeValue)) {
          n.nodeValue = n.nodeValue.replace(/(Kurs\s+am\s+)\d{1,2}\.\d{1,2}\.(\d{2,4})?/, "$1" + fmtJahr(beginnDatum));
          break;
        }
      }
    }

    var doctype = /^\s*<!DOCTYPE[^>]*>/i.exec(html);
    return (doctype ? doctype[0] + "\n" : "") + doc.documentElement.outerHTML;
  }

  root.Kurstermine = {
    STANDORTE: STANDORTE,
    KURSE: KURSE,
    kursAusBetreff: kursAusBetreff,
    datumAusBetreff: datumAusBetreff,
    standortAusPostfach: standortAusPostfach,
    standortAusText: standortAusText,
    findeKurs: findeKurs,
    zeilen: zeilen,
    parseDatum: parseDatum,
    fmtJahr: fmtJahr,
    passeHtmlAn: passeHtmlAn
  };
})(typeof window !== "undefined" ? window : this);
