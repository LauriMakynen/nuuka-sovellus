// Pääsäikeen sovitin puhelimen paikalliseen laskentaan (tavallinen skripti: <script src="puhelin/paikallinen.js">).
// window.paikallinenHaku(url, asetukset) toimii kuten fetch sovelluksen /api/-kutsuille, mutta vastaus tulee
// Web Workerista (tyontekija.js), jossa Nuukan Python-koodi pyörii Pyodidella. Ei verkkokutsuja.
// Worker käynnistetään heti, kun tämä skripti latautuu, jotta Pyodide ehtii latautua sillä aikaa, kun sivu piirtyy.
//
// Sovellus ei saa jäädä jumiin (jumiutuminen on pahin vika): jokainen kutsu päättyy vastaukseen tai virheeseen.
//   - käynnistys odotetaan enintään KAYNNISTYS_MS → Error("Laskenta ei käynnistynyt")
//   - yksi kutsu enintään VASTAUS_MS (tiliotteen tuonti iPhonessa) → Error("Laskenta ei vastannut")
//   - jos Worker kaatuu valmistumisen jälkeen, kesken olevat ja uudet kutsut → Error(PYSAHTYI)
//   - epäonnistunut käynnistys ei jää voimaan: virheen jälkeen seuraava kutsu käynnistää uuden Workerin; paikallinenUudelleen()
//     ("Yritä uudelleen") tekee saman myös kaatuneelle Workerille. window.paikallinenValmis = Worker valmis.
(function () {
  "use strict";
  var KAYNNISTYS_MS = 60000;
  var VASTAUS_MS = 120000;
  var PYSAHTYI = "Laskenta pysähtyi – avaa sovellus uudelleen.";
  var skripti = (document.currentScript && document.currentScript.src) || location.href;
  var tyontekijaOsoite = new URL("tyontekija.js", skripti);

  var odottavat = new Map();   // id → {ok, virhe, ajastin}
  var seuraava = 1;
  var tyontekija;
  var onValmis = false;
  var epaonnistui = false;     // käynnistys päättyi virheeseen
  var ilmoitettu = false;      // ... ja virhe on kerrottu kutsujalle: seuraava kutsu käynnistää uuden Workerin
  var rikki = null;            // Error, kun Worker on kaatunut valmistumisen jälkeen
  var valmis;

  function hylkaaKaikki(virhe) {
    odottavat.forEach(function (o) { clearTimeout(o.ajastin); o.virhe(virhe); });
    odottavat.clear();
  }

  function kaynnista() {
    if (tyontekija) { try { tyontekija.terminate(); } catch (_) { /* jo pysähtynyt */ } }
    tyontekija = null;
    onValmis = false; epaonnistui = false; ilmoitettu = false; rikki = null;
    window.paikallinenValmis = false;
    var oma;                   // tämän käynnistyksen Worker: vanhan Workerin myöhäiset viestit ohitetaan
    valmis = new Promise(function (ok, virhe) {
      function hylkaa(e) { if (oma === tyontekija && !onValmis) epaonnistui = true; virhe(e); }
      try {
        oma = tyontekija = new Worker(tyontekijaOsoite, { type: "module" });
      } catch (e) {
        epaonnistui = true;
        virhe(new Error("Laskentaa ei voitu käynnistää: " + ((e && e.message) || e)));
        return;
      }
      function kaatui(e) {
        if (oma !== tyontekija) return;
        if (onValmis) {
          // Kaatui kesken käytön: ei jäädä odottamaan vastauksia, joita ei koskaan tule.
          rikki = new Error(PYSAHTYI);
          window.paikallinenValmis = false;
          try { oma.terminate(); } catch (_) { /* jo pysähtynyt */ }
          hylkaaKaikki(rikki);
        } else {
          // Esim. tiedosto puuttuu tai moduulia ei voi ladata.
          hylkaa(new Error("Laskennan virhe: " + ((e && e.message) || "Workeria ei voitu ladata.")));
        }
      }
      oma.onmessage = function (e) {
        if (oma !== tyontekija) return;
        var d = e.data || {};
        if (d.valmis) { onValmis = true; window.paikallinenValmis = true; ok(); return; }
        if (d.id == null) { if (d.virhe && !onValmis) hylkaa(new Error(d.virhe)); return; }
        var o = odottavat.get(d.id);
        if (!o) return;          // aikarajan jälkeen tullut vastaus
        odottavat.delete(d.id);
        clearTimeout(o.ajastin);
        o.ok(d);
      };
      oma.onerror = kaatui;
      oma.onmessageerror = kaatui;
    });
    valmis.catch(function () { /* virhe näytetään kutsujalle paikallinenHaku-kutsussa */ });
  }
  kaynnista();

  // "Yritä uudelleen": uusi Worker, jos käynnistys epäonnistui tai Worker kaatui. Käynnissä olevaa ei keskeytetä.
  // Palauttaa true, jos käynnistettiin uudelleen.
  window.paikallinenUudelleen = function () {
    if (!epaonnistui && !rikki) return false;
    kaynnista();
    return true;
  };

  function odotaValmista() {
    return new Promise(function (ok, virhe) {
      var ajastin = setTimeout(function () { virhe(new Error("Laskenta ei käynnistynyt")); }, KAYNNISTYS_MS);
      valmis.then(function () { clearTimeout(ajastin); ok(); },
                  function (e) { clearTimeout(ajastin); virhe(e); });
    });
  }

  function lue(body) {
    if (body == null || body === "") return null;
    if (typeof body !== "string") return body;
    try { return JSON.parse(body); }
    catch (e) { throw new Error("Pyynnön sisältö ei ole kelvollista JSONia."); }
  }

  // asetukset: {method, body} kuten fetchissä (body = JSON-merkkijono). Signal ja otsakkeet ohitetaan:
  // paikallinen kutsu ei katkea fetchin aikarajaan (tiliotteen tuonti voi kestää), eikä CSRF-otsaketta tarvita.
  window.paikallinenHaku = async function (url, asetukset) {
    asetukset = asetukset || {};
    var metodi = String(asetukset.method || "GET").toUpperCase();
    var runko = lue(asetukset.body);
    if (rikki) throw rikki;
    if (epaonnistui && ilmoitettu) kaynnista();   // käynnistysvirhe on jo kerrottu: yritetään uudella Workerilla
    try { await odotaValmista(); }
    catch (e) { if (epaonnistui) ilmoitettu = true; throw e; }
    if (rikki) throw rikki;
    var polku = new URL(String(url), location.href).pathname;
    var vastaus = await new Promise(function (ok, virhe) {
      var id = seuraava++;
      var o = { ok: ok, virhe: virhe };
      o.ajastin = setTimeout(function () {
        odottavat.delete(id);
        virhe(new Error("Laskenta ei vastannut"));
      }, VASTAUS_MS);
      odottavat.set(id, o);
      try {
        tyontekija.postMessage({ id: id, polku: polku, metodi: metodi, runko: runko });
      } catch (e) {
        odottavat.delete(id);
        clearTimeout(o.ajastin);
        virhe(new Error("Pyyntöä ei voitu lähettää laskennalle: " + ((e && e.message) || e)));
      }
    });
    var status = vastaus.status, json = vastaus.json;
    return {
      ok: status >= 200 && status < 300,
      status: status,
      json: async function () { return json; },
      text: async function () { return JSON.stringify(json); },
    };
  };
})();
