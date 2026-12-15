// Puhelimen laskennan yhteinen logiikka: Web Worker (tyontekija.js) ja Node-testit (tests/puhelin_ydin_aja.mjs).
// Ei selaimen globaaleja (window, self, indexedDB), joten Node voi tuoda tämän sellaisenaan.
//
// Tiedostot Pyodiden tiedostojärjestelmässä:
//   /nuuka/koodi             Python-koodi; kirjoitetaan joka käynnistyksessä uudelleen (MEMFS), jotta päivitys tulee voimaan
//   /nuuka/tallessa/data     KULUANALYYSI_DATA: asetukset, tiliotteet (selaimessa IDBFS, säilyy)
//   /nuuka/tallessa/sovellus SAASTO_DATA: pikakirjaukset, harkintalista, PIN (selaimessa IDBFS, säilyy)

// Koodi, jonka laskenta tarvitsee (polut repon juuresta). Julkaisukansiossa tiedostot ovat litteästi koodi/-kansiossa.
export const KOODITIEDOSTOT = ["kuluanalyysi.py", "saastosovellus/budjetti.py", "saastosovellus/api.py",
                               "saastosovellus/asetusmuokkaus.py", "saastosovellus/tekoaly.py",
                               "saastosovellus/siirto.py"];

export const POLUT = { koodi: "/nuuka/koodi", tallessa: "/nuuka/tallessa",
                       data: "/nuuka/tallessa/data", sovellus: "/nuuka/tallessa/sovellus" };

const perusnimi = (p) => String(p).split("/").pop();

/** Kirjoittaa koodin, kopioi ensikäynnistyksessä esimerkkiasetukset (ei tiliotteita) ja tuo api-moduulin.
 *  koodi: {polku: teksti}, esimerkit: {nimi: teksti}. polut: oletuksena POLUT (testit voivat vaihtaa). */
export async function kaynnista(pyodide, { koodi = {}, esimerkit = {} } = {}, polut = POLUT) {
  const FS = pyodide.FS;
  FS.mkdirTree(polut.koodi);
  for (const [polku, teksti] of Object.entries(koodi)) FS.writeFile(polut.koodi + "/" + perusnimi(polku), teksti);

  FS.mkdirTree(polut.data + "/tiliotteet");
  FS.mkdirTree(polut.sovellus);
  if (!FS.analyzePath(polut.data + "/asetukset.csv").exists) {
    // Ensikäynnistys. Asetukset kirjoitetaan viimeisenä, jotta keskeytynyt kopiointi tehdään seuraavalla kerralla uudelleen.
    const tiedostot = Object.entries(esimerkit).map(([n, t]) => [perusnimi(n), t]).filter(([n]) => n.endsWith(".csv"));
    tiedostot.sort(([a], [b]) => (a === "asetukset.csv") - (b === "asetukset.csv"));
    for (const [nimi, teksti] of tiedostot) {
      const kohde = polut.data + "/" + nimi;
      if (nimi === "asetukset.csv" || !FS.analyzePath(kohde).exists) FS.writeFile(kohde, teksti);
    }
  }

  const p = pyodide.toPy(polut);
  pyodide.globals.set("_nuuka_polut", p);
  p.destroy();
  pyodide.runPython(PYTHON_ALUSTUS);
}

// Reititys Pythonissa: virheet napataan samassa paikassa, ja tiliotteen ja siirtotiedoston base64 puretaan suoraan bytesiksi.
const PYTHON_ALUSTUS = `
import os, sys
os.environ["KULUANALYYSI_DATA"] = _nuuka_polut["data"]
os.environ["SAASTO_DATA"] = _nuuka_polut["sovellus"]
os.environ["NUUKA_EI_TUONTIA"] = "1"     # puhelimessa ei ole Latauksia; tiliote tuodaan /api/tiliote-kutsulla
# Viikkokommentti: Python ei tee puhelimessa verkkokutsuja; se rakentaa pyynnön (/api/tekoaly/pyynto), jonka selain
# lähettää vain, kun käyttäjä on kytkenyt kommentin päälle ja antanut avaimen (oletuksena pois).
if _nuuka_polut["koodi"] not in sys.path:
    sys.path.insert(0, _nuuka_polut["koodi"])
del _nuuka_polut
import api


def _nuuka_kasittele(polku, metodi, runko_json):
    import base64, binascii, json, traceback
    runko = json.loads(runko_json) if runko_json else None
    if not isinstance(runko, dict):
        runko = {}

    def tulos(r):
        return 200 if not isinstance(r, dict) or r.get("ok", True) is not False else 400, r

    def tila():
        return 200, api.tila()

    def analyysi():
        return tulos(api.analyysi())

    def synkronoi():
        return 200, api.synkronoi(runko)

    def kirjaudu():
        if api.tarkista_pin(str(runko.get("pin", ""))):
            return 200, {"ok": True}
        return 401, {"virhe": "Väärä PIN-koodi."}

    def pin_get():
        return 200, {"asetettu": api.pin_asetettu()}

    def pin_post():
        # PIN-koodin vaihto vaatii vanhan, ettei kuka tahansa puhelimen käsiinsä saanut voi vaihtaa sitä.
        if api.pin_asetettu() and not api.tarkista_pin(str(runko.get("vanha", ""))):
            return 403, {"virhe": "PIN-koodi on jo asetettu. Vaihtaminen vaatii vanhan PIN-koodin."}
        return tulos(api.aseta_pin(runko.get("pin")))

    def pin_nollaa():
        return tulos(api.nollaa_pin(runko.get("vahvistus")))

    def tiliote():
        try:
            sisalto = base64.b64decode(str(runko.get("sisalto_b64", "")), validate=True)
        except (binascii.Error, ValueError):
            return 400, {"ok": False, "virhe": "Tiedoston sisältö ei ole kelvollinen."}
        return tulos(api.tuo_tiliote(runko.get("nimi"), sisalto))

    def siirto():
        try:
            sisalto = base64.b64decode(str(runko.get("sisalto_b64", "")), validate=True)
        except (binascii.Error, ValueError):
            return 400, {"ok": False, "virhe": "Tiedoston sisältö ei ole kelvollinen."}
        return tulos(api.tuo_siirto(sisalto))

    def varmuuskopio():
        return tulos(api.varmuuskopio())

    def varmuuskopio_tehty():
        return tulos(api.varmuuskopio_tehty())

    def luokittelu():
        return 200, api.luokittelu()

    def luokittele():
        return tulos(api.luokittele(runko.get("nimi"), runko.get("kategoria"), runko.get("hakusana"),
                                    runko.get("uusi_tyyppi")))

    def siirra():
        return tulos(api.siirra_kategoriaan(runko.get("nimi"), runko.get("kategoria"), runko.get("kaikki") is True,
                                            runko.get("pvm"), runko.get("summa"), runko.get("hakusana")))

    def tekoaly_pyynto():
        return 200, api.tekoaly_pyynto()

    def tekoaly_vastaus():
        return tulos(api.tekoaly_vastaus(runko.get("viikko"), runko.get("vastaus")))

    def tekoaly_virhe():
        return tulos(api.tekoaly_virhe(runko.get("viikko"), runko.get("virhe")))

    def tekoaly_asetus():
        return tulos(api.tekoaly_asetus(runko.get("paalla") is True, runko.get("avain")))

    def tekoaly_kysy_pyynto():
        return tulos(api.tekoaly_kysy_pyynto(runko.get("laji"), runko.get("kysymys")))

    def tekoaly_kysy_vastaus():
        return tulos(api.tekoaly_kysy_vastaus(runko.get("laji"), runko.get("vastaus")))

    def tekoaly_kysy_virhe():
        return tulos(api.tekoaly_kysy_virhe(runko.get("laji"), runko.get("virhe")))

    reitit = {
        "/api/tila": {"GET": tila},
        "/api/analyysi": {"GET": analyysi},
        "/api/synkronoi": {"POST": synkronoi},
        "/api/kirjaudu": {"POST": kirjaudu},
        "/api/pin": {"GET": pin_get, "POST": pin_post},
        "/api/pin/nollaa": {"POST": pin_nollaa},
        "/api/tiliote": {"POST": tiliote},
        "/api/siirto": {"POST": siirto},
        "/api/varmuuskopio": {"GET": varmuuskopio},
        "/api/varmuuskopio/tehty": {"POST": varmuuskopio_tehty},
        "/api/luokittelu": {"GET": luokittelu},
        "/api/luokittele": {"POST": luokittele},
        "/api/siirra": {"POST": siirra},
        "/api/tekoaly/pyynto": {"GET": tekoaly_pyynto},
        "/api/tekoaly/vastaus": {"POST": tekoaly_vastaus},
        "/api/tekoaly/virhe": {"POST": tekoaly_virhe},
        "/api/tekoaly/asetus": {"POST": tekoaly_asetus},
        "/api/tekoaly/kysy/pyynto": {"POST": tekoaly_kysy_pyynto},
        "/api/tekoaly/kysy/vastaus": {"POST": tekoaly_kysy_vastaus},
        "/api/tekoaly/kysy/virhe": {"POST": tekoaly_kysy_virhe},
    }
    if polku not in reitit:
        status, r = 404, {"virhe": "Tuntematon osoite: " + polku}
    elif metodi not in reitit[polku]:
        status, r = 405, {"virhe": "Väärä metodi: " + metodi}
    else:
        try:
            status, r = reitit[polku][metodi]()
        except Exception as e:
            traceback.print_exc()
            status, r = 500, {"virhe": f"{type(e).__name__}: {e}"[:200]}
    return json.dumps({"status": status, "json": r}, default=str)
`;

/** Polku muotoon /api/...: hyväksyy täyden osoitteen, alikansion (GitHub Pages) ja kyselyn. */
export function apipolku(url) {
  let p = String(url).split(/[?#]/)[0];
  const i = p.indexOf("/api/");
  if (i >= 0) p = p.slice(i);
  else if (p.startsWith("api/")) p = "/" + p;
  return p;
}

/** Käsittelee yhden pyynnön {polku, metodi, runko} → {status, json}. runko on olio (tai null). */
export async function kasittele(pyodide, { polku, metodi = "GET", runko = null } = {}) {
  const f = pyodide.globals.get("_nuuka_kasittele");
  try {
    const vastaus = f(apipolku(polku), String(metodi || "GET").toUpperCase(), runko == null ? "" : JSON.stringify(runko));
    return JSON.parse(vastaus);
  } finally {
    f.destroy();
  }
}

const virheteksti = (e) => String((e && e.message) || e).slice(0, 200);

function aikaraja(lupaus, ms, viesti) {
  let ajastin;
  return Promise.race([lupaus, new Promise((_, hylkaa) => { ajastin = setTimeout(() => hylkaa(new Error(viesti)), ms); })])
    .finally(() => clearTimeout(ajastin));
}

/** Workerin pyyntöjono. Palauttaa funktion viesti {id, polku, metodi, runko} → Promise, joka täyttyy, kun vastaus
 *  on lähetetty. Pyynnöt käsitellään yksi kerrallaan (Python ja tallennus eivät saa olla käynnissä yhtä aikaa), ja
 *  jokainen pyyntö saa vastauksen {id, status, json}, vaikka käsittely, tallennus tai lähetys epäonnistuisi:
 *  jono ei saa koskaan jäädä jumiin (sovellus jumittaisi).
 *    valmis: Promise<pyodide>; kasittele(pyodide, pyynto) → {status, json};
 *    tallenna(pyodide) → Promise (syncfs); laheta(viesti) (postMessage); tallennusMs: tallennuksen aikaraja. */
export function luoPalvelija({ valmis, kasittele: kasittelija = kasittele, tallenna, laheta, tallennusMs = 30000 }) {
  let jono = Promise.resolve();

  async function yksi(viesti) {
    const { polku, metodi = "GET", runko = null } = viesti || {};
    const kirjoittava = String(metodi).toUpperCase() !== "GET";
    if (typeof polku !== "string") return { vastaus: { status: 400, json: { virhe: "Virheellinen pyyntö." } } };
    let pyodide;
    try { pyodide = await valmis; }
    catch (e) { return { vastaus: { status: 503, json: { virhe: "Laskenta ei käynnistynyt: " + virheteksti(e) } } }; }
    let vastaus;
    try { vastaus = await kasittelija(pyodide, { polku, metodi, runko }); }
    catch (e) { vastaus = { status: 500, json: { virhe: virheteksti(e) } }; }
    if (!vastaus || typeof vastaus.status !== "number") vastaus = { status: 500, json: { virhe: "Laskenta ei antanut vastausta." } };
    if (kirjoittava) {
      // Myös epäonnistunut kutsu on voinut kirjoittaa jotain, joten tallennetaan aina ennen vastausta.
      try { await aikaraja(Promise.resolve().then(() => tallenna(pyodide, polku)), tallennusMs, "aikaraja ylittyi"); }
      catch (e) { vastaus = { status: 500, json: { virhe: "Tallennus epäonnistui: " + virheteksti(e) } }; }
    }
    // GET voi kirjoittaa välimuistitiedostoja (esim. ennustehistoria); ne tallennetaan vastauksen jälkeen.
    return { vastaus, jalkeen: kirjoittava ? null : () => tallenna(pyodide, polku) };
  }

  function lahetaVarmasti(id, vastaus) {
    try { laheta({ id, status: vastaus.status, json: vastaus.json }); }
    catch (e) {
      try { laheta({ id, status: 500, json: { virhe: "Vastausta ei voitu lähettää: " + virheteksti(e) } }); }
      catch (_) { /* viestikanava on rikki; sovitin huomaa sen aikarajasta */ }
    }
  }

  return function palvele(viesti) {
    const id = viesti && viesti.id !== undefined ? viesti.id : null;
    jono = jono
      .then(() => yksi(viesti))
      .catch((e) => ({ vastaus: { status: 500, json: { virhe: virheteksti(e) } } }))
      .then(async ({ vastaus, jalkeen }) => {
        lahetaVarmasti(id, vastaus);
        if (jalkeen) await aikaraja(Promise.resolve().then(jalkeen), tallennusMs, "aikaraja ylittyi");
      })
      .catch(() => null);
    return jono;
  };
}
