// Web Worker (moduulityö, iOS 15+): Pyodide + Nuukan Python-laskenta puhelimessa ilman kotikonetta.
// Luodaan paikallinen.js:stä: new Worker(".../puhelin/tyontekija.js", {type: "module"}).
//
// Julkaisukansion rakenne (polut tämän tiedoston osoitteesta):
//   ../pyodide/pyodide.mjs ja muut Pyodiden tiedostot
//   ../koodi/luettelo.json   {"koodi": ["kuluanalyysi.py", "budjetti.py", ...], "esimerkit": ["asetukset.csv", ...]}
//   ../koodi/<nimi>.py       luettelon "koodi"-tiedostot
//   ../esimerkit/<nimi>.csv  luettelon "esimerkit"-tiedostot (ensikäynnistyksen asetukset, ei tiliotteita)
//
// Viestit: sisään {id, polku, metodi, runko} → ulos {id, status, json}. Käynnistyksen lopuksi {valmis: true} tai {virhe}.
// Tiedot säilyvät IndexedDB:ssä (IDBFS, /nuuka/tallessa). Kirjoittavan kutsun (POST) vastaus lähetetään vasta, kun
// tiedot on tallennettu, joten sivun sulkeminen heti vastauksen jälkeen ei hukkaa kirjausta.
import { loadPyodide } from "../pyodide/pyodide.mjs";
import { kaynnista, luoPalvelija, POLUT } from "./ydin.mjs";

const osoite = (polku) => new URL(polku, import.meta.url).href;

async function haeTeksti(polku) {
  const r = await fetch(osoite(polku));
  if (!r.ok) throw new Error(`Tiedostoa ${polku} ei saatu (${r.status}).`);
  return r.text();
}

function synkronoi(pyodide, lataa) {
  // lataa = true: IndexedDB → muisti (käynnistys); false: muisti → IndexedDB (tallennus).
  return new Promise((ok, virhe) => pyodide.FS.syncfs(lataa, (e) => (e ? virhe(e) : ok())));
}

async function alusta() {
  const [pyodide, luettelo] = await Promise.all([
    loadPyodide({ indexURL: osoite("../pyodide/") }),
    haeTeksti("../koodi/luettelo.json").then(JSON.parse),
  ]);
  const koodi = {}, esimerkit = {};
  await Promise.all([
    ...(luettelo.koodi || []).map(async (n) => { koodi[n] = await haeTeksti("../koodi/" + n); }),
    ...(luettelo.esimerkit || []).map(async (n) => { esimerkit[n] = await haeTeksti("../esimerkit/" + n); }),
  ]);
  pyodide.FS.mkdirTree(POLUT.tallessa);
  pyodide.FS.mount(pyodide.FS.filesystems.IDBFS, {}, POLUT.tallessa);
  await synkronoi(pyodide, true);
  await kaynnista(pyodide, { koodi, esimerkit });
  await synkronoi(pyodide, false);   // ensikäynnistyksen esimerkkiasetukset talteen
  return pyodide;
}

const valmis = alusta();
valmis.then(() => self.postMessage({ valmis: true }),
            (e) => self.postMessage({ virhe: "Laskennan käynnistys epäonnistui: " + ((e && e.message) || e) }));

// Pyynnöt yksi kerrallaan, ja jokainen saa vastauksen (ks. ydin.mjs: luoPalvelija).
const palvele = luoPalvelija({
  valmis,
  tallenna: (pyodide) => synkronoi(pyodide, false),
  laheta: (v) => self.postMessage(v),
});
self.onmessage = (e) => { void palvele(e.data); };   // palvele ei hylkää koskaan: jokainen pyyntö saa vastauksen
