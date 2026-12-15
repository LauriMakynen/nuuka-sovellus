// Säästösovelluksen service worker: tallentaa sovelluksen puhelimeen, jotta se aukeaa myös ilman yhteyttä Maciin.
// Polut ovat suhteellisia tämän tiedoston sijaintiin, joten sovellus toimii myös alikansiossa (puhelimen oma tila).
const VERSIO = "saasto-v42";
// Pyodide (~13 Mt) omassa välimuistissaan: sovelluspäivitys ei lataa sitä uudelleen, vain Pyodiden version vaihto.
// Koonti (tyokalut/kokoa_puhelin.py) asettaa version ja täyttää listan; kotikonetilassa lista on tyhjä.
const PYODIDE_VERSIO = "pyodide-314.0.8";
const TIEDOSTOT = ["./", "manifest.webmanifest", "kuvake-180.png", "kuvake-512.png", "puhelin/ydin.mjs", "puhelin/tyontekija.js", "puhelin/paikallinen.js", "koodi/kuluanalyysi.py", "koodi/budjetti.py", "koodi/api.py", "koodi/asetusmuokkaus.py", "koodi/tekoaly.py", "koodi/siirto.py", "esimerkit/asetukset.csv", "esimerkit/kategoriat.csv", "esimerkit/kauppiaat.csv", "esimerkit/poikkeukset.csv", "esimerkit/rajat.csv", "esimerkit/tavoitteet.csv", "esimerkit/tilaukset.csv", "esimerkit/vuosimenot.csv", "koodi/luettelo.json"];
const PYODIDE_TIEDOSTOT = ["pyodide/pyodide.mjs", "pyodide/pyodide.asm.mjs", "pyodide/pyodide.asm.wasm", "pyodide/python_stdlib.zip", "pyodide/pyodide-lock.json"];
const JUURI = new URL("./", self.location).pathname;   // esim. "/" tai "/nuuka/"
// Puuttuva tiedosto otetaan ensin muista välimuisteista (esim. vanha yhteinen "saasto-vNN", jossa sama Pyodide samoilla
// osoitteilla), vasta sitten verkosta. Toisen Pyodide-version välimuistia ei käytetä (samat osoitteet, eri sisältö).
// Tiedosto kerrallaan: keskeytynyt asennus jatkuu seuraavalla kerralla. Jos jokin jää saamatta, asennus hylätään,
// joten vanha versio pysyy käytössä.
async function asennaPyodide() {
  if (!PYODIDE_TIEDOSTOT.length) return;
  const c = await caches.open(PYODIDE_VERSIO);
  const muut = (await caches.keys()).filter(n => n !== PYODIDE_VERSIO && !n.startsWith("pyodide-"));
  for (const t of PYODIDE_TIEDOSTOT) {
    if (await c.match(t)) continue;
    let vanha;
    for (const n of muut) { vanha = await (await caches.open(n)).match(t); if (vanha && vanha.ok) break; vanha = null; }
    if (vanha) await c.put(t, vanha);
    else await c.add(t);
  }
}
self.addEventListener("install", e => { e.waitUntil(Promise.all([caches.open(VERSIO).then(c => c.addAll(TIEDOSTOT)), asennaPyodide()]).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSIO && k !== PYODIDE_VERSIO).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const url = new URL(e.request.url);
  // kotikoneen tiedot aina suoraan Macilta (puhelimen omassa tilassa /api/-kutsuja ei tehdä verkkoon lainkaan)
  if (url.origin !== self.location.origin || url.pathname.startsWith(JUURI + "api/") || e.request.method !== "GET") return;
  const avain = e.request.mode === "navigate" ? "./" : url.pathname;
  if (e.request.mode === "navigate") {
    // sovellussivu: ensin Macilta (uusin versio), jos Mac ei vastaa 3 s:ssa, puhelimeen tallennettu versio
    e.respondWith(caches.open(VERSIO).then(async c => {
      const verkosta = fetch(e.request).then(r => { if (r.ok) c.put("./", r.clone()).catch(() => {}); return r; });
      const aikaraja = new Promise(ok => setTimeout(() => ok(null), 3000));
      try {
        const r = await Promise.race([verkosta, aikaraja]);
        if (r && r.ok) return r;
      } catch (err) {}
      return (await c.match("./")) || (await verkosta.catch(() => null)) || new Response("Ei yhteyttä", {status: 503});
    }));
    return;
  }
  if (url.pathname.startsWith(JUURI + "pyodide/")) {
    // Pyodiden tiedostot eivät muutu saman version sisällä: välimuistista, verkosta vain jos puuttuu
    e.respondWith(caches.open(PYODIDE_VERSIO).then(async c => {
      const tallessa = await c.match(avain);
      if (tallessa) return tallessa;
      let r;
      try { r = await fetch(e.request); } catch (err) { return new Response("Ei yhteyttä", {status: 503}); }
      if (r.ok) { try { await c.put(avain, r.clone()); } catch (err) {} }   // tallennusvirhe (esim. tila täynnä) ei hylkää hyvää vastausta
      return r;
    }));
    return;
  }
  e.respondWith(caches.open(VERSIO).then(async c => {
    const tallessa = await c.match(avain);
    const verkosta = fetch(e.request).then(r => { if (r.ok) c.put(avain, r.clone()).catch(() => {}); return r; }).catch(() => null);
    return tallessa || (await verkosta) || new Response("Ei yhteyttä", {status: 503});
  }));
});
