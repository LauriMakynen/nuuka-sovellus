// Säästösovelluksen service worker: tallentaa sovelluksen puhelimeen, jotta se aukeaa myös ilman yhteyttä Maciin.
// Polut ovat suhteellisia tämän tiedoston sijaintiin, joten sovellus toimii myös alikansiossa (puhelimen oma tila).
const VERSIO = "saasto-v30";
const TIEDOSTOT = ["./", "manifest.webmanifest", "kuvake-180.png", "kuvake-512.png", "puhelin/ydin.mjs", "puhelin/tyontekija.js", "puhelin/paikallinen.js", "koodi/kuluanalyysi.py", "koodi/budjetti.py", "koodi/api.py", "koodi/asetusmuokkaus.py", "koodi/tekoaly.py", "koodi/siirto.py", "esimerkit/asetukset.csv", "esimerkit/kategoriat.csv", "esimerkit/kauppiaat.csv", "esimerkit/poikkeukset.csv", "esimerkit/rajat.csv", "esimerkit/tavoitteet.csv", "esimerkit/tilaukset.csv", "esimerkit/vuosimenot.csv", "koodi/luettelo.json", "pyodide/pyodide.mjs", "pyodide/pyodide.asm.mjs", "pyodide/pyodide.asm.wasm", "pyodide/python_stdlib.zip", "pyodide/pyodide-lock.json"];
const JUURI = new URL("./", self.location).pathname;   // esim. "/" tai "/nuuka/"
self.addEventListener("install", e => { e.waitUntil(caches.open(VERSIO).then(c => c.addAll(TIEDOSTOT)).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSIO).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const url = new URL(e.request.url);
  // kotikoneen tiedot aina suoraan Macilta (puhelimen omassa tilassa /api/-kutsuja ei tehdä verkkoon lainkaan)
  if (url.origin !== self.location.origin || url.pathname.startsWith(JUURI + "api/") || e.request.method !== "GET") return;
  const avain = e.request.mode === "navigate" ? "./" : url.pathname;
  if (e.request.mode === "navigate") {
    // sovellussivu: ensin Macilta (uusin versio), jos Mac ei vastaa 3 s:ssa, puhelimeen tallennettu versio
    e.respondWith(caches.open(VERSIO).then(async c => {
      const verkosta = fetch(e.request).then(r => { if (r.ok) c.put("./", r.clone()); return r; });
      const aikaraja = new Promise(ok => setTimeout(() => ok(null), 3000));
      try {
        const r = await Promise.race([verkosta, aikaraja]);
        if (r && r.ok) return r;
      } catch (err) {}
      return (await c.match("./")) || (await verkosta.catch(() => null)) || new Response("Ei yhteyttä", {status: 503});
    }));
    return;
  }
  e.respondWith(caches.open(VERSIO).then(async c => {
    const tallessa = await c.match(avain);
    const verkosta = fetch(e.request).then(r => { if (r.ok) c.put(avain, r.clone()); return r; }).catch(() => null);
    return tallessa || (await verkosta) || new Response("Ei yhteyttä", {status: 503});
  }));
});
