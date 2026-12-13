"""
Clauden viikkokommentti (valinnainen, oletuksena pois).

Kun käyttäjä on kytkenyt sen päälle (kotikoneella Nuuka-valikko → Tekoälyn viikkokommentti, puhelimessa Asetukset),
Claudelle lähetetään kerran viikossa VAIN kuluneen viikon koostetut luvut: summat kategorioittain, tulot, sijoitukset,
rahaliikenne, nollapäivät ja keskimääräisen viikon vastaavat luvut. Kauppojen nimiä, yksittäisiä ostoksia, päivämääriä
viikkoa tarkemmin, tilinumeroita tai nimiä EI lähetetä. API-avain on vain laitteella (data/anthropic_avain.txt).

Kotikone lähettää pyynnön SDK:lla (paivita). Puhelimessa (Pyodide) Python päättää, tarvitaanko kommentti, ja rakentaa
saman pyynnön (tarvitaan → pyynto_runko); selain lähettää sen fetchillä ja antaa vastauksen takaisin (tallenna_vastaus).

Tämä on Nuukan ainoa verkkoyhteys internetiin, ja se on käyttäjän erikseen hyväksymä poikkeus tietosuojasääntöön.
"""
import datetime
import json
import os
import re
import time

import budjetti as bu

ka = bu.ka
MALLI = "claude-opus-5-5"
AVAIN = os.path.join(bu.DATA, "anthropic_avain.txt")
TIEDOSTO = os.path.join(bu.DATA, "tekoaly.json")
BETA = "server-side-fallback-2026-07-01"
UUSI_YRITYS = 6 * 3600          # epäonnistunut pyyntö yritetään uudelleen 6 tunnin päästä
PAALLE = ("paalle", "päälle", "kylla", "kyllä")

JARJESTELMA = """Olet Nuuka, suomalaisen opiskelijan säästösovelluksen ystävällinen ja tarkka talousvalmentaja.
Saat kuluneen viikon koostetut luvut ja keskimääräisen viikon (edellisten viikkojen keskiarvo, enintään vuosi)
vastaavat luvut JSON-muodossa. Kirjoita niistä
lyhyt kommentti suomeksi (enintään 90 sanaa, ei otsikoita eikä luetteloita):
- mikä viikossa oli olennaista verrattuna keskimääräiseen viikkoon (käytä lukuja, pyöristä euroihin)
- yksi konkreettinen, lukuihin perustuva vinkki ensi viikolle
Arjen menot ovat päivittäisiä kulutusmenoja; kiinteät menot (vuokra ym.) näkyvät vain kaikissa menoissa ja osuvat
aina samoille viikoille, joten älä tulkitse niitä muutokseksi. Tulot tulevat yleensä kerran kuussa, joten niiden
viikkovaihtelu on normaalia. Älä anna sijoitussuosituksia yksittäisistä kohteista. Älä keksi tietoja, joita luvuissa
ei ole. Käytä vertailusta sanoja "keskimääräinen viikko" tai "keskimäärin"; älä käytä sanaa "keskiviikko", koska se
tarkoittaa viikonpäivää."""


def lue_asetus():
    return (ka.lue_asetukset().get("tekoaly") or "pois").lower()


def avain():
    if os.environ.get("ANTHROPIC_API_KEY"):
        return os.environ["ANTHROPIC_API_KEY"]
    try:
        with open(AVAIN, encoding="utf-8") as f:
            return f.read().strip() or None
    except OSError:
        return None


def kaytossa():
    if os.environ.get("NUUKA_EI_TEKOALYA"):        # testit eivät koskaan lähetä mitään
        return False
    return lue_asetus() in PAALLE and bool(avain())


def lahetettavat(v):
    """Täsmälleen se, mikä Claudelle lähetetään: vain koostetut luvut (eurot pyöristettynä)."""
    pyor = lambda d: {k: round(x) if isinstance(x, (int, float)) else x for k, x in d.items()}  # noqa: E731
    return dict(viikko=v["viikko"], vertailuviikkoja=v["vertailuviikkoja"], viikon_luvut=pyor(v["luvut"]),
                keskimaarainen_viikko=pyor(v["keskiarvo"]) if v["keskiarvo"] else None,
                arjen_menot_kategorioittain=[dict(kategoria=k, viikko=round(x), keskimaarin=round(kx) if kx is not None else None)
                                             for k, x, kx in v["kategoriat"]])


def lue():
    try:
        with open(TIEDOSTO, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _tallenna(x):
    tmp = TIEDOSTO + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(x, f, ensure_ascii=False, indent=1)
    os.replace(tmp, TIEDOSTO)


def pyynto_runko(tiedot):
    """Messages API -pyynnön runko. Sama kotikoneen SDK-pyynnössä ja puhelimen fetchissä (beta-otsake erikseen)."""
    return dict(
        model=MALLI,
        max_tokens=4000,
        fallbacks="default",                 # jos malli kieltäytyy, sama pyyntö ajetaan varamallilla
        output_config={"effort": "low"},     # lyhyt kommentti: matala ajattelutaso riittää ja on edullinen
        system=JARJESTELMA,
        messages=[{"role": "user", "content": json.dumps(tiedot, ensure_ascii=False)}],
    )


def _teksti(stop_reason, lohkot):
    """Vastauksen teksti (vain text-lohkot) tai None, jos Claude kieltäytyi tai tekstiä ei ole."""
    if stop_reason == "refusal":
        return None
    teksti = " ".join(t for tyyppi, t in lohkot if tyyppi == "text" and isinstance(t, str)).strip()
    return teksti or None


def pyyda(tiedot, client=None):
    """Pyytää Claudelta kommentin. Palauttaa tekstin tai None (esim. kieltäytyminen)."""
    if client is None:
        import anthropic
        client = anthropic.Anthropic(api_key=avain(), max_retries=2, timeout=120.0)
    vastaus = client.beta.messages.create(betas=[BETA], **pyynto_runko(tiedot))
    return _teksti(vastaus.stop_reason, [(b.type, getattr(b, "text", None)) for b in vastaus.content])


def _valmis_viikko(rivit, meta, aset, tanaan=None):
    """Kulunut viikko, jos sen tiliote on kokonaan ja vertailu on olemassa; muuten None."""
    v = ka.viikkokatsaus(rivit, meta, aset, tanaan or datetime.date.today())
    return v if v and v["valmis"] and v["keskiarvo"] else None


def _tarvitaan(rivit, meta, aset, tanaan=None):
    v = _valmis_viikko(rivit, meta, aset, tanaan)
    if not v:
        return None
    vanha = lue()
    if vanha.get("viikko") == v["alku"] and vanha.get("teksti"):
        return None
    if vanha.get("yritetty_viikko") == v["alku"] and time.time() - vanha.get("yritetty", 0) < UUSI_YRITYS:
        return None
    tiedot = lahetettavat(v)
    return {"viikko": v["alku"], "tiedot": tiedot, "runko": pyynto_runko(tiedot)}


def tarvitaan(rivit, meta, aset, tanaan=None):
    """Tarvitaanko kommentti nyt (päällä, avain annettu, viikko valmis, vertailu olemassa, ei vielä tehty, edellisestä
    epäonnistuneesta yrityksestä 6 h)? Palauttaa {"viikko", "tiedot", "runko"} tai None. Avainta ei palauteta."""
    return _tarvitaan(rivit, meta, aset, tanaan) if kaytossa() else None


def merkitse_lahetettavaksi(viikko, tiedot):
    """Puhelin: pyyntö annettiin selaimelle lähetettäväksi. Täsmälleen nämä luvut tallennetaan kommentin
    "lahetetty"-kenttään, kun vastaus tulee (eivät uudelleen laskettuja, jos tiedot ovat välillä muuttuneet).
    Yritys kirjataan heti (ilman virhettä): jos sovellus suljetaan kesken pyynnön, maksullista pyyntöä ei lähetetä
    uudelleen jokaisella avauksella, vaan aikaisintaan 6 tunnin päästä. Vastaus tai virhe korvaa merkinnän, ja uusi
    avain poistaa sen."""
    x = dict(lue(), odottaa={"viikko": viikko, "tiedot": tiedot}, yritetty_viikko=viikko, yritetty=time.time())
    x.pop("virhe", None)
    _tallenna(x)


def odottavat_tiedot(viikko):
    """Selaimelle annetun pyynnön luvut, jos pyyntö koski tätä viikkoa; muuten None."""
    o = lue().get("odottaa")
    return o["tiedot"] if isinstance(o, dict) and o.get("viikko") == viikko and isinstance(o.get("tiedot"), dict) else None


def merkitse_epaonnistui(viikko, virhe):
    """Epäonnistunut yritys (verkko, avain, kiintiö, kieltäytyminen): uusi yritys aikaisintaan 6 tunnin päästä."""
    x = dict(lue(), yritetty_viikko=viikko, yritetty=time.time(), virhe=str(virhe)[:40])
    x.pop("odottaa", None)
    _tallenna(x)


def _tallenna_kommentti(viikko, teksti, tiedot):
    _tallenna(dict(viikko=viikko, teksti=teksti, luotu=datetime.datetime.now().isoformat(timespec="minutes"),
                   malli=MALLI, lahetetty=tiedot))


def tallenna_vastaus(viikko, tiedot, vastaus_json):
    """Puhelimen fetchin raaka API-vastaus (dict). Palauttaa True, jos kommentti tallennettiin; kieltäytyminen tai
    tyhjä vastaus kirjataan epäonnistuneeksi yritykseksi."""
    teksti = None
    if isinstance(vastaus_json, dict) and isinstance(vastaus_json.get("content"), list):
        teksti = _teksti(vastaus_json.get("stop_reason"),
                         [(b.get("type"), b.get("text")) for b in vastaus_json["content"] if isinstance(b, dict)])
    if not teksti:
        merkitse_epaonnistui(viikko, "ei vastausta")
        return False
    _tallenna_kommentti(viikko, teksti, tiedot)
    return True


def paivita(rivit, meta, aset, tanaan=None, client=None, loki=print):
    """Tekee kommentin kuluneesta viikosta, jos se on päällä, viikko on valmis eikä kommenttia vielä ole.
    Palauttaa True, jos uusi kommentti tehtiin."""
    if client is None and not kaytossa():
        return False
    t = _tarvitaan(rivit, meta, aset, tanaan)
    if not t:
        return False
    try:
        teksti = pyyda(t["tiedot"], client)
    except Exception as e:                   # verkko, avain, kiintiö: yritetään myöhemmin uudelleen
        merkitse_epaonnistui(t["viikko"], type(e).__name__)
        loki(f"Tekoäly: kommentti epäonnistui ({type(e).__name__}), yritetään uudelleen myöhemmin.")
        return False
    if not teksti:
        merkitse_epaonnistui(t["viikko"], "ei vastausta")
        return False
    _tallenna_kommentti(t["viikko"], teksti, t["tiedot"])
    loki(f"Tekoäly: viikon {t['tiedot']['viikko']} kommentti tehty.")
    return True


def aseta(paalla, avain=None):
    """Puhelimen asetus: kommentti päälle/pois ja API-avain. avain: None tai tyhjä = ennallaan, "poista" = poistetaan.
    ValueError, jos avain ei näytä Anthropicin avaimelta tai päälle kytketään ilman avainta (mitään ei muuteta)."""
    a = str(avain or "").strip()
    if a and a != "poista" and not (re.fullmatch(r"sk-ant-[A-Za-z0-9_-]+", a) and len(a) <= 300):
        raise ValueError("Avain ei näytä Anthropicin API-avaimelta (sk-ant-…).")
    if paalla and (a == "poista" or (not a and not os.path.exists(AVAIN))):
        raise ValueError("Anna ensin API-avain.")
    if a == "poista":
        if os.path.exists(AVAIN):
            os.remove(AVAIN)
    elif a:
        os.makedirs(os.path.dirname(AVAIN), exist_ok=True)
        tmp = AVAIN + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(a + "\n")
        try:
            os.chmod(tmp, 0o600)
        except OSError:
            pass
        os.replace(tmp, AVAIN)
        x = lue()                            # uusi avain: edellinen epäonnistuminen (esim. väärä avain) ei odota 6 h
        if "yritetty_viikko" in x or "virhe" in x:
            for k in ("yritetty_viikko", "yritetty", "virhe"):
                x.pop(k, None)
            _tallenna(x)
    import asetusmuokkaus
    asetusmuokkaus.aseta_suoraan("tekoaly", "paalle" if paalla else "pois")


def tilannekuvaan():
    """Puhelimelle: kommentti, onko tekoäly päällä (kytketty = asetus, paalla = asetus ja avain), onko avain
    annettu ja viimeisimmän yrityksen virhe. Avainta ei koskaan laiteta tilannekuvaan."""
    x = lue()
    return dict(paalla=kaytossa(), kytketty=lue_asetus() in PAALLE, avain_annettu=bool(avain()),
                viikko=x.get("viikko"), teksti=x.get("teksti"), luotu=x.get("luotu"), lahetetty=x.get("lahetetty"),
                virhe=x.get("virhe"), yritetty_viikko=x.get("yritetty_viikko"))
