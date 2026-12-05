"""
Clauden viikkokommentti (valinnainen, oletuksena pois).

Kun käyttäjä on kytkenyt sen päälle kotikoneella (Nuuka-valikko → Tekoälyn viikkokommentti), kotikone lähettää
Claudelle kerran viikossa VAIN kuluneen viikon koostetut luvut: summat kategorioittain, tulot, sijoitukset,
rahaliikenne, nollapäivät ja keskimääräisen viikon vastaavat luvut. Kauppojen nimiä, yksittäisiä ostoksia, päivämääriä
viikkoa tarkemmin, tilinumeroita tai nimiä EI lähetetä. API-avain on vain kotikoneella (data/anthropic_avain.txt).

Tämä on Nuukan ainoa verkkoyhteys internetiin, ja se on käyttäjän erikseen hyväksymä poikkeus tietosuojasääntöön.
"""
import datetime
import json
import os
import time

import budjetti as bu

ka = bu.ka
MALLI = "claude-opus-5-5"
AVAIN = os.path.join(bu.DATA, "anthropic_avain.txt")
TIEDOSTO = os.path.join(bu.DATA, "tekoaly.json")
UUSI_YRITYS = 6 * 3600          # epäonnistunut pyyntö yritetään uudelleen 6 tunnin päästä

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
    return lue_asetus() in ("paalle", "päälle", "kylla", "kyllä") and bool(avain())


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


def pyyda(tiedot, client=None):
    """Pyytää Claudelta kommentin. Palauttaa tekstin tai None (esim. kieltäytyminen)."""
    if client is None:
        import anthropic
        client = anthropic.Anthropic(api_key=avain(), max_retries=2, timeout=120.0)
    vastaus = client.beta.messages.create(
        model=MALLI,
        max_tokens=4000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",                 # jos malli kieltäytyy, sama pyyntö ajetaan varamallilla
        output_config={"effort": "low"},     # lyhyt kommentti: matala ajattelutaso riittää ja on edullinen
        system=JARJESTELMA,
        messages=[{"role": "user", "content": json.dumps(tiedot, ensure_ascii=False)}],
    )
    if vastaus.stop_reason == "refusal":
        return None
    teksti = " ".join(b.text for b in vastaus.content if b.type == "text").strip()
    return teksti or None


def paivita(rivit, meta, aset, tanaan=None, client=None, loki=print):
    """Tekee kommentin kuluneesta viikosta, jos se on päällä, viikko on valmis eikä kommenttia vielä ole.
    Palauttaa True, jos uusi kommentti tehtiin."""
    if client is None and not kaytossa():
        return False
    v = ka.viikkokatsaus(rivit, meta, aset, tanaan or datetime.date.today())
    if not v or not v["valmis"] or not v["keskiarvo"]:
        return False
    vanha = lue()
    if vanha.get("viikko") == v["alku"] and vanha.get("teksti"):
        return False
    if vanha.get("yritetty_viikko") == v["alku"] and time.time() - vanha.get("yritetty", 0) < UUSI_YRITYS:
        return False
    tiedot = lahetettavat(v)
    try:
        teksti = pyyda(tiedot, client)
    except Exception as e:                   # verkko, avain, kiintiö: yritetään myöhemmin uudelleen
        _tallenna(dict(vanha, yritetty_viikko=v["alku"], yritetty=time.time(), virhe=type(e).__name__))
        loki(f"Tekoäly: kommentti epäonnistui ({type(e).__name__}), yritetään uudelleen myöhemmin.")
        return False
    if not teksti:
        _tallenna(dict(vanha, yritetty_viikko=v["alku"], yritetty=time.time(), virhe="ei vastausta"))
        return False
    _tallenna(dict(viikko=v["alku"], teksti=teksti, luotu=datetime.datetime.now().isoformat(timespec="minutes"),
                   malli=MALLI, lahetetty=tiedot))
    loki(f"Tekoäly: viikon {v['viikko']} kommentti tehty.")
    return True


def tilannekuvaan():
    """Puhelimelle: kommentti ja tieto, onko tekoäly päällä (avainta ei koskaan lähetetä puhelimeen)."""
    x = lue()
    return dict(paalla=kaytossa(), viikko=x.get("viikko"), teksti=x.get("teksti"), luotu=x.get("luotu"),
                lahetetty=x.get("lahetetty"))
