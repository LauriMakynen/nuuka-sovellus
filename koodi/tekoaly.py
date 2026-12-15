"""
Clauden viikkokommentti (valinnainen, oletuksena pois).

Kun käyttäjä on kytkenyt sen päälle (kotikoneella Nuuka-valikko → Tekoälyn viikkokommentti, puhelimessa Asetukset),
Claudelle lähetetään kerran viikossa VAIN kuluneen viikon koostetut luvut: summat kategorioittain, tulot, sijoitukset,
rahaliikenne, nollapäivät ja keskimääräisen viikon vastaavat luvut. Kauppojen nimiä, yksittäisiä ostoksia, päivämääriä
viikkoa tarkemmin, tilinumeroita tai nimiä EI lähetetä. API-avain on vain laitteella (data/anthropic_avain.txt).

Kotikone lähettää pyynnön SDK:lla (paivita). Puhelimessa (Pyodide) Python päättää, tarvitaanko kommentti, ja rakentaa
saman pyynnön (tarvitaan → pyynto_runko); selain lähettää sen fetchillä ja antaa vastauksen takaisin (tallenna_vastaus).

Kysy Nuukalta (vain puhelimen oma tila, vain napin painalluksesta): kolme valmista kysymystä (tilanne nyt, viikko ja
kuukausi, vuosi) ja oma kysymys. Claudelle lähtevät vain lajin koostetut luvut (kysy_lahetettavat; vuosi =
vuosi_lahetettavat) ja kysymyksen teksti. Käyttäjä näkee luvut ennen lähetystä. Tallennus tekoaly.json:n "kysy".
Aiempi erillinen vuosianalyysi ("vuosianalyysi") näytetään edelleen.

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


VUOSI_AVAIMET = ("vuosianalyysi", "vuosi_odottaa", "vuosi_virhe")
KYSY_AVAIMET = ("kysy", "kysy_odottaa", "kysy_virhe")
SAILYTETTAVAT = VUOSI_AVAIMET + KYSY_AVAIMET            # viikkokommentin tallennus säilyttää nämä

KYSYMYKSET = {"nyt": "Mikä tilanne nyt on?", "viikko": "Miltä viikko ja kuukausi näyttävät?",
              "vuosi": "Miten vuosi menee nykyisellään?"}
LAJIT = ("nyt", "viikko", "vuosi", "oma")
KYSYMYS_MAX = 300

KYSY_JARJESTELMA = """Olet Nuuka, suomalaisen opiskelijan säästösovelluksen ystävällinen ja tarkka talousvalmentaja.
Käyttäjä kysyy taloudestaan. Saat JSON-muodossa kysymyksen ("kysymys") ja siihen liittyvät koostetut luvut ("luvut"):
- nyt: kuluvan kuukauden budjettitilanne. Päiväbudjetti on summa, jonka voi vielä käyttää tänään, jotta kuun
  säästötavoite toteutuu; kuukautta_jaljella on muuttuviin menoihin jäljellä oleva raha; ennuste on kuun lopputulos
  (tulos, 80 %:n väli ala–yla); toipumistila tarkoittaa, että säästötavoite ei enää täyty (vaje euroina).
- viikko: kuluvan viikon ja kuukauden arjen menot kategorioittain, edellinen täysi viikko verrattuna keskimääräiseen
  viikkoon ja kuukauden kategoriat verrattuna kolmen edellisen kuukauden keskiarvoon.
- vuosi: kuluvan vuoden täydet kuukaudet (tulot, menot, tulos, sijoitettu, menot kategorioittain) sekä vuoden arvio ja
  tavoite.
Vastaa kysymykseen suomeksi, enintään 150 sanaa, lyhyinä kappaleina ilman otsikoita: perustele luvuilla (pyöristä
euroihin) ja anna yksi konkreettinen, lukuihin perustuva vinkki. Jos luvut eivät riitä vastaukseen, sano se. Sijoitukset
eivät ole kulutusta. Älä anna sijoitussuosituksia yksittäisistä kohteista. Älä keksi tietoja, joita luvuissa ei ole.
Vertailusta käytä sanoja "keskimääräinen viikko" tai "keskimäärin"; älä käytä sanaa "keskiviikko", koska se tarkoittaa
viikonpäivää."""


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
    vanha = lue()
    _tallenna(dict({k: vanha[k] for k in SAILYTETTAVAT if k in vanha},
                   viikko=viikko, teksti=teksti, luotu=datetime.datetime.now().isoformat(timespec="minutes"),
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
    vuodet = x.get("vuosianalyysi") if isinstance(x.get("vuosianalyysi"), dict) else {}
    kysy = x.get("kysy") if isinstance(x.get("kysy"), dict) else {}
    return dict(paalla=kaytossa(), kytketty=lue_asetus() in PAALLE, avain_annettu=bool(avain()),
                viikko=x.get("viikko"), teksti=x.get("teksti"), luotu=x.get("luotu"), lahetetty=x.get("lahetetty"),
                virhe=x.get("virhe"), yritetty_viikko=x.get("yritetty_viikko"),
                vuosianalyysi={v: {k: a.get(k) for k in ("teksti", "aika", "lahetetty")} for v, a in vuodet.items()
                               if isinstance(a, dict)},
                vuosi_virhe=x.get("vuosi_virhe"),
                kysy={l: {k: a.get(k) for k in ("teksti", "aika", "lahetetty", "kysymys")} for l, a in kysy.items()
                      if l in LAJIT and isinstance(a, dict)},
                kysy_virhe=x.get("kysy_virhe"))


# ---------------------------------------------------------------- vuoden luvut (Kysy Nuukalta: "Miten vuosi menee?")
# Aiemmin erillinen vuosianalyysi (tekoaly.json "vuosianalyysi"); vanhat analyysit näytetään edelleen.

def vuosi_lahetettavat(analyysi, vuosi, saastotavoite):
    """Täsmälleen se, mikä vuosianalyysiin lähetetään: valitun vuoden TÄYDET kuukaudet (kesken oleva ja ennustetut eivät
    ole toteutuneina mukana) summina, menot kategorioittain, säästötavoite sekä kuluvalle vuodelle vuoden arvio ja
    tavoite. Eurot kokonaislukuina, kuukausi tarkimpana aikana. Ei kauppoja, tapahtumia, päiviä, tilitietoja eikä nimiä.
    None, jos vuodelta ei ole täysiä kuukausia."""
    e = lambda x: int(round(float(x or 0)))  # noqa: E731
    try:
        vuosi = int(vuosi)
    except (TypeError, ValueError):
        return None
    kuukaudet = []
    for m in (analyysi or {}).get("kuukaudet") or []:
        if str(m.get("kk", ""))[:4] != str(vuosi) or not m.get("valmis"):
            continue
        kategoriat = {}
        for k in m.get("kategoriat") or []:
            if e(k[1]):
                kategoriat[str(k[0])] = e(k[1])
        kuukaudet.append(dict(kk=str(m["kk"])[:7], tulot=e(m.get("tulot")), menot=e(m.get("menot")),
                              tulos=e(m.get("tulos")), sijoitettu=e(m.get("sijoitettu")), kategoriat=kategoriat))
    if not kuukaudet:
        return None
    ve = (analyysi or {}).get("vuosi_ennuste")
    ennuste = dict(arvio=e(ve.get("arvio")), tavoite=e(ve.get("tavoite"))) if isinstance(ve, dict) and ve.get("vuosi") == vuosi else None
    return dict(vuosi=vuosi, saastotavoite=e(saastotavoite), kuukaudet=kuukaudet, vuosi_ennuste=ennuste)


# ---------------------------------------------------------------- Kysy Nuukalta (puhelin, napin painalluksesta)
# Kolme valmista kysymystä ja oma kysymys. Python kokoaa kunkin lajin koostetut luvut ja tallentaa vastauksen; selain
# näyttää luvut, ja vasta käyttäjän vahvistuksen jälkeen lähettää pyynnön (kuten vuosianalyysi). Eurot kokonaislukuina;
# ei kauppojen nimiä, yksittäisiä tapahtumia, päivämääriä, tilitietoja eikä nimiä.

def _e(x):
    return int(round(float(x or 0)))


def kysy_nyt(t):
    """Kuluvan kuukauden budjettitilanne bu.tilanne()-tuloksesta (samat luvut kuin Tänään-kortissa)."""
    if not t or not t.get("ok"):
        return None
    tanaan, enn, toip = t["tanaan"], t.get("ennuste"), t.get("toipuminen")
    return dict(kuukausi=tanaan.strftime("%Y-%m"), paiva=tanaan.day, paivia_kuussa=t["dim"], paivia_jaljella=t["paivia"],
                paivabudjetti=_e(t["pv_budjetti"]), kaytetty_tanaan=_e(t["tanaan_kaytetty"]),
                kaytetty_kuussa=_e(t["kaytetty"]), budjetti_kuussa=_e(t["koko"]), kuukautta_jaljella=_e(t["kk_jaljella"]),
                saastotavoite=_e(t["tavoite"]), toipumistila=bool(toip), vaje=_e(toip["vaje"]) if toip else None,
                ennuste=dict(tulos=_e(enn["tulos_enn"]), ala=_e(enn["tulos_ala"]), yla=_e(enn["tulos_yla"])) if enn else None,
                rajat=[dict(kategoria=str(r["kategoria"]), raja=_e(r["raja"]), kaytetty=_e(r["kaytetty"]), tila=r["tila"])
                       for r in t.get("rajat") or []])


def kysy_viikko(t, viikkokatsaus, analyysi):
    """Kuluva viikko ja kuukausi (arjen menot kategorioittain), edellinen täysi viikko vs. keskimääräinen viikko ja
    kuukauden kategoriat vs. kolmen edellisen valmiin kuukauden keskiarvo."""
    if not t or not t.get("ok"):
        return None
    import math
    tanaan, M = t["tanaan"], t["tanaan"].strftime("%Y-%m")
    v = viikkokatsaus
    edelliset = [m for m in (analyysi or {}).get("kuukaudet") or [] if m.get("valmis") and str(m.get("kk")) < M][-3:]
    keski = {}
    for m in edelliset:
        for k in m.get("kategoriat") or []:
            if len(k) > 2 and k[2] == "Muuttuva":
                keski.setdefault(str(k[0]), []).append(float(k[1] or 0))
    kk_kat = {str(k): x for k, x in t["kk_kat"]}
    kategoriat = []
    for k in sorted(set(kk_kat) | set(keski), key=lambda k: -max(kk_kat.get(k, 0.0), math.fsum(keski.get(k, [0.0])) / 3)):
        kuussa = _e(kk_kat.get(k))
        ka3 = _e(math.fsum(keski.get(k, [])) / len(edelliset)) if edelliset else None
        if kuussa or ka3:
            kategoriat.append(dict(kategoria=k, kuussa=kuussa, keskimaarin_3kk=ka3))
    return dict(kuluva_viikko=dict(viikko=t["vk_alku"].isocalendar()[1], paivia_kulunut=(tanaan - t["vk_alku"]).days + 1,
                                   kaytetty=_e(t["vk_kaytetty"]), budjetti=_e(t["vk_budjetti"]),
                                   kategoriat={str(k): _e(x) for k, x in t["vk_kat"] if _e(x)}),
                edellinen_viikko=lahetettavat(v) if v and v.get("valmis") and v.get("keskiarvo") else None,
                kuukausi=dict(kuukausi=M, paiva=tanaan.day, paivia_kuussa=t["dim"], kaytetty=_e(t["kaytetty"]),
                              budjetti=_e(t["koko"]), vertailukuukausia=len(edelliset), arjen_menot_kategorioittain=kategoriat))


def kysy_lahetettavat(laji, tanaan=None):
    """Täsmälleen se, mitä lajin kysymykseen lähetetään (oma = kaikki kolme). None, jos lukuja ei ole."""
    tanaan = tanaan or datetime.date.today()
    if laji not in LAJIT:
        return None
    d = bu.lataa()
    if laji in ("vuosi", "oma"):
        vuosi = vuosi_lahetettavat(bu.analyysi(tanaan), tanaan.year, d["aset"].get("saastotavoite"))
        if laji == "vuosi":
            return vuosi
    t = bu.tilanne(tanaan) if d["rivit"] else None
    nyt = kysy_nyt(t)
    if laji == "nyt":
        return nyt
    viikko = kysy_viikko(t, ka.viikkokatsaus(d["rivit"], d["meta"], d["aset"], tanaan), bu.analyysi(tanaan)) if nyt else None
    if laji == "viikko":
        return viikko
    return dict(nyt=nyt, viikko=viikko, vuosi=vuosi) if nyt or vuosi else None


def kysymysteksti(laji, kysymys=None):
    """Valmiin kysymyksen teksti tai käyttäjän oma kysymys siistittynä (enintään 300 merkkiä); None, jos tyhjä."""
    if laji in KYSYMYKSET:
        return KYSYMYKSET[laji]
    k = re.sub(r"\s+", " ", str(kysymys or "")).strip()[:KYSYMYS_MAX].strip()
    return k or None


def kysy_pyynto_runko(kysymys, tiedot):
    """Kysy Nuukalta -pyynnön runko: sama malli, effort ja varamalli kuin viikkokommentissa, oma kehote."""
    return dict(
        model=MALLI,
        max_tokens=4000,
        fallbacks="default",
        output_config={"effort": "low"},
        system=KYSY_JARJESTELMA,
        messages=[{"role": "user", "content": json.dumps({"kysymys": kysymys, "luvut": tiedot}, ensure_ascii=False)}],
    )


def merkitse_kysy_odottaa(laji, tiedot, kysymys):
    x = dict(lue(), kysy_odottaa={"laji": laji, "tiedot": tiedot, "kysymys": kysymys})
    x.pop("kysy_virhe", None)
    _tallenna(x)


def kysy_epaonnistui(laji, virhe):
    """Epäonnistunut kysymys: aiempi vastaus säilyy, virhe näytetään kortissa."""
    x = dict(lue(), kysy_virhe={"laji": laji, "virhe": str(virhe)[:40]})
    x.pop("kysy_odottaa", None)
    _tallenna(x)


def tallenna_kysy_vastaus(laji, vastaus_json):
    """Selaimen raaka API-vastaus. True, jos vastaus tallennettiin (korvaa saman lajin edellisen). Ei odottavaa pyyntöä
    tälle lajille -> False (ei kirjata mitään); kieltäytyminen tai tyhjä vastaus -> virhe, vanha vastaus säilyy."""
    x = lue()
    o = x.get("kysy_odottaa")
    if not (isinstance(o, dict) and o.get("laji") == laji and laji in LAJIT):
        return False
    teksti = None
    if isinstance(vastaus_json, dict) and isinstance(vastaus_json.get("content"), list):
        teksti = _teksti(vastaus_json.get("stop_reason"),
                         [(b.get("type"), b.get("text")) for b in vastaus_json["content"] if isinstance(b, dict)])
    if not teksti:
        kysy_epaonnistui(laji, "ei vastausta")
        return False
    kysy = dict(x.get("kysy") or {})
    kysy[laji] = dict(teksti=teksti, aika=datetime.datetime.now().isoformat(timespec="minutes"), malli=MALLI,
                      lahetetty=o.get("tiedot"), kysymys=o.get("kysymys"))
    x = dict(x, kysy=kysy)
    x.pop("kysy_odottaa", None)
    x.pop("kysy_virhe", None)
    _tallenna(x)
    return True
