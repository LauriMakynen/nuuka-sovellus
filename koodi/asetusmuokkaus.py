"""
Asetusten muokkaus puhelimesta: puhelin lähettää muutokset synkronoinnissa (/api/synkronoi, kenttä `asetukset`),
ja tämä moduuli kirjoittaa ne kotikoneen csv-tiedostoihin.

- Tiedostot päivitetään rivi kerrallaan: kommentit, muut rivit ja sarakkeet (esim. huomio) säilyvät, joten
  tiedostoja voi edelleen muokata myös käsin.
- Uusin muutos voittaa: jokaisen asetuksen viimeisin muutosaika tallentuu data/asetusmuutokset.json-tiedostoon.
  Jos tiedostoa on muokattu käsin puhelimen muutoksen jälkeen, käsin tehty muutos jää voimaan.
- Vain alla luetellut tiedostot ja asetukset ovat muokattavissa, ja arvot tarkistetaan.
"""
import datetime
import json
import os

import budjetti as bu

ka = bu.ka
MUUTOKSET = os.path.join(bu.DATA, "asetusmuutokset.json")

# muokattavat asetukset.csv:n arvot: (pienin, suurin, saako olla tyhjä)
ASETUKSET = {
    "saastotavoite": (0, 100000, False),
    "varaus": (0, 100000, False),
    "tulot_kuussa": (0, 100000, True),
    "tunnit_kuussa": (0, 400, True),
    "sijoitustuotto": (-20, 30, False),
    "sijoitusten_arvo": (0, 100000000, True),
    "opintolaina": (0, 100000000, True),
    "opintolainan_korko": (0, 30, True),
}
TEKSTIASETUKSET = {"luottokortin_lasku": 40}   # tekstiasetukset: enimmäispituus; tyhjä = pois päältä
LUOTTO_SANAT = ("LUOTTO", "VISA", "CREDIT", "MASTERCARD", "AMERICAN EXPRESS")   # laskun maksun ehdotukset
TIEDOSTOT = {   # tyyppi: (tiedosto, sarakkeet; ensimmäinen sarake on avain)
    "asetus": ("asetukset.csv", ["asetus", "arvo"]),
    "raja": ("rajat.csv", ["kategoria", "raja", "huomio"]),
    "tavoite": ("tavoitteet.csv", ["nimi", "tyyppi", "summa", "takaraja", "palvelu", "alku", "rahoitus", "huomio"]),
    "vuosimeno": ("vuosimenot.csv", ["nimi", "summa", "kuukausi", "huomio"]),
    "tilaus": ("tilaukset.csv", ["palvelu", "tila", "peruttu_pvm", "huomio"]),
}


# ---------------------------------------------------------------- csv-tiedoston päivitys

def _siisti(x, pituus=60):
    return str(x if x is not None else "").replace(";", ",").replace("\r", " ").replace("\n", " ").strip()[:pituus]


def _luku(x):
    """Luku csv:hen: 200 eikä 200.0, enintään kaksi desimaalia."""
    return f"{round(float(x), 2):.2f}".rstrip("0").rstrip(".")


def paivita_csv(polku, sarakkeet, avain, kentat):
    """Asettaa avaimen rivin kentät (dict) tai poistaa rivin (kentat=None). Muut rivit, kommentit ja
    sarakkeet, joita ei anneta, säilyvät. Luo tiedoston otsikkoriveineen, jos sitä ei ole. Palauttaa True, jos muuttui."""
    bom, rivinvaihto, rivit = "", "\n", []
    if os.path.exists(polku):
        with open(polku, "rb") as f:
            raaka = f.read()
        if raaka.startswith(b"\xef\xbb\xbf"):
            bom, raaka = "﻿", raaka[3:]
        teksti = raaka.decode("utf-8")
        rivinvaihto = "\r\n" if "\r\n" in teksti else "\n"
        rivit = teksti.splitlines()
    if not rivit:
        if kentat is None:
            return False
        rivit = [";".join(sarakkeet)]
    otsikko_i = next((i for i, r in enumerate(rivit) if r.strip() and not r.lstrip().startswith("#")), None)
    otsikko = [s.strip() for s in rivit[otsikko_i].split(";")] if otsikko_i is not None else sarakkeet
    if otsikko_i is None:
        rivit.append(";".join(sarakkeet))
        otsikko_i = len(rivit) - 1
    uudet, loytyi = [], False
    for i, r in enumerate(rivit):
        if i <= otsikko_i or not r.strip() or r.lstrip().startswith("#"):
            uudet.append(r)
            continue
        osat = r.split(";")
        if osat[0].strip().lower() != avain.lower():
            uudet.append(r)
            continue
        if loytyi or kentat is None:
            loytyi = True
            continue                                   # poisto tai saman avaimen ylimääräinen rivi
        loytyi = True
        vanhat = {s: (osat[j].strip() if j < len(osat) else "") for j, s in enumerate(otsikko)}
        vanhat.update({k: v for k, v in kentat.items() if k in otsikko})
        uudet.append(";".join(vanhat.get(s, "") for s in otsikko))
    if not loytyi and kentat is not None:
        uusi = {otsikko[0]: avain, **kentat}
        uudet.append(";".join(uusi.get(s, "") for s in otsikko))
    if uudet == rivit:
        return False
    tmp = polku + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        f.write(bom + rivinvaihto.join(uudet) + rivinvaihto)
    os.replace(tmp, polku)
    return True


# ---------------------------------------------------------------- muutosten tarkistus

def _pvm_kk(x):
    x = _siisti(x, 10)
    if not x:
        return ""
    datetime.date.fromisoformat(x + "-01" if len(x) == 7 else x)
    return x


def kentat(tyyppi, avain, arvo):
    """Puhelimen lähettämä arvo tarkistettuna tiedoston kentiksi, None = poisto. ValueError, jos virheellinen."""
    if tyyppi == "asetus" and avain in TEKSTIASETUKSET:
        return {"arvo": _siisti(arvo, TEKSTIASETUKSET[avain])}
    if tyyppi == "asetus":
        mn, mx, tyhja = ASETUKSET[avain]
        if arvo in (None, ""):
            if not tyhja:
                raise ValueError("pakollinen")
            return {"arvo": ""}
        v = float(arvo)
        if not mn <= v <= mx:
            raise ValueError("rajojen ulkopuolella")
        return {"arvo": _luku(v)}
    if arvo is None:
        return None
    if tyyppi == "raja":
        v = float(arvo["raja"] if isinstance(arvo, dict) else arvo)
        if not 0 < v < 100000:
            raise ValueError("raja")
        return {"raja": _luku(v)}
    if tyyppi == "tavoite":
        t = str(arvo.get("tyyppi") or "Kuukausi")
        if t not in ("Kuukausi", "Kertymä"):
            raise ValueError("tyyppi")
        summa = float(arvo["summa"])
        if not 0 < summa < 10000000:
            raise ValueError("summa")
        rahoitus = "Omat" if str(arvo.get("rahoitus") or "").lower().startswith("oma") else ""
        return {"tyyppi": t, "summa": _luku(summa), "takaraja": _pvm_kk(arvo.get("takaraja")),
                "palvelu": _siisti(arvo.get("palvelu")), "alku": _pvm_kk(arvo.get("alku"))[:7], "rahoitus": rahoitus,
                **({"huomio": _siisti(arvo["huomio"])} if "huomio" in arvo else {})}
    if tyyppi == "vuosimeno":
        summa, kk = float(arvo["summa"]), int(arvo["kuukausi"])
        if not 0 < summa < 1000000 or not 1 <= kk <= 12:
            raise ValueError("vuosimeno")
        return {"summa": _luku(summa), "kuukausi": str(kk)}
    if tyyppi == "tilaus":
        tila = str(arvo.get("tila") or "Peruttu")
        if tila not in ("Peruttu", "Aktiivinen"):
            raise ValueError("tila")
        return {"tila": tila, "peruttu_pvm": _pvm_kk(arvo.get("peruttu_pvm")) if tila == "Peruttu" else ""}
    raise ValueError("tyyppi")


# ---------------------------------------------------------------- muutosten käsittely

def _lue_muutokset():
    try:
        with open(MUUTOKSET, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _utc(aika):
    return datetime.datetime.fromtimestamp(aika, datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%f")[:-3] + "Z"


def kasittele(muutokset):
    """Puhelimen asetusmuutokset [{id, tyyppi, avain, arvo, muutettu}]. Palauttaa käsiteltyjen id:t
    (myös ne, jotka jätettiin pois, koska kotikoneella oli uudempi muutos tai arvo oli virheellinen)."""
    kirjanpito = _lue_muutokset()
    kasitelty = []
    for m in muutokset or []:
        if not isinstance(m, dict) or "id" not in m:
            continue
        kasitelty.append(str(m["id"])[:40])
        tyyppi, avain = m.get("tyyppi"), _siisti(m.get("avain"))
        muutettu = _siisti(m.get("muutettu"), 30)
        if tyyppi not in TIEDOSTOT or not avain or not muutettu or (tyyppi == "asetus" and avain not in ASETUKSET and avain not in TEKSTIASETUKSET):
            continue
        try:
            uudet = kentat(tyyppi, avain, m.get("arvo"))
        except (ValueError, TypeError, KeyError):
            continue
        tiedosto, sarakkeet = TIEDOSTOT[tyyppi]
        polku = os.path.join(ka.KANSIO, tiedosto)
        tunnus = f"{tyyppi}:{avain.lower()}"
        if muutettu <= kirjanpito.get(tunnus, ""):
            continue                                       # kotikoneella on jo uudempi muutos tästä
        # käsin tehty muokkaus puhelimen muutoksen jälkeen voittaa
        if os.path.exists(polku):
            mtime = os.path.getmtime(polku)
            oma = kirjanpito.get(f"_tiedosto:{tiedosto}", 0)
            if mtime > oma + 1 and _utc(mtime) > muutettu:
                continue
        paivita_csv(polku, sarakkeet, avain, uudet)
        kirjanpito[tunnus] = muutettu
        kirjanpito[f"_tiedosto:{tiedosto}"] = os.path.getmtime(polku) if os.path.exists(polku) else 0
    if muutokset:
        _tallenna_muutokset(kirjanpito)
    return kasitelty


def _tallenna_muutokset(kirjanpito):
    tmp = MUUTOKSET + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(kirjanpito, f, ensure_ascii=False, indent=0)
    os.replace(tmp, MUUTOKSET)


def aseta_suoraan(avain, arvo):
    """Kirjoittaa asetukset.csv:n rivin suoraan (esim. tekoaly, jota ei muokata asetusjonon kautta). Jos tiedostoa ei
    ole muokattu käsin oman edellisen kirjoituksen jälkeen, oma kirjoitusaika päivitetään, jotta tämä kirjoitus ei
    näytä käsin tehdyltä muokkaukselta ja ohita puhelimen odottavia asetusmuutoksia. Jos omaa kirjoitusta ei ole vielä
    kirjattu lainkaan (esim. uusi puhelin, jossa asetukset.csv on pohjasta), tämä kirjoitus kirjataan omaksi."""
    polku = os.path.join(ka.KANSIO, "asetukset.csv")
    kirjanpito = _lue_muutokset()
    tunnus = "_tiedosto:asetukset.csv"
    koskematon = (tunnus not in kirjanpito or not os.path.exists(polku)
                  or os.path.getmtime(polku) <= kirjanpito[tunnus] + 1)
    if paivita_csv(polku, TIEDOSTOT["asetus"][1], avain, {"arvo": arvo}) and koskematon:
        kirjanpito[tunnus] = os.path.getmtime(polku)
        _tallenna_muutokset(kirjanpito)


# ---------------------------------------------------------------- nykyiset asetukset puhelimelle

def _raaka(nimi):
    return ka.lue_asetus(nimi) if os.path.exists(os.path.join(ka.KANSIO, nimi)) else []


def luotto_ehdotukset(rivit, tanaan, paivia=180, n=5):
    """Luottokortin laskun maksun ehdotukset: menojen saajat, joiden teksti mainitsee luoton tai korttimerkin,
    yleisimmät ensin."""
    raja = tanaan - datetime.timedelta(days=paivia)
    lkm = {}
    for r in rivit:
        if r["amt"] >= 0 or r["date"] < raja:
            continue
        teksti = " | ".join([r["payer"], r["lji"], r["msg"], r["payee"]]).upper()
        if any(s in teksti for s in LUOTTO_SANAT):
            nimi = (r["payee"] or r["msg"]).strip()[:40]
            if nimi:
                lkm[nimi] = lkm.get(nimi, 0) + 1
    return [k for k, _ in sorted(lkm.items(), key=lambda kv: (-kv[1], kv[0]))][:n]


def asetustiedot(rivit, meta, aset, tilconf, tanaan):
    """Puhelimen Asetukset-näkymän tiedot: nykyiset arvot ja muokattavat listat."""
    kiinteat = set(aset["kiinteat"])
    raja_pvm = tanaan - datetime.timedelta(days=75)
    tilaukset = {}
    for r in sorted(rivit, key=lambda r: r["date"]):
        if r["type"] == "Meno" and r["cat"] == ka.TILAUSKATEGORIA and r["date"] >= raja_pvm:
            tilaukset[r["merch"]] = dict(nimi=r["merch"], kk=round(-r["amt"], 2), viimeisin=r["date"].isoformat())
    for nimi, c in tilconf.items():
        x = next((v for k, v in tilaukset.items() if k.lower() == nimi), None)
        if x:
            x["tila"] = c.get("tila", "")
            x["peruttu_pvm"] = c["pvm"].isoformat() if c.get("pvm") else ""
    return dict(
        arvot={**{k: aset.get(k) for k in ASETUKSET}, **{k: aset.get(k) or "" for k in TEKSTIASETUKSET}},
        luotto_ehdotukset=luotto_ehdotukset(rivit, tanaan),
        tuntipalkka=aset.get("tuntipalkka"), veroprosentti=aset.get("veroprosentti", 0.0),
        rajakategoriat=[k for k, m in meta.items() if m.get("tyyppi") == "Meno" and k not in kiinteat
                        and m.get("ryhma") != "Kertaluonteinen"],
        tavoitteet=[{k: r.get(k, "") for k in TIEDOSTOT["tavoite"][1]} for r in _raaka("tavoitteet.csv") if r.get("nimi")],
        vuosimenot=[{k: r.get(k, "") for k in TIEDOSTOT["vuosimeno"][1]} for r in _raaka("vuosimenot.csv") if r.get("nimi")],
        tilaukset=sorted(tilaukset.values(), key=lambda x: -x["kk"]))
