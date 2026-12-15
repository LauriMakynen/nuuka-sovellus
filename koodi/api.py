"""Kotikoneen (Flask) ja puhelimen (Pyodide) yhteinen rajapinta.

Jokainen funktio ottaa ja palauttaa JSON-kelpoista dataa, joten Flask kutsuu niitä suoraan ja puhelimen
Web Worker samoin. Ei Flaskia, ei verkkoa.
"""
import datetime
import hashlib
import hmac
import os
import re
import secrets
import shutil
import tempfile

import budjetti as bu
import kuluanalyysi as ka

PIN_PUHELIN = "pin_paikallinen.txt"


def _pin_polku():
    return os.path.join(bu.DATA, PIN_PUHELIN)


# ---------------------------------------------------------------- synkronointi ja tila

def synkronoi(data):
    """Pikakirjaukset, saldo, harkintalista ja asetukset yhdellä kertaa; palauttaa uuden tilannekuvan."""
    data = data or {}
    lisaa, poista = data.get("lisaa", []), data.get("poista", [])
    lisatty, poistettu = bu.synkronoi(lisaa[:500] if isinstance(lisaa, list) else [],
                                      poista[:500] if isinstance(poista, list) else [])
    sal = data.get("saldo")
    if isinstance(sal, dict):
        try:
            v, d = float(sal["summa"]), datetime.date.fromisoformat(str(sal["pvm"]))
            if -1e6 < v < 1e7:
                bu.tallenna_saldo(v, d)
        except (KeyError, ValueError, TypeError):
            pass
    harkinta = bu.synkronoi_harkinta(data.get("harkinta", [])[:200]) if isinstance(data.get("harkinta"), list) else []
    import asetusmuokkaus
    asetukset = asetusmuokkaus.kasittele(data.get("asetukset", [])[:200]) if isinstance(data.get("asetukset"), list) else []
    return dict(lisatty=lisatty, poistettu=poistettu, harkinta=harkinta, asetukset=asetukset, tila=bu.tilannekuva())


def tila(tanaan=None):
    return bu.tilannekuva(tanaan)


def analyysi(tanaan=None):
    """Analyysi-välilehden tiedot tiliotteesta (bu.analyysi); ei tiliotteita -> ok False."""
    a = bu.analyysi(tanaan)
    if a is None:
        return {"ok": False, "virhe": "Tiliotteita ei ole vielä tuotu."}
    return dict(a, ok=True, siirtokategoriat=siirtokategoriat(bu.lataa()["meta"]))


# ---------------------------------------------------------------- tiliotteen tuonti ja luokittelu

def tuo_tiliote(nimi, sisalto, tanaan=None):
    """Tallentaa ladatun tiedoston tiliotteeksi, jos se on pankin CSV, ja laskee tiedot uudelleen."""
    perus = os.path.basename(str(nimi or "").replace("\\", "/")) or "tiliote.csv"
    if not perus.lower().endswith(".csv"):
        perus += ".csv"
    kansio = tempfile.mkdtemp(prefix="nuuka-tuonti-")
    try:
        with open(os.path.join(kansio, perus), "wb") as f:
            f.write(sisalto)
        tulokset = ka.tuo_tiliotteet(kansio, ika=36500)
    finally:
        shutil.rmtree(kansio, ignore_errors=True)
    if not tulokset:
        if bytes(sisalto[:4]) == b"PK\x03\x04":           # zip eli .xlsx: Excel-tiliote
            return {"ok": False, "virhe": "Excel-tiliotteita ei voi lukea tässä laitteessa. Tallenna tiliote CSV-muodossa."}
        return {"ok": False, "virhe": "Tiedosto ei ole pankin tiliote (CSV)."}
    t = ka.paivita_tiedot(tanaan)
    return {"ok": True, "tulos": "; ".join(x[1] for x in tulokset), "rivit": t["rivit"],
            "tuntemattomat": t["tuntemattomat"], "tila": bu.tilannekuva(tanaan)}


def tuo_siirto(sisalto, tanaan=None):
    """Vanhan Nuukan siirtotiedosto (zip) tämän laitteen tietoihin, ks. siirto.pura_siirto."""
    import siirto
    return siirto.pura_siirto(sisalto, tanaan)


def varmuuskopio(tanaan=None):
    """Varmuuskopio (siirtotiedoston muotoinen zip) tämän laitteen tiedoista base64-muodossa, ks.
    siirto.tee_varmuuskopio."""
    import base64
    import siirto
    tulos = siirto.tee_varmuuskopio(tanaan)
    if not tulos["ok"]:
        return tulos
    return {"ok": True, "nimi": tulos["nimi"], "sisalto_b64": base64.b64encode(tulos["sisalto"]).decode("ascii"),
            "tiliotteita": tulos["tiliotteita"], "kirjauksia": tulos["kirjauksia"],
            "ohitetut": tulos["ohitetut"]}


def varmuuskopio_tehty(tanaan=None):
    """Kirjaa varmuuskopion tehdyksi (kutsutaan vasta, kun tallennus jakovalikolla tai latauksena onnistui)."""
    import siirto
    return {"ok": True, "pvm": siirto.merkitse_varmuuskopio(tanaan)}


# ---------------------------------------------------------------- Clauden viikkokommentti puhelimesta
# Python päättää, tarvitaanko kommentti, ja rakentaa pyynnön (tekoaly.py); selain lähettää sen ja antaa vastauksen
# takaisin. Avain annetaan selaimelle vain pyynnön lähettämistä varten, ei koskaan tilannekuvassa.

def tekoaly_pyynto(tanaan=None):
    import tekoaly
    d = bu.lataa()
    t = tekoaly.tarvitaan(d["rivit"], d["meta"], d["aset"], tanaan) if d and d["rivit"] else None
    if not t:
        return {"tarvitaan": False}
    tekoaly.merkitse_lahetettavaksi(t["viikko"], t["tiedot"])
    return {"tarvitaan": True, "viikko": t["viikko"], "runko": t["runko"], "avain": tekoaly.avain()}


def tekoaly_vastaus(viikko, vastaus, tanaan=None):
    """Claude-vastaus selaimelta. "Lähetetyiksi" tallennetaan ne luvut, jotka Python antoi pyyntöön (tekoaly_pyynto),
    joten kommentin yhteydessä näkyy aina täsmälleen se, mitä lähetettiin, eikä mitään, mitä selain olisi lisännyt."""
    import tekoaly
    d = bu.lataa()
    v = tekoaly._valmis_viikko(d["rivit"], d["meta"], d["aset"], tanaan) if d and d["rivit"] else None
    tiedot = tekoaly.odottavat_tiedot(viikko)
    if not v or v["alku"] != viikko or tiedot is None:
        return {"ok": False, "virhe": "Viikko on vaihtunut; kommentti pyydetään uudelleen."}
    if not tekoaly.tallenna_vastaus(viikko, tiedot, vastaus):
        return {"ok": False, "virhe": "Claude ei antanut kommenttia.", "tila": bu.tilannekuva(tanaan)}
    return {"ok": True, "tila": bu.tilannekuva(tanaan)}


def tekoaly_virhe(viikko, virhe):
    import tekoaly
    tekoaly.merkitse_epaonnistui(str(viikko or "")[:10], str(virhe or "virhe"))
    return {"ok": True}


def tekoaly_asetus(paalla, avain=None, tanaan=None):
    import tekoaly
    try:
        tekoaly.aseta(bool(paalla), avain if isinstance(avain, str) else None)
    except ValueError as e:
        return {"ok": False, "virhe": str(e)}
    return {"ok": True, "tila": bu.tilannekuva(tanaan)}


# ---------------------------------------------------------------- Kysy Nuukalta (vain puhelimen oma tila)
# Napin painalluksesta: pyynto antaa lähetettävät luvut, rungon ja avaimen; selain näyttää luvut ja lähettää vasta
# käyttäjän vahvistettua. Tallennetut vastaukset näkyvät tilannekuvassa (tila()["tekoaly"]["kysy"]). Vuoden kysymys
# korvasi erillisen vuosianalyysin; vanhat vuosianalyysit näkyvät edelleen (tila()["tekoaly"]["vuosianalyysi"]).

def tekoaly_kysy_pyynto(laji, kysymys=None, tanaan=None):
    import tekoaly
    if laji not in tekoaly.LAJIT:
        return {"ok": False, "virhe": "Tuntematon kysymys."}
    avain = tekoaly.avain()
    if not avain:
        return {"ok": False, "virhe": "Anna ensin API-avain asetuksissa."}
    teksti = tekoaly.kysymysteksti(laji, kysymys)
    if not teksti:
        return {"ok": False, "virhe": "Kirjoita kysymys."}
    tiedot = tekoaly.kysy_lahetettavat(laji, tanaan)
    if not tiedot:
        return {"ok": False, "virhe": "Vuodelta ei ole vielä yhtään täyttä kuukautta tiliotteella." if laji == "vuosi"
                else "Lukuja ei vielä ole: tuo ensin tiliote."}
    tekoaly.merkitse_kysy_odottaa(laji, tiedot, teksti)
    return {"ok": True, "laji": laji, "kysymys": teksti, "tiedot": tiedot,
            "runko": tekoaly.kysy_pyynto_runko(teksti, tiedot), "avain": avain}


def tekoaly_kysy_vastaus(laji, vastaus, tanaan=None):
    import tekoaly
    o = tekoaly.lue().get("kysy_odottaa")
    if laji not in tekoaly.LAJIT or not (isinstance(o, dict) and o.get("laji") == laji):
        return {"ok": False, "virhe": "Pyyntöä ei löytynyt; kysy uudelleen."}
    if not tekoaly.tallenna_kysy_vastaus(laji, vastaus):
        return {"ok": False, "virhe": "Claude ei antanut vastausta.", "tila": bu.tilannekuva(tanaan)}
    return {"ok": True, "tila": bu.tilannekuva(tanaan)}


def tekoaly_kysy_virhe(laji, virhe, tanaan=None):
    import tekoaly
    if laji not in tekoaly.LAJIT:
        return {"ok": False, "virhe": "Tuntematon kysymys."}
    tekoaly.kysy_epaonnistui(laji, str(virhe or "virhe"))
    return {"ok": True, "tila": bu.tilannekuva(tanaan)}


def luokittelu():
    d = bu.lataa()
    return {"tuntemattomat": ka.tuntemattomat(d["rivit"]), "kategoriat": ka.menokategoriat(d["meta"]),
            "uudet_tyypit": [u[0] for u in ka.UUDET_MENOT]}


def luokittele(nimi, kategoria, hakusana=None, uusi_tyyppi=None, tanaan=None):
    """Tallentaa tuntemattomalle saajalle hakusanan kategoriaan. Uusi kategoria vain `uusi_tyyppi`llä."""
    try:
        if uusi_tyyppi is None:
            _, meta = ka.lue_kategoriat()
            if kategoria not in ka.menokategoriat(meta):
                return {"ok": False, "virhe": f"Tuntematon kategoria: {kategoria}"}
        elif isinstance(uusi_tyyppi, bool) or not isinstance(uusi_tyyppi, int) or not 1 <= uusi_tyyppi <= len(ka.UUDET_MENOT):
            return {"ok": False, "virhe": "Tuntematon kategoriatyyppi"}
        else:
            uusi = str(kategoria or "").replace(";", "").replace(",", " ").strip().lower()   # kuten tallenna_luokitus
            olemassa = [k for k in ka.lue_kategoriat()[1] if k.lower() == uusi]
            if olemassa:
                return {"ok": False, "virhe": f"Kategoria {olemassa[0]} on jo olemassa – valitse se listasta."}
        hs = ka.tallenna_luokitus(nimi, kategoria, hakusana, uusi_tyyppi)
    except ValueError as e:
        return {"ok": False, "virhe": str(e)}
    ka.paivita_tiedot(tanaan)
    return {"ok": True, "hakusana": hs, "tila": bu.tilannekuva(tanaan)}


# ---------------------------------------------------------------- ostoksen siirto toiseen kategoriaan (Analyysi → Tapahtumat)

SIIRTO_EI = (ka.KATEINEN, ka.LUOTTOKORTTI)   # nosto ja luottokortin lasku: oma käsittely (lompakko, luottotili)
HAKUSANA_MAX = 40


def siirtokategoriat(meta):
    """Kategoriat, joihin ostoksen voi siirtää (kuten luokittelussa, ilman käteistä ja luottokorttia)."""
    return [k for k in ka.menokategoriat(meta) if k not in SIIRTO_EI]


def _siirrettavat(rivit, nimi):
    return [r for r in rivit if r["amt"] < 0 and r["payee"] == nimi and r["type"] == "Meno" and r["cat"] not in SIIRTO_EI]


def siirra_kategoriaan(nimi, kategoria, kaikki, pvm=None, summa=None, hakusana=None, tanaan=None):
    """Siirtää tiliotteen menon toiseen kategoriaan. nimi = saajan nimi tiliotteella (analyysin tapahtumarivin 7. kenttä).
    kaikki=True: kaupan hakusana (oletus ka.ehdota_hakusana(nimi)) kategoriaan ennen kaikkia muita menoon osuvia
    sääntöjä (ensimmäinen osuma ratkaisee), joten myös tulevat ostot menevät sinne. kaikki=False: vain rivi, jonka
    maksupäivä on pvm ja summa summa, poikkeukset.csv:hen (kuukausi + nimi + summa ±0,005).
    Palauttaa {ok, siirretty (rivejä nyt kategoriassa säännön tai poikkeuksen ansiosta), kategoria, hakusana, tila}."""
    nimi = str(nimi or "").strip()
    kategoria = str(kategoria or "").strip()
    d = bu.lataa()
    if not nimi or not d["rivit"]:
        return {"ok": False, "virhe": "Kauppa puuttuu."}
    if kategoria not in siirtokategoriat(d["meta"]):
        return {"ok": False, "virhe": f"Tuntematon kategoria: {kategoria}"}
    ehdokkaat = _siirrettavat(d["rivit"], nimi)
    if not ehdokkaat:
        return {"ok": False, "virhe": "Kauppaa ei löytynyt tiliotteen menoista."}
    tyyppi = d["meta"][kategoria]["tyyppi"]
    hs = None
    if kaikki:
        hs = str(hakusana or "").strip().upper() or ka.ehdota_hakusana(nimi)
        if ";" in hs or "," in hs:
            return {"ok": False, "virhe": "Hakusanassa ei voi olla puolipistettä eikä pilkkua."}
        if not 2 <= len(hs) <= HAKUSANA_MAX:
            return {"ok": False, "virhe": f"Hakusanan pituus on 2–{HAKUSANA_MAX} merkkiä."}
        if hs not in " | ".join([nimi, ehdokkaat[0]["lji"]]).upper():
            return {"ok": False, "virhe": "Hakusana ei osu tämän kaupan nimeen."}
        ka.lisaa_kategoriatiedostoon(kategoria, hs, tyyppi=tyyppi, ensin=True)
    else:
        try:
            p, s = datetime.date.fromisoformat(str(pvm)), float(summa)
        except (TypeError, ValueError):
            return {"ok": False, "virhe": "Ostoksen päivä tai summa puuttuu."}
        rivi = next((r for r in ehdokkaat if r["date"] == p and abs(r["amt"] - s) < 0.005), None)
        if rivi is None:
            return {"ok": False, "virhe": "Ostosta ei löytynyt tiliotteelta."}
        ka.lisaa_poikkeukset([rivi], kategoria, tyyppi, "siirretty")
    ka.paivita_tiedot(tanaan)
    uudet = bu.lataa()["rivit"]
    if kaikki:
        siirretty = sum(1 for r in uudet if r["amt"] < 0 and r["cat"] == kategoria
                        and hs in " | ".join([r["payee"], r["lji"]]).upper())
    else:
        siirretty = 1
    return {"ok": True, "siirretty": siirretty, "kategoria": kategoria, "hakusana": hs, "tila": bu.tilannekuva(tanaan)}


# ---------------------------------------------------------------- puhelimen PIN

def pin_asetettu():
    return os.path.exists(_pin_polku())


_X36 = bytes(x ^ 0x36 for x in range(256))
_X5C = bytes(x ^ 0x5C for x in range(256))


def _pbkdf2_sha256(salasana, suola, kierrokset):
    """PBKDF2-HMAC-SHA256 (RFC 8018), 32 tavua. Pyodiden hashlibissa ei ole OpenSSL:ää eikä pbkdf2_hmac:ia."""
    if len(salasana) > 64:
        salasana = hashlib.sha256(salasana).digest()
    avain = salasana.ljust(64, b"\0")
    sisa, ulko = hashlib.sha256(avain.translate(_X36)), hashlib.sha256(avain.translate(_X5C))

    def prf(viesti):
        s = sisa.copy()
        s.update(viesti)
        u = ulko.copy()
        u.update(s.digest())
        return u.digest()

    u = prf(suola + b"\x00\x00\x00\x01")
    tulos = int.from_bytes(u, "big")
    for _ in range(kierrokset - 1):
        u = prf(u)
        tulos ^= int.from_bytes(u, "big")
    return tulos.to_bytes(32, "big")


def _tiiviste(pin, suola):
    pbkdf2 = getattr(hashlib, "pbkdf2_hmac", None)
    if pbkdf2 is None:
        return _pbkdf2_sha256(pin.encode("utf-8"), suola, 200_000)
    return pbkdf2("sha256", pin.encode("utf-8"), suola, 200_000)


def aseta_pin(pin):
    if not isinstance(pin, str) or not re.fullmatch(r"\d{4,}", pin):
        return {"ok": False, "virhe": "PIN-koodissa pitää olla vähintään 4 numeroa."}
    suola = secrets.token_bytes(16)
    rivi = f"{suola.hex()};{_tiiviste(pin, suola).hex()}"   # ennen avaamista: virhe ei saa jättää tyhjää PIN-tiedostoa
    with open(_pin_polku(), "w") as f:
        f.write(rivi)
    return {"ok": True}


def nollaa_pin(vahvistus):
    """Unohtunut PIN (puhelin ilman kotikonetta): poistaa vain PIN-tiedoston, jotta käyttäjä voi valita uuden.
    Tiedot säilyvät. PIN on sovelluslukko, ei salaus, joten nollaus ei paljasta mitään, mitä ei jo näkisi."""
    if not isinstance(vahvistus, str) or vahvistus.strip().upper() != "NOLLAA":
        return {"ok": False, "virhe": "Kirjoita NOLLAA vahvistukseksi."}
    try:
        os.remove(_pin_polku())
    except FileNotFoundError:
        pass
    return {"ok": True}


def tarkista_pin(pin):
    try:
        with open(_pin_polku()) as f:
            suola, tiiviste = f.read().strip().split(";")
        return hmac.compare_digest(_tiiviste(str(pin), bytes.fromhex(suola)), bytes.fromhex(tiiviste))
    except (OSError, ValueError):
        return False
