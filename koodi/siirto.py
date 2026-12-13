"""Siirtotiedosto: vanhan Nuukan (kotikone) tiedot kerralla uuteen, itsenäiseen puhelinsovellukseen.

Zip sisältää `nuuka-siirto.json`, `data/<asetustiedosto>`, `data/tiliotteet/<nimi>.csv` ja `sovellus/<tiedosto>`.
Mukaan otetaan vain sallittujen lista (ei PIN-koodeja, avaimia, varmenteita eikä lokeja).
Moduuli tuodaan myös puhelimessa (Pyodide), joten tasolla tuodaan vain standardikirjasto, ka ja bu.
"""
import csv
import datetime
import io
import json
import os
import re
import shutil
import tempfile
import zipfile

import budjetti as bu
import kuluanalyysi as ka

MUOTO = 1
MANIFESTI = "nuuka-siirto.json"

# Datakansion asetustiedostot (myös varmuuskopio käyttää näitä)
ASETUSTIEDOSTOT = ("kategoriat.csv", "poikkeukset.csv", "kauppiaat.csv", "tilaukset.csv", "asetukset.csv",
                   "tavoitteet.csv", "vuosimenot.csv", "rajat.csv", "jaksotukset.csv")
SIIRTO_DATA = ASETUSTIEDOSTOT + ("saldo.csv", "ennustehistoria.csv")
# Säästösovelluksen oma data (bu.DATA)
SIIRTO_SOVELLUS = ("pikakirjaukset.csv", "harkinta.csv", "asetusmuutokset.json", "tekoaly.json")

TILIOTE_PAATTEET = (".csv", ".xlsx", ".xlsm")
TILIOTTEET_ZIP = "data/tiliotteet/"
KANSIOT_ZIP = ("data/", "sovellus/", TILIOTTEET_ZIP)
SUURIN_KOKO = 50 * 1024 * 1024                                  # purettu koko yhteensä
LUKUPALA = 64 * 1024                                            # purku paloittain: muisti pysyy rajattuna
EI_SIIRTO = "Tiedosto ei ole Nuukan siirtotiedosto."
LIIAN_SUURI = "Siirtotiedosto on liian suuri."


def _summa_teksti(x):
    s = f"{x:.2f}"
    if round(x, 2) != x:
        s = repr(float(x))
    return s.replace(".", ",")


def _rivit_csvksi(rivit):
    ulos = io.StringIO()
    w = csv.writer(ulos, delimiter=";", lineterminator="\r\n")
    w.writerow(ka.KENTAT)
    for r in rivit:
        w.writerow([r["kirj"].strftime("%d.%m.%Y"), r["date"].strftime("%d.%m.%Y"), _summa_teksti(r["amt"]),
                    r["lji"], r["payer"], r["payee"], r["msg"]])
    return ulos.getvalue()


def xlsx_csv_tekstiksi(polku):
    """Excel-tiliote pankin CSV-muotoon (puolipiste, p.k.vvvv, desimaalipilkku). Lukee ka.lue_tiedosto:lla,
    joten tulos luetaan takaisin samoiksi riveiksi."""
    return _rivit_csvksi(ka.lue_tiedosto(polku))


def _vapaa_nimi(nimi, kaytetyt):
    perus, pääte = os.path.splitext(nimi)
    uusi, n = nimi, 1
    while uusi in kaytetyt:
        n += 1
        uusi = f"{perus}-{n}{pääte}"
    kaytetyt.add(uusi)
    return uusi


def tiliotenimi_kelpaa(nimi):
    """Puhelimen (pura_siirto) hyväksymä tiliotteen nimi. tee_siirto tekee vain tällaisia nimiä (siisti_tiliotenimi)."""
    return (bool(nimi) and nimi.lower().endswith(".csv") and len(nimi) > 4 and not nimi.startswith((".", "~$"))
            and not any(m in nimi for m in ("/", "\\", "..", "\0", ":")))


def siisti_tiliotenimi(nimi):
    """Tiliotteen nimi puhelimen hyväksymään muotoon: kielletyt merkit (/ \\ : ohjausmerkit), pisteiden jonot ja alun
    piste tai ~ korvataan viivalla, pääte on aina .csv. Esim. Finderin "Tiliote 10/2026" on levyllä "Tiliote 10:2026"."""
    perus = os.path.splitext(nimi)[0]
    perus = re.sub(r"[\x00-\x1f\x7f/\\:\ud800-\udfff]", "-", perus)
    perus = re.sub(r"\.{2,}", "-", perus).rstrip(".")
    perus = re.sub(r"^[.~]", "-", perus)
    return (perus or "tiliote") + ".csv"


def tiliotetiedostot(kansio):
    """Tiliotekansion tiedostot, jotka siirtoon otetaan (ei piilotiedostoja eikä Excelin ~$-lukkotiedostoja)."""
    if not os.path.isdir(kansio):
        return []
    return [n for n in sorted(os.listdir(kansio))
            if not n.startswith((".", "~$")) and n.lower().endswith(TILIOTE_PAATTEET)
            and os.path.isfile(os.path.join(kansio, n))]


def _rivimaara(polku):
    """Datarivien määrä (otsikkorivi ei lasketa, tyhjät rivit ohitetaan)."""
    with open(polku, encoding="utf-8-sig", newline="") as f:
        return max(0, sum(1 for r in csv.reader(f, delimiter=";") if r and any(x.strip() for x in r)) - 1)


def _kirjoita(z, kansio):
    asetuksia = tiliotteita = kirjauksia = 0
    ohitetut = []
    nimet = set()
    z.writestr(MANIFESTI, '{"muoto": %d, "luotu": "%s"}' % (
        MUOTO, datetime.datetime.now().replace(microsecond=0).isoformat()))
    lahteet = [(kansio, "data/", n) for n in SIIRTO_DATA] + [(bu.DATA, "sovellus/", n) for n in SIIRTO_SOVELLUS]
    for lahde, etuliite, nimi in lahteet:
        p = os.path.join(lahde, nimi)
        if not os.path.isfile(p):
            continue
        try:
            maara = _rivimaara(p) if nimi == "pikakirjaukset.csv" else 0
            z.write(p, etuliite + nimi)
        except Exception:                                        # yksi lukukelvoton tiedosto ei kaada siirtoa
            ohitetut.append(nimi)
            continue
        if etuliite == "data/":
            asetuksia += 1
        kirjauksia += maara
    tiliotekansio = os.path.join(kansio, "tiliotteet")
    for nimi in tiliotetiedostot(tiliotekansio):
        p = os.path.join(tiliotekansio, nimi)
        try:
            if nimi.lower().endswith(".csv"):
                ka.lue_tiedosto(p)                               # tarkistus: lukukelpoinen
                sisalto = None
            else:
                sisalto = xlsx_csv_tekstiksi(p)
        except Exception:                                        # yksi huono tiedosto ei kaada siirtoa
            ohitetut.append(nimi)
            continue
        ulosnimi = _vapaa_nimi(siisti_tiliotenimi(nimi), nimet)  # puhelin hylkäisi muuten koko siirron
        if sisalto is None:
            z.write(p, TILIOTTEET_ZIP + ulosnimi)
        else:
            z.writestr(TILIOTTEET_ZIP + ulosnimi, sisalto.encode("utf-8-sig"))
        tiliotteita += 1
    return asetuksia, tiliotteita, kirjauksia, ohitetut


def tee_siirto(kohde, kansio=None):
    """Kirjoittaa siirtotiedoston (zip) polkuun `kohde` datakansiosta `kansio` (oletus ka.KANSIO). Kirjoitus on
    atominen: valmis zip siirretään paikalleen vasta onnistumisen jälkeen, joten aiempi hyvä tiedosto säilyy virheessä."""
    tmp = kohde + ".tmp"
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            asetuksia, tiliotteita, kirjauksia, ohitetut = _kirjoita(z, kansio or ka.KANSIO)
        os.replace(tmp, kohde)
    except BaseException:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise
    return {"polku": kohde, "asetuksia": asetuksia, "tiliotteita": tiliotteita, "kirjauksia": kirjauksia,
            "ohitetut": ohitetut}


# ---------------------------------------------------------------- purku puhelimessa

class _Hylatty(Exception):
    pass


def _lajittele(nimi):
    """Zipin jäsenen paikka: ("data", n), ("sovellus", n), ("tiliote", n), ("manifesti", None) tai None = kielletty."""
    if nimi == MANIFESTI:
        return "manifesti", None
    if nimi.startswith(TILIOTTEET_ZIP):
        loppu = nimi[len(TILIOTTEET_ZIP):]
        return ("tiliote", loppu) if tiliotenimi_kelpaa(loppu) else None
    if nimi.startswith("data/") and nimi[5:] in SIIRTO_DATA:
        return "data", nimi[5:]
    if nimi.startswith("sovellus/") and nimi[9:] in SIIRTO_SOVELLUS:
        return "sovellus", nimi[9:]
    return None


def _lue_zip(sisalto):
    """Tarkistaa koko siirtotiedoston ja palauttaa sen sisällön [(laji, nimi, tavut)]. Mikä tahansa vika → _Hylatty.
    Mitään ei kirjoiteta, joten hylätty tiedosto ei muuta mitään."""
    try:
        z = zipfile.ZipFile(io.BytesIO(bytes(sisalto)))
    except Exception:
        raise _Hylatty(EI_SIIRTO)
    with z:
        jasenet, nahdyt = [], set()
        for info in z.infolist():
            nimi = info.filename
            if nimi in nahdyt:
                raise _Hylatty(EI_SIIRTO)
            nahdyt.add(nimi)
            if nimi.endswith("/"):
                if nimi not in KANSIOT_ZIP:
                    raise _Hylatty(EI_SIIRTO)
                continue                                         # kansiomerkintä: ei sisältöä
            paikka = _lajittele(nimi)
            if paikka is None:
                raise _Hylatty(EI_SIIRTO)
            jasenet.append((info, paikka))
        if MANIFESTI not in nahdyt:
            raise _Hylatty(EI_SIIRTO)
        if sum(info.file_size for info, _ in jasenet) > SUURIN_KOKO:
            raise _Hylatty(LIIAN_SUURI)
        luettu = [0]                                             # purettu yhteensä (kaikki jäsenet)
        manifesti = None
        tulos = []
        for info, (laji, nimi) in sorted(jasenet, key=lambda x: x[1][0] != "manifesti"):   # manifesti ensin
            tavut = _lue_jasen(z, info, luettu)
            if laji != "manifesti":
                tulos.append((laji, nimi, tavut))
                continue
            try:
                manifesti = json.loads(tavut.decode("utf-8"))
            except Exception:
                raise _Hylatty(EI_SIIRTO)
            if not isinstance(manifesti, dict) or type(manifesti.get("muoto")) is not int or manifesti["muoto"] != MUOTO:
                raise _Hylatty(EI_SIIRTO)
        return tulos


def _lue_jasen(z, info, luettu):
    """Purkaa yhden jäsenen paloittain. Ei z.read(): se purkaa koko virran kerralla, vaikka otsakkeen koko valehtelisi
    (zip-pommi). Hylätään heti, kun purettu ylittää otsakkeen koon tai kokonaisrajan."""
    palat, koko = [], 0
    try:
        with z.open(info) as f:
            while True:
                pala = f.read(LUKUPALA)                          # lopussa tarkistaa myös CRC:n
                if not pala:
                    break
                koko += len(pala)
                luettu[0] += len(pala)
                if luettu[0] > SUURIN_KOKO:
                    raise _Hylatty(LIIAN_SUURI)
                if koko > info.file_size:
                    raise _Hylatty(EI_SIIRTO)
                palat.append(pala)
    except _Hylatty:
        raise
    except Exception:
        raise _Hylatty(EI_SIIRTO)
    return b"".join(palat)

def _kirjoita_atomisesti(polku, tavut):
    os.makedirs(os.path.dirname(polku), exist_ok=True)
    tmp = polku + ".tmp"
    try:
        with open(tmp, "wb") as f:
            f.write(tavut)
        os.replace(tmp, polku)
    except BaseException:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


def _yhdista_kirjaukset(polku):
    """Lisää siirtotiedoston pikakirjaukset id:n mukaan. Puhelimen omat säilyvät, ja samalla id:llä puhelimen rivi
    voittaa. Rivit puhdistetaan kuten puhelimessa kirjatut. Palauttaa lisättyjen määrän."""
    nyt = bu.lue_pikakirjaukset()
    idt = {k["id"] for k in nyt}
    uudet = []
    for k in bu.lue_pikakirjaukset(polku):
        k = bu.puhdista_kirjaus(k)
        if k["id"] and k["id"] not in idt:
            idt.add(k["id"])
            uudet.append(k)
    if uudet:
        os.makedirs(bu.DATA, exist_ok=True)
        bu._tallenna(nyt + uudet)
    return len(uudet)


def pura_siirto(sisalto, tanaan=None):
    """Purkaa siirtotiedoston (tee_siirto) tämän laitteen tietoihin. Koko tiedosto tarkistetaan ennen kuin mitään
    kirjoitetaan. Asetustiedostot (myös kategoriat, saldo ja ennustehistoria) KORVATAAN siirtotiedoston versioilla,
    joten puhelimessa tehdyt luokittelut ja asetusmuutokset katoavat, jos siirto tehdään uudelleen. Tiliotteet
    lisätään ilman tuplia (ka.tuo_tiliotteet), pikakirjaukset yhdistetään id:n mukaan ja harkintalista uusimman
    muutoksen mukaan.

    Jokainen tiedosto kirjoitetaan atomisesti, mutta tuonti kokonaisuutena ei ole: jos se keskeytyy, osa tiedoista
    on jo tuotu. Saman tiedoston tuonti uudelleen ei tuplaa tapahtumia ja korjaa tilanteen.
    `asetuksia` = korvattujen tiedostojen määrä (ei yhdistettyjä pikakirjauksia eikä harkintalistaa),
    `tiliotteita` = puhelimeen tallennetut tai päivitetyt tiliotteet (ei jo tallessa olleita)."""
    try:
        jasenet = _lue_zip(sisalto)
    except _Hylatty as e:
        return {"ok": False, "virhe": str(e)}
    asetuksia = tiliotteita = kirjauksia = 0
    # Clauden viikkokommentti pysyy puhelimen omana valintana: siirto tai palautus ei kytke sitä päälle (avain on vain
    # puhelimessa, eikä sitä siirretä). Jos puhelimessa ei ole riviä, tuodaan "pois".
    tekoaly_ennen = str(ka.lue_asetukset().get("tekoaly") or "pois")
    # Väliaikaiskansio datakansioon (piste alussa: tiliotteiden luku ei näe sitä), jotta tiliotteiden siirto
    # pysyy samassa tiedostojärjestelmässä (puhelimessa IDBFS).
    os.makedirs(ka.KANSIO, exist_ok=True)
    valikansio = tempfile.mkdtemp(dir=ka.KANSIO, prefix=".siirto-")
    try:
        tiliotekansio = os.path.join(valikansio, "tiliotteet")
        os.makedirs(tiliotekansio)
        for laji, nimi, tavut in jasenet:
            if laji == "data":
                _kirjoita_atomisesti(os.path.join(ka.KANSIO, nimi), tavut)
                if nimi == "asetukset.csv":
                    import asetusmuokkaus
                    asetusmuokkaus.paivita_csv(os.path.join(ka.KANSIO, nimi), asetusmuokkaus.TIEDOSTOT["asetus"][1],
                                               "tekoaly", {"arvo": tekoaly_ennen})
                asetuksia += 1
            elif laji == "sovellus":
                if nimi in ("pikakirjaukset.csv", "harkinta.csv"):
                    polku = os.path.join(valikansio, nimi)
                    with open(polku, "wb") as f:
                        f.write(tavut)
                    if nimi == "pikakirjaukset.csv":
                        kirjauksia = _yhdista_kirjaukset(polku)
                    else:
                        os.makedirs(bu.DATA, exist_ok=True)
                        bu.synkronoi_harkinta(bu.lue_harkinta(polku))
                else:
                    _kirjoita_atomisesti(os.path.join(bu.DATA, nimi), tavut)
                    asetuksia += 1
            else:
                with open(os.path.join(tiliotekansio, nimi), "wb") as f:
                    f.write(tavut)
                tiliotteita += 1
        if tiliotteita:
            tulokset = ka.tuo_tiliotteet(tiliotekansio, ika=36500)
            tiliotteita = sum(1 for _, t in tulokset if t and not t.startswith("jo tallessa"))
    finally:
        shutil.rmtree(valikansio, ignore_errors=True)
    # tiedot vaihtuivat: vanha kopio ei enää vastaa niitä, joten sovellus pyytää uutta
    try:
        os.remove(os.path.join(bu.DATA, VARMUUSKOPIO_TIEDOSTO))
    except OSError:
        pass
    bu._valimuisti.update(avain=None, data=None)                 # tiedostot vaihtuivat: lasketaan uudelleen
    ka.paivita_tiedot(tanaan)
    return {"ok": True, "asetuksia": asetuksia, "tiliotteita": tiliotteita, "kirjauksia": kirjauksia,
            "tila": bu.tilannekuva(tanaan)}


# ---------------------------------------------------------------- varmuuskopio puhelimessa

VARMUUSKOPIO_TIEDOSTO = "varmuuskopio.json"                     # bu.DATA: viimeisimmän kopion päivä
EI_VARMUUSKOPIOITAVAA = "Varmuuskopioitavaa ei vielä ole – tuo ensin tiliote."


def tee_varmuuskopio(tanaan=None):
    """Varmuuskopio tämän laitteen tiedoista. Sama zip kuin siirtotiedosto (tee_siirto, sama sallittujen lista: ei
    PIN-koodeja, avaimia eikä varmenteita), joten se palautetaan pura_siirto-funktiolla. Zip tehdään
    väliaikaiskansioon, joka poistetaan aina. Palauttaa {"ok", "nimi", "sisalto": bytes, "tiliotteita",
    "kirjauksia", "ohitetut": [nimet, joita ei saatu mukaan]} tai {"ok": False, "virhe"}, jos tiliotteita ei ole."""
    tanaan = tanaan or datetime.date.today()
    kansio = tempfile.mkdtemp(prefix="nuuka-varmuuskopio-")
    try:
        polku = os.path.join(kansio, "varmuuskopio.zip")
        tulos = tee_siirto(polku, kansio=ka.KANSIO)
        if not tulos["tiliotteita"]:
            return {"ok": False, "virhe": EI_VARMUUSKOPIOITAVAA}
        with open(polku, "rb") as f:
            sisalto = f.read()
    finally:
        shutil.rmtree(kansio, ignore_errors=True)
    return {"ok": True, "nimi": "Nuuka-varmuuskopio-%s.zip" % tanaan.isoformat(), "sisalto": sisalto,
            "tiliotteita": tulos["tiliotteita"], "kirjauksia": tulos["kirjauksia"],
            "ohitetut": tulos["ohitetut"]}


def merkitse_varmuuskopio(tanaan=None):
    """Kirjaa varmuuskopion tehdyksi tänään (bu.DATA/varmuuskopio.json). Palauttaa päivän VVVV-KK-PP."""
    pvm = (tanaan or datetime.date.today()).isoformat()
    _kirjoita_atomisesti(os.path.join(bu.DATA, VARMUUSKOPIO_TIEDOSTO),
                         json.dumps({"viimeisin": pvm}).encode("utf-8"))
    return pvm


def viimeisin_varmuuskopio():
    """Viimeisimmän varmuuskopion päivä VVVV-KK-PP tai None (ei kopiota tai tiedosto on rikki)."""
    try:
        with open(os.path.join(bu.DATA, VARMUUSKOPIO_TIEDOSTO), encoding="utf-8") as f:
            pvm = json.load(f)["viimeisin"]
        return datetime.date.fromisoformat(pvm).isoformat()
    except Exception:
        return None
