#!/usr/bin/env python3
"""
Kuluanalyysi – tekee pankin tiliotteista kuukausittaisen kulu- ja tuloanalyysin Exceliin.

Käyttö:
    1. Pudota pankin tiliote (CSV tai XLSX) kansioon  tiliotteet/
    2. Aja:  python3 kuluanalyysi.py
    3. Valmis Excel tallentuu tiedostoon  Kuluanalyysi.xlsx  ja yhteenveto tulostuu päätteeseen.

Kaikki ajetaan omalla koneella; ohjelma ei käytä verkkoa.
Kategoriat:   kategoriat.csv   (kauppias -> kategoria)
Poikkeukset:  poikkeukset.csv  (esim. kulu, joka kuuluu toiselle kuukaudelle)
Kauppiaat:    kauppiaat.csv    (saman kauppiaan eri nimet yhteen)
"""
import bisect
import calendar
import csv
import math
import random
import datetime
import os
import re
import shutil
import subprocess
import time
import sys
from collections import Counter, OrderedDict, defaultdict


def _tuo_openpyxl():
    """Tuo openpyxl-nimet moduulin globaaleihin vasta, kun niitä tarvitaan (puhelimessa kirjastoa ei ole)."""
    if "Workbook" in globals():
        return
    from openpyxl import Workbook, load_workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.workbook.properties import CalcProperties
    g = globals()
    g.update(Workbook=Workbook, load_workbook=load_workbook, BarChart=BarChart, Reference=Reference,
             DataLabelList=DataLabelList, SeriesLabel=SeriesLabel, Alignment=Alignment, Font=Font,
             PatternFill=PatternFill, CalcProperties=CalcProperties)
    # Excelin tyylit tarvitsevat Font- ja PatternFill-luokkia
    g.update(H=Font(name=F, bold=True, color="FFFFFF"), HF=PatternFill("solid", fgColor="1F3864"),
             B=Font(name=F, bold=True), N=Font(name=F), T=Font(name=F, bold=True, size=14),
             SUB=PatternFill("solid", fgColor="D9E1F2"), NOTE=Font(name=F, italic=True, color="595959", size=9))


def _openpyxl():
    try:
        _tuo_openpyxl()
    except ImportError:
        sys.exit("Puuttuu openpyxl-kirjasto. Asenna se komennolla:  python3 -m pip install --user openpyxl")


# Datakansio (tiliotteet, asetukset, Excel). Järjestys:
#   1. ympäristömuuttuja KULUANALYYSI_DATA (testit:  KULUANALYYSI_DATA=esimerkit python3 kuluanalyysi.py)
#   2. datakansio.txt ohjelman kansiossa (esim. iCloudissa tai OneDrivessa jaettu kansio kahdella koneella;
#      asetetaan Nuuka-valikosta)
#   3. ohjelman oma kansio
OHJELMA = os.path.dirname(os.path.abspath(__file__))
DATAKANSIO_TIEDOSTO = os.path.join(OHJELMA, "datakansio.txt")


def datakansio():
    if os.environ.get("KULUANALYYSI_DATA"):
        return os.path.abspath(os.environ["KULUANALYYSI_DATA"])
    if os.path.exists(DATAKANSIO_TIEDOSTO):
        with open(DATAKANSIO_TIEDOSTO, encoding="utf-8-sig") as f:
            polku = f.read().strip().strip('"')
        if polku:
            return os.path.abspath(os.path.expanduser(polku))
    return OHJELMA


KANSIO = datakansio()
TILIOTTEET = os.path.join(KANSIO, "tiliotteet")
TULOS = os.path.join(KANSIO, "Kuluanalyysi.xlsx")

KUUKAUDET = ["Tammikuu", "Helmikuu", "Maaliskuu", "Huhtikuu", "Toukokuu", "Kesäkuu",
             "Heinäkuu", "Elokuu", "Syyskuu", "Lokakuu", "Marraskuu", "Joulukuu"]


def kk_nimi(avain):
    """'2026-10' -> 'Lokakuu 2026'"""
    v, k = avain.split("-")
    return f"{KUUKAUDET[int(k) - 1]} {v}"


# ---------------------------------------------------------------- asetustiedostot

def lue_asetus(nimi):
    """Lukee ;-erotellun asetustiedoston. #-alkuiset rivit ovat kommentteja."""
    polku = os.path.join(KANSIO, nimi)
    with open(polku, encoding="utf-8-sig") as f:
        rivit = [r for r in f if r.strip() and not r.lstrip().startswith("#")]
    # ylimääräiset sarakkeet (avain None, arvona lista) ja puuttuvat arvot eivät saa kaataa lukua
    return [{k: (v or "").strip() for k, v in r.items() if k is not None and not isinstance(v, list)}
            for r in csv.DictReader(rivit, delimiter=";")]


def lue_kategoriat():
    saannot, meta = [], OrderedDict()
    for r in lue_asetus("kategoriat.csv"):
        sanat = [s.upper() for s in r["hakusanat"].split(",") if s != ""]
        saannot.append((r["tyyppi"], r["kategoria"], r["suunta"], sanat))
        if r["kategoria"] not in meta:
            meta[r["kategoria"]] = dict(tyyppi=r["tyyppi"], ryhma=r["ryhma"] or "Toistuva",
                                        tiivistelma=r["tiivistelma"] or r["kategoria"])
    return saannot, meta


def lue_poikkeukset():
    out = []
    if not os.path.exists(os.path.join(KANSIO, "poikkeukset.csv")):
        return out
    for r in lue_asetus("poikkeukset.csv"):
        out.append(dict(kk=r["kuukausi"], sana=r["hakusana"].upper(),
                        mn=float(r["summa_min"].replace(",", ".")) if r["summa_min"] else None,
                        mx=float(r["summa_max"].replace(",", ".")) if r["summa_max"] else None,
                        tyyppi=r["tyyppi"], kategoria=r["kategoria"], tunniste=r["tunniste"]))
    return out


TILAUSKATEGORIA = "Tilaukset ja sovellukset"
# Tunnistamattomat plussat (palautusmaksut, hyvitykset, kaverin maksut) pidetään omana lohkonaan eikä tuloina
# (niitä ei eritellä); oikeat tulot (palkka, tuki) tunnistetaan kategoriat.csv:n Tulo-riveistä.
PALAUTUS_MUUT = "Palautukset ja hyvitykset"
KATEINEN = "Käteinen"                    # käteisnostot: raha siirtyy lompakkoon (ks. budjetti.lompakko)
LUOTTOKORTTI = "Luottokortti"            # luottokortin laskun maksu (asetus luottokortin_lasku, ks. budjetti.luottotili)
KATEISNOSTO_SANAT = ("NOSTO",)           # tapahtumalajissa (esim. KÄTEISNOSTO, AUTOMAATTINOSTO)
TUNTEMATTOMAT = ("Muut", "Muut tulot")   # tarkistettavat; plussat (PALAUTUS_MUUT) eivät vaadi erittelyä


def lue_tilaukset():
    if not os.path.exists(os.path.join(KANSIO, "tilaukset.csv")):
        return {}
    out = {}
    for r in lue_asetus("tilaukset.csv"):
        pv = None
        if r.get("peruttu_pvm"):
            pv = datetime.datetime.strptime(r["peruttu_pvm"], "%Y-%m-%d").date()
        out[r["palvelu"].lower()] = dict(tila=r.get("tila", ""), pvm=pv, huomio=r.get("huomio", ""))
    return out


def tilausdata(rivit, nimet, conf, enn=None):
    """Kokoaa tilauskohtaiset veloitukset ja päättelee tilan."""
    vika = nimet[-1]
    edel = nimet[-2] if len(nimet) > 1 else None
    kesken = bool(enn) and not enn["valmis"]
    taysi = edel if kesken else vika        # viimeisin täysi kuukausi kuukausikulun arviointiin
    d = OrderedDict()
    for r in sorted(rivit, key=lambda x: x["date"]):
        if r["type"] != "Meno" or r["cat"] != TILAUSKATEGORIA:
            continue
        t = d.setdefault(r["merch"], dict(nimi=r["merch"], kk=defaultdict(float), vika_pvm=None, vika_summa=0.0))
        t["kk"][r["mon"]] += -r["amt"]
        t["vika_pvm"], t["vika_summa"] = r["date"], -r["amt"]
    for nimi, c in conf.items():
        if not any(k.lower() == nimi for k in d):
            d[nimi] = dict(nimi=nimi, kk=defaultdict(float), vika_pvm=None, vika_summa=0.0)
    for t in d.values():
        c = conf.get(t["nimi"].lower(), {})
        t["huomio"] = c.get("huomio", "")
        if c.get("tila", "").lower() == "peruttu":
            if c.get("pvm") and t["vika_pvm"] and t["vika_pvm"] > c["pvm"]:
                t["tila"], t["taso"] = "VELOITETTU PERUMISEN JÄLKEEN!", 3
            else:
                t["tila"], t["taso"] = "Peruttu" + (f" {c['pvm']:%d.%m.%Y}" if c.get("pvm") else ""), 0
        elif t["kk"].get(vika, 0) > 0:
            t["tila"], t["taso"] = "Aktiivinen", 1
        elif kesken and edel and t["kk"].get(edel, 0) > 0 and enn["tilanne"].day < t["vika_pvm"].day + 4:
            t["tila"], t["taso"] = f"Aktiivinen – tulossa n. {t['vika_pvm'].day}. päivä", 1
        elif edel and t["kk"].get(edel, 0) > 0:
            t["tila"], t["taso"] = f"Ei veloitusta: {vika.split()[0].lower()} – tarkista", 2
        else:
            t["tila"], t["taso"] = "Ei viimeaikaisia veloituksia", 0
        t["kk_kulu"] = (t["kk"].get(taysi, 0) or t["kk"].get(vika, 0)) if t["taso"] == 1 and taysi else (t["kk"].get(vika, 0) if t["taso"] == 1 else 0.0)
    return sorted(d.values(), key=lambda t: (-t["taso"] if t["taso"] == 3 else 0, t["taso"] == 0, -t["kk"].get(vika, 0), t["nimi"]))


def lue_asetukset():
    a = dict(saastotavoite=200.0, kiinteat=["Asuminen", "Puhelin ja netti", "Tilaukset ja sovellukset"],
             ennustetut_tulot=["Palkka", "Opintotuki"], tulot_kuussa=None, varaus=0.0, kertaosto_raja=50.0,
             tuntipalkka=None, veroprosentti=0.0, tunnit_kuussa=None, tuntipalkka_maksaja="",
             ennuste_kuukaudet=None, sijoitustuotto=6.0, sijoitusten_arvo=None,
             tiliotteiden_tuonti="~/Downloads", tekoaly="pois", vuosimenot_budjettiin=True, vuosimenot_alku="",
             opintolaina=None, opintolainan_korko=None, luottokortin_lasku="")
    if os.path.exists(os.path.join(KANSIO, "asetukset.csv")):
        for r in lue_asetus("asetukset.csv"):
            k, v = r.get("asetus", "").lower(), r.get("arvo", "")
            try:
                _aseta_asetus_arvo(a, k, v)
            except ValueError:
                pass            # virheellinen arvo (esim. kirjaimia lukukentässä): oletus jää voimaan
    return a


def _aseta_asetus_arvo(a, k, v):
    """Yhden asetukset.csv-rivin arvo sanakirjaan; virheellinen luku nostaa ValueErrorin (oletus jää voimaan)."""
    if k in ("saastotavoite", "varaus", "kertaosto_raja", "sijoitustuotto"):
        a[k] = float(v.replace(",", ".") or 0)
    elif k in ("tulot_kuussa", "tuntipalkka", "tunnit_kuussa", "sijoitusten_arvo", "opintolaina", "opintolainan_korko"):
        a[k] = float(v.replace(",", ".")) if v else None
    elif k == "veroprosentti":
        a[k] = float(v.replace(",", ".") or 0)
    elif k == "tuntipalkka_maksaja":
        a[k] = v.strip()
    elif k == "tekoaly":
        a[k] = v.strip().lower() or "pois"
    elif k == "vuosimenot_budjettiin":
        a[k] = v.strip().lower() not in ("ei", "pois", "0", "false")
    elif k == "vuosimenot_alku":
        a[k] = v.strip() if len(v.strip()) == 7 and v.strip()[4] == "-" else ""
    elif k == "luottokortin_lasku":
        a[k] = v.strip().replace(";", ",")[:40]
    elif k == "tiliotteiden_tuonti":
        a[k] = v.strip() or "~/Downloads"
    elif k == "ennuste_kuukaudet":
        a[k] = int(float(v)) if v.strip() else None
    elif k in ("kiinteat", "ennustetut_tulot"):
        a[k] = [x.strip() for x in v.split(",") if x.strip()]


# ---------------------------------------------------------------- sijoitustavoitteet

def _kk_lisaa(kk, n):
    """'2026-11' + 2 -> '2027-01'"""
    y, m = map(int, kk.split("-"))
    y, m = divmod(y * 12 + m - 1 + n, 12)
    return f"{y}-{m + 1:02d}"


def _kk_vali(a, b):
    """Kuukausia a:sta b:hen (sama kuukausi = 0)."""
    (ya, ma), (yb, mb) = map(int, a.split("-")), map(int, b.split("-"))
    return (yb - ya) * 12 + mb - ma

# ---------------------------------------------------------------- budjetin oikaisut: vuosimenot ja jaetut ostot

def _luku(v):
    try:
        return float(str(v).replace(",", ".").replace(" ", ""))
    except ValueError:
        return None


def lue_vuosimenot():
    """vuosimenot.csv -> [dict(nimi, summa, kk 1–12 tai 0)] (harvoin tulevat isot laskut)."""
    if not os.path.exists(os.path.join(KANSIO, "vuosimenot.csv")):
        return []
    out = []
    for r in lue_asetus("vuosimenot.csv"):
        summa, kk = _luku(r.get("summa") or ""), _luku(r.get("kuukausi") or "")
        if r.get("nimi") and summa:
            out.append(dict(nimi=r["nimi"], summa=summa, kk=int(kk) if kk and 1 <= kk <= 12 else 0))
    return out


JAKSOTUS_OTSIKKO = "kuukausi;summa;kuukausia;selite"


def lue_jaksotukset():
    """jaksotukset.csv -> [dict(kk 'YYYY-MM', summa, n, selite)]: isot ostot, jotka on jaettu usealle kuukaudelle."""
    if not os.path.exists(os.path.join(KANSIO, "jaksotukset.csv")):
        return []
    out = []
    for r in lue_asetus("jaksotukset.csv"):
        summa, n = _luku(r.get("summa") or ""), _luku(r.get("kuukausia") or "")
        kk = (r.get("kuukausi") or "").strip()
        if summa and n and 2 <= n <= 24 and len(kk) == 7 and kk[4] == "-":
            out.append(dict(kk=kk, summa=abs(summa), n=int(n), selite=r.get("selite") or "Iso ostos"))
    return out


def lisaa_jaksotus(kk, summa, kuukausia, selite=""):
    """Jakaa ison ostoksen budjetissa usealle kuukaudelle (ostokuukausi + seuraavat)."""
    polku = os.path.join(KANSIO, "jaksotukset.csv")
    rivit = open(polku, encoding="utf-8-sig").read().splitlines() if os.path.exists(polku) else [
        JAKSOTUS_OTSIKKO, "# Isot ostot, jotka on jaettu budjetissa usealle kuukaudelle (Nuuka-valikko: iso ostos)."]
    rivit.append(f"{kk};{abs(summa):.2f};{int(kuukausia)};{selite.replace(';', ',').strip()}")
    _kirjoita_rivit("jaksotukset.csv", rivit)


def budjettioikaisut(kohde, aset):
    """Kohdekuukauden budjettiin vaikuttavat varaukset (+ = pienentää budjettia):
    - vuosimenot: joka kuu varataan Σ/12; laskun kuukautena varauksesta vapautuu siihen mennessä kertynyt osa
      (summa × kuukaudet käyttöönotosta / 12, enintään koko summa), joten lasku ei kaada kuukautta.
    - jaksotukset: ostokuukautena budjettiin lasketaan vain yksi erä (summa / n), loput seuraavina kuukausina."""
    out = dict(vm_varaus=0.0, vm_vapautus=0.0, vm_nimet=[], jaksotus=0.0, jaksot=[])
    vm = lue_vuosimenot() if aset.get("vuosimenot_budjettiin", True) else []
    if vm:
        alku = aset.get("vuosimenot_alku") or kohde
        kertynyt_kk = max(0, min(12, _kk_vali(alku, kohde) + 1))
        if kertynyt_kk:
            out["vm_varaus"] = round(sum(x["summa"] for x in vm) / 12, 2)
        for x in vm:
            if x["kk"] == int(kohde[5:7]) and kertynyt_kk:
                out["vm_vapautus"] += round(x["summa"] * kertynyt_kk / 12, 2)
                out["vm_nimet"].append(x["nimi"])
    for j in lue_jaksotukset():
        i = _kk_vali(j["kk"], kohde)          # 0 = ostokuukausi
        if 0 <= i < j["n"]:
            era = j["summa"] / j["n"]
            out["jaksotus"] += (era - j["summa"]) if i == 0 else era
            out["jaksot"].append(dict(selite=j["selite"], era=round(era, 2), monesko=i + 1, n=j["n"], summa=j["summa"]))
    out["jaksotus"] = round(out["jaksotus"], 2)
    out["yht"] = round(out["vm_varaus"] - out["vm_vapautus"] + out["jaksotus"], 2)
    return out


def budjettirivit_oikaisuista(oik):
    """Oikaisut budjettilaskelman riveiksi [(nimi, summa)] (− = pienentää budjettia). Sama teksti Excelissä ja puhelimessa."""
    out = []
    if oik["vm_varaus"]:
        out.append(("− Vuosimenojen varaus (vuosimenot.csv)", -oik["vm_varaus"]))
    if oik["vm_vapautus"]:
        out.append((f"+ Varauksesta: {', '.join(oik['vm_nimet'])}", oik["vm_vapautus"]))
    for j in oik["jaksot"]:
        if j["monesko"] == 1:
            out.append((f"+ {j['selite']} jaettu {j['n']} kuukaudelle (tässä kuussa {j['era']:.0f} €)", round(j["summa"] - j["era"], 2)))
        else:
            out.append((f"− {j['selite']}, erä {j['monesko']}/{j['n']}", -j["era"]))
    return out


def varmista_vuosimenojen_alku(kohde):
    """Kirjaa asetuksiin kuukauden, josta vuosimenojen varaus alkoi (kerran), jotta kertymä voidaan laskea."""
    aset = lue_asetukset()
    polku = os.path.join(KANSIO, "asetukset.csv")
    if aset.get("vuosimenot_alku") or not aset.get("vuosimenot_budjettiin", True) or not lue_vuosimenot() \
            or not os.path.exists(polku):
        return False
    with open(polku, encoding="utf-8-sig") as f:
        rivit = f.read().splitlines()
    rivit = [r for r in rivit if not r.lower().startswith("vuosimenot_alku;")]
    rivit += ["# vuosimenot_alku: kuukausi, josta vuosimenojen varaus (vuosimenot.csv) on ollut mukana budjetissa.",
              f"vuosimenot_alku;{kohde}"]
    _kirjoita_rivit("asetukset.csv", rivit)
    return True



def lue_tavoitteet():
    """tavoitteet.csv: nimi;tyyppi;summa;takaraja;palvelu;alku;rahoitus;huomio
    tyyppi Kuukausi = sijoita summa joka kuukausi, Kertymä = sijoitettu yhteensä summa (takarajaan mennessä).
    palvelu = sijoituspalvelun nimi (kuten Sijoitukset-välilehdellä), useampi pilkulla; tyhjä = kaikki.
    alku = mistä kuukaudesta (2026-09) lasketaan; tyhjä = kaikki tiliotteet.
    rahoitus Omat = vähennä opintolainan nostot (vain omista tuloista sijoitettu lasketaan)."""
    if not os.path.exists(os.path.join(KANSIO, "tavoitteet.csv")):
        return []
    out = []
    for r in lue_asetus("tavoitteet.csv"):
        try:
            summa = float((r.get("summa") or "").replace(",", ".").replace(" ", ""))
        except ValueError:
            continue
        tyyppi = (r.get("tyyppi") or "").strip().lower()
        tyyppi = "Kertymä" if tyyppi.startswith("kerty") else "Kuukausi"
        takaraja = (r.get("takaraja") or "").strip()
        try:
            takaraja = datetime.date.fromisoformat(takaraja).strftime("%Y-%m") if len(takaraja) == 10 else (
                datetime.date.fromisoformat(takaraja + "-01").strftime("%Y-%m") if takaraja else None)
        except ValueError:
            takaraja = None
        alku = (r.get("alku") or "").strip()[:7] or None
        if summa <= 0 or not r.get("nimi"):
            continue
        out.append(dict(nimi=r["nimi"], tyyppi=tyyppi, summa=summa, takaraja=takaraja,
                        palvelut=[p.strip().lower() for p in (r.get("palvelu") or "").split(",") if p.strip()],
                        alku=alku, omat=(r.get("rahoitus") or "").strip().lower().startswith("oma"),
                        huomio=r.get("huomio") or ""))
    return out


def tavoitetiedot(rivit, tavoitteet, nyt_kk, saastotavoite=None):
    """Sijoitustavoitteiden edistyminen tiliotteiden perusteella.
    nyt_kk = kuluva kuukausi ('2026-11'); sitä aiemmat kuukaudet ovat täysiä kuukausia."""
    kaikki_kk = sorted({r["kk"] for r in rivit})
    if not kaikki_kk or not tavoitteet:
        return dict(tavoitteet=[], kk_tarve=0.0, saastotavoite=saastotavoite, ehdotus=None, paallekkaiset=False,
                    nyt_kk=nyt_kk)
    eka = kaikki_kk[0]
    kuut = [_kk_lisaa(eka, i) for i in range(_kk_vali(eka, max(nyt_kk, kaikki_kk[-1])) + 1)]
    out = []
    for t in tavoitteet:
        alku = max(t["alku"] or eka, eka)
        kk = defaultdict(float)
        for r in rivit:
            if r["kk"] < alku:
                continue
            if r["type"] == "Sijoitus" and (not t["palvelut"] or r["merch"].lower() in t["palvelut"]):
                kk[r["kk"]] += -r["amt"]
            elif t["omat"] and r["type"] == "Luotto":
                kk[r["kk"]] -= r["amt"]
        omat_kuut = [m for m in kuut if m >= alku]
        taydet = [m for m in omat_kuut if m < nyt_kk]
        tahti = sum(kk[m] for m in taydet[-3:]) / len(taydet[-3:]) if taydet else None
        x = dict(nimi=t["nimi"], tyyppi=t["tyyppi"], summa=t["summa"], takaraja=t["takaraja"], alku=alku,
                 palvelut=t["palvelut"], omat=t["omat"], huomio=t["huomio"], tama_kk=round(kk[nyt_kk], 2),
                 tahti=round(tahti, 2) if tahti is not None else None,
                 historia=[[m, round(kk[m], 2)] for m in omat_kuut[-12:]])
        if t["tyyppi"] == "Kuukausi":
            putki = 0
            for m in reversed(taydet):
                if kk[m] < t["summa"] - 0.005:
                    break
                putki += 1
            viim = taydet[-6:]
            x.update(puuttuu=round(max(0.0, t["summa"] - kk[nyt_kk]), 2), osuus=min(1.0, kk[nyt_kk] / t["summa"]),
                     putki=putki, osumat=sum(kk[m] >= t["summa"] - 0.005 for m in viim), osuma_kuukausia=len(viim),
                     kk_tarve=t["summa"], valmis=kk[nyt_kk] >= t["summa"] - 0.005)
        else:
            kertynyt = sum(kk[m] for m in omat_kuut)
            puuttuu = max(0.0, t["summa"] - kertynyt)
            kuukausia = _kk_vali(nyt_kk, t["takaraja"]) + 1 if t["takaraja"] else None
            if kuukausia is not None and kuukausia < 1:
                kuukausia = 0
            # tämän kuun sijoitukset ovat jo kertymässä, joten tarve jaetaan jäljellä oleville kuukausille tämä mukaan lukien
            tarve = (puuttuu + kk[nyt_kk]) / kuukausia if kuukausia else (puuttuu if kuukausia == 0 else None)
            arvio = None
            if puuttuu <= 0.005:
                arvio = "valmis"
            elif tahti and tahti > 0:
                # jos tämän kuun sijoitus on vielä tekemättä, tämä kuu on ensimmäinen säästökuukausi
                arvio = _kk_lisaa(nyt_kk, math.ceil(puuttuu / tahti) - (1 if kk[nyt_kk] < tahti else 0))
            x.update(kertynyt=round(kertynyt, 2), puuttuu=round(puuttuu, 2), osuus=min(1.0, max(0.0, kertynyt / t["summa"])),
                     kuukausia=kuukausia, kk_tarve=round(tarve, 2) if tarve is not None and puuttuu > 0.005 else 0.0,
                     arvio=arvio, valmis=puuttuu <= 0.005,
                     aikataulussa=(puuttuu <= 0.005) or (tarve is not None and tahti is not None and tahti >= tarve - 0.005))
            x["kertyma"] = [[m, round(sum(kk[k] for k in omat_kuut if k <= m), 2)] for m in omat_kuut[-12:]]
        out.append(x)
    # Kuukausitarve yhteensä. Jos tavoitteet mittaavat samoja siirtoja (sama palvelu tai "kaikki"), sama raha
    # kelpaa molempiin, joten silloin tarve on suurin yksittäinen, ei summa.
    erilliset = all(a["palvelut"] and b["palvelut"] and not set(a["palvelut"]) & set(b["palvelut"])
                    for i, a in enumerate(out) for b in out[i + 1:])
    tarpeet = [x["kk_tarve"] or 0.0 for x in out]
    kk_tarve = sum(tarpeet) if erilliset else max(tarpeet, default=0.0)
    ehdotus = None
    if saastotavoite is not None and kk_tarve > saastotavoite + 0.5:
        ehdotus = (f"Sijoitustavoitteet vaativat noin {kk_tarve:.0f} € kuussa, mutta säästötavoitteesi on "
                   f"{saastotavoite:.0f} €. Nosta säästötavoite {math.ceil(kk_tarve / 10) * 10:.0f} euroon "
                   f"(asetukset.csv), pienennä tavoitetta tai siirrä takarajaa.")
    return dict(tavoitteet=out, kk_tarve=round(kk_tarve, 2), saastotavoite=saastotavoite, ehdotus=ehdotus,
                paallekkaiset=not erilliset and len(out) > 1, nyt_kk=nyt_kk)


# ---------------------------------------------------------------- tulevaisuuslaskuri

def tulevaisuus(alku, kk_summa, tuotto_pct, vuodet):
    """Sijoitusten arvo `vuodet` vuoden päästä: alkupääoma + kuukausisijoitukset, korko kuukausittain
    (vuosituotto tuotto_pct %). Palauttaa (arvo, itse sijoitettu). Sama kaava puhelimessa (index.html: tulevaisuus)."""
    n = round(vuodet * 12)
    r = (1 + tuotto_pct / 100) ** (1 / 12) - 1
    kasvu = (1 + r) ** n
    arvo = alku * kasvu + (kk_summa * (kasvu - 1) / r if r else kk_summa * n)
    return arvo, alku + kk_summa * n


def sijoitustahti(rivit, nyt_kk, n=3):
    """Sijoitukset kuukaudessa: kolmen viimeisimmän täyden kuukauden keskiarvo (None, jos ei täysiä kuukausia)."""
    kuut = sorted({r["kk"] for r in rivit if r["kk"] < nyt_kk})[-n:]
    if not kuut:
        return None
    return -sum(r["amt"] for r in rivit if r["type"] == "Sijoitus" and r["kk"] in kuut) / len(kuut)


def tulosta_tulevaisuus(rivit, aset, nyt_kk):
    tahti = sijoitustahti(rivit, nyt_kk)
    if not tahti or tahti <= 0:
        return
    alku = aset.get("sijoitusten_arvo")
    if alku is None:
        alku = -sum(r["amt"] for r in rivit if r["type"] == "Sijoitus")
    t = aset.get("sijoitustuotto", 6.0)
    arvot = ", ".join(f"{v} v {eur(tulevaisuus(alku, tahti, t, v)[0])}" for v in (5, 10, 20))
    lisa = tulevaisuus(alku, tahti + 50, t, 20)[0] - tulevaisuus(alku, tahti, t, 20)[0]
    print(f"\nTULEVAISUUS – sijoitat noin {eur(tahti)}/kk, tuotto-oletus {t:g} %/v: {arvot}")
    print(f"  +50 €/kk lisää 20 vuodessa noin {eur(lisa)}.")


# ---------------------------------------------------------------- viikkokatsaus

def _viikon_luvut(rivit, alku, meta, kiinteat):
    loppu = alku + datetime.timedelta(days=6)
    kat, s, paivat = defaultdict(float), defaultdict(float), set()
    ostoksia = 0
    for r in rivit:
        if not alku <= r["date"] <= loppu:
            continue
        s[r["type"]] += r["amt"]
        if r["type"] == "Meno" and r["cat"] not in kiinteat and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen":
            kat[r["cat"]] -= r["amt"]
            paivat.add(r["date"])
            ostoksia += 1
    menot, tulot, palautukset = -s["Meno"], s["Tulo"], s["Palautus"]
    sijoitukset, laina = -s["Sijoitus"], s["Luotto"]
    return dict(muuttuvat=sum(kat.values()), menot=menot, tulot=tulot, palautukset=palautukset,
                sijoitukset=sijoitukset, laina=laina, sisaan=tulot + palautukset + laina, ulos=menot + sijoitukset,
                nollapaivat=7 - len(paivat), ostoksia=ostoksia, kat=dict(kat))


def _eur_teksti(x):
    return f"{x:,.0f} €".replace(",", "\u00a0")


def viikkokatsaus(rivit, meta, aset, tanaan, viikkoja=52):
    """Kulunut viikko (ma–su ennen tämän päivän viikkoa) verrattuna saman vuoden (enintään 52 edellisen täyden
    viikon) keskimääräiseen viikkoon: muuttuvat menot kategorioittain, rahaliikenne, nollapäivät ja tekstiyhteenveto.
    Lasketaan kokonaan koneella. Palauttaa None, jos tiliotteita ei ole."""
    if not rivit:
        return None
    kiinteat = set(aset["kiinteat"])
    alku = tanaan - datetime.timedelta(days=tanaan.weekday() + 7)
    loppu = alku + datetime.timedelta(days=6)
    eka = min(r["date"] for r in rivit)
    viimeisin = max(r["kirj"] for r in rivit)
    vk = _viikon_luvut(rivit, alku, meta, kiinteat)
    vertailu = []
    a = alku - datetime.timedelta(days=7)
    while a >= eka and len(vertailu) < viikkoja:
        vertailu.append(_viikon_luvut(rivit, a, meta, kiinteat))
        a -= datetime.timedelta(days=7)
    ka = None
    if len(vertailu) >= 2:
        n = len(vertailu)
        ka = {k: math.fsum(v[k] for v in vertailu) / n for k in vk if k != "kat"}
        kaikki_kat = {k for v in vertailu for k in v["kat"]} | set(vk["kat"])
        ka["kat"] = {k: math.fsum(v["kat"].get(k, 0.0) for v in vertailu) / n for k in kaikki_kat}
    kategoriat = sorted(((k, round(vk["kat"].get(k, 0.0), 2), round(ka["kat"].get(k, 0.0), 2) if ka else None)
                         for k in (set(vk["kat"]) | set(ka["kat"] if ka else ()))), key=lambda x: -max(x[1], x[2] or 0))
    muutokset = sorted(((k, v, kv, v - kv) for k, v, kv in kategoriat if kv is not None and abs(v - kv) >= 10),
                       key=lambda x: -abs(x[3]))
    # tekstiyhteenveto (säännöillä, ei tekoälyä)
    viikko = alku.isocalendar()[1]
    vali = f"{alku.day}.{alku.month}.–{loppu.day}.{loppu.month}."
    teksti = []
    if ka and ka["muuttuvat"] > 0:
        ero = (vk["muuttuvat"] - ka["muuttuvat"]) / ka["muuttuvat"]
        vrt = ("suunnilleen keskimääräisen viikon tasolla" if abs(ero) < 0.05 else
               f"{abs(ero) * 100:.0f} % {'vähemmän' if ero < 0 else 'enemmän'} kuin keskimääräisellä viikolla")
        teksti.append(f"Viikolla {viikko} ({vali}) arjen menoihin kului {_eur_teksti(vk['muuttuvat'])}, {vrt} "
                      f"({_eur_teksti(ka['muuttuvat'])}).")
    else:
        teksti.append(f"Viikolla {viikko} ({vali}) arjen menoihin kului {_eur_teksti(vk['muuttuvat'])}. "
                      "Vertailu keskimääräiseen viikkoon tarkentuu, kun tiliotteita kertyy useammalta viikolta.")
    kasvot = [m for m in muutokset if m[3] > 0][:2]
    laskut = [m for m in muutokset if m[3] < 0][:2]
    if kasvot:
        teksti.append("Eniten kasvoi " + " ja ".join(f"{k.lower()} ({_eur_teksti(v)}, keskimäärin {_eur_teksti(kv)})"
                                                   for k, v, kv, _ in kasvot) + ".")
    if laskut:
        teksti.append("Eniten säästit: " + " ja ".join(f"{k.lower()} ({_eur_teksti(v)}, keskimäärin {_eur_teksti(kv)})"
                                                      for k, v, kv, _ in laskut) + ".")
    np_ = vk["nollapaivat"]
    teksti.append(f"Nollapäiviä (ei arjen ostoksia) oli {np_}" +
                  (f", keskimäärin {ka['nollapaivat']:.1f}".replace(".", ",") if ka else "") + ".")
    if vk["sisaan"] or vk["ulos"]:
        osat = [f"Tilille tuli {_eur_teksti(vk['sisaan'])} ja lähti {_eur_teksti(vk['ulos'])}"]
        if vk["sijoitukset"]:
            osat.append(f"josta sijoituksiin {_eur_teksti(vk['sijoitukset'])}")
        teksti.append(", ".join(osat) + ".")
    if ka and ka["muuttuvat"] > 0:
        if vk["muuttuvat"] < ka["muuttuvat"] * 0.95:
            teksti.append("Hyvin nuukailtu!")
        elif vk["muuttuvat"] > ka["muuttuvat"] * 1.15:
            teksti.append("Ensi viikolla vähän nuukemmin?")
    pyor = lambda d: {k: round(v, 2) if isinstance(v, float) else v for k, v in d.items() if k != "kat"}  # noqa: E731
    return dict(viikko=viikko, alku=alku.isoformat(), loppu=loppu.isoformat(), valmis=viimeisin >= loppu,
                tiliote_pvm=viimeisin.isoformat(), luvut=pyor(vk), keskiarvo=pyor(ka) if ka else None,
                vertailuviikkoja=len(vertailu), kategoriat=kategoriat, muutokset=muutokset, teksti=" ".join(teksti))


def tulosta_viikko(v):
    if not v:
        return
    print(f"\nVIIKKOKATSAUS – viikko {v['viikko']}" + ("" if v["valmis"] else f" (tiliote vain {v['tiliote_pvm'][8:10]}.{v['tiliote_pvm'][5:7]}. asti)"))
    print("  " + v["teksti"])


# ---------------------------------------------------------------- vuoden sukanvarsi

def vuosikatsaus(rivit, meta, aset, nyt_kk, tilconf=None):
    """Vuoden sukanvarsi: kuluvan vuoden täydet kuukaudet (ennen nyt_kk:ta) koottuna. Tammikuussa, kun
    täysiä kuukausia ei vielä ole, näytetään edellinen vuosi. Palauttaa None, jos tiliotteita ei ole."""
    tilconf = tilconf or {}
    vuosi = int(nyt_kk[:4])
    kuut_kaikki = sorted({r["kk"] for r in rivit})
    taydet = [k for k in kuut_kaikki if k < nyt_kk and int(k[:4]) == vuosi]
    if not taydet:
        vuosi -= 1
        taydet = [k for k in kuut_kaikki if k < nyt_kk and int(k[:4]) == vuosi]
    if not taydet:
        return None
    tavoite = aset["saastotavoite"]
    kiinteat = set(aset["kiinteat"])
    kuukaudet, putki, pisin = [], 0, 0
    for k in taydet:
        s = defaultdict(float)
        muuttuvat = 0.0
        for r in rivit:
            if r["kk"] == k:
                s[r["type"]] += r["amt"]
                if (r["type"] == "Meno" and r["cat"] not in kiinteat
                        and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen"):
                    muuttuvat -= r["amt"]
        tulos = s["Tulo"] + s["Meno"] + s["Palautus"]
        ok = tulos >= tavoite - 0.005
        putki = putki + 1 if ok else 0
        pisin = max(pisin, putki)
        kuukaudet.append(dict(kk=k, nimi=kk_nimi(k), tulos=round(tulos, 2), tulot=round(s["Tulo"], 2), sijoitettu=round(-s["Sijoitus"], 2),
                              laina=round(s["Luotto"], 2), muuttuvat=round(muuttuvat, 2), tavoite_ok=ok))
    # perutut tilaukset: viimeisin veloitus ennen perumista × kuukaudet perumisesta tähän päivään (tänä vuonna)
    perutut = []
    for nimi, c in tilconf.items():
        if c.get("tila", "").lower() != "peruttu" or not c.get("pvm"):
            continue
        kaikki = [r for r in rivit if r["type"] == "Meno" and r["merch"].lower() == nimi]
        veloitukset = sorted((r for r in kaikki if r["date"] <= c["pvm"]), key=lambda r: r["date"])
        if not veloitukset or any(r["date"] > c["pvm"] for r in kaikki):
            continue                     # ei veloituksia tai veloitettu perumisen jälkeen: säästöä ei synny
        # säästetyt veloitukset: perumiskuukausi, jos peruttiin ennen veloituspäivää, ja sen jälkeiset täydet
        # kuukaudet ennen kuluvaa kuukautta – vain tämän vuoden puolelta
        paiva = veloitukset[-1]["date"].day
        kk_peruttu = c["pvm"].strftime("%Y-%m")
        eka = kk_peruttu if c["pvm"].day < paiva else _kk_lisaa(kk_peruttu, 1)
        kuukausia = sum(1 for i in range(max(0, _kk_vali(eka, nyt_kk)))
                        if int(_kk_lisaa(eka, i)[:4]) == vuosi)
        if kuukausia:
            summa = -veloitukset[-1]["amt"]
            perutut.append(dict(nimi=veloitukset[-1]["merch"], kk=round(summa, 2), kuukausia=kuukausia,
                                saastetty=round(summa * kuukausia, 2)))
    tulos = sum(x["tulos"] for x in kuukaudet)
    sij = sum(x["sijoitettu"] for x in kuukaudet)
    laina = sum(x["laina"] for x in kuukaudet)
    paras = max(kuukaudet, key=lambda x: x["tulos"])
    return dict(vuosi=vuosi, kuukausia=len(kuukaudet), kuukaudet=kuukaudet, tavoite=tavoite,
                saastetty=round(tulos, 2), sijoitettu=round(sij, 2), omista=round(sij - laina, 2), laina=round(laina, 2),
                saastoaste=(round(tulos / sum(x["tulot"] for x in kuukaudet), 4)
                            if sum(x["tulot"] for x in kuukaudet) > 0 else None),
                tavoite_ok=sum(x["tavoite_ok"] for x in kuukaudet), pisin_putki=pisin, nykyinen_putki=putki,
                paras=dict(nimi=paras["nimi"], tulos=paras["tulos"]),
                keskiarvo=round(tulos / len(kuukaudet), 2), muuttuvat_ka=round(sum(x["muuttuvat"] for x in kuukaudet) / len(kuukaudet), 2),
                perutut=perutut, perutut_saastetty=round(sum(x["saastetty"] for x in perutut), 2))


def tulosta_vuosi(v):
    if not v:
        return
    print(f"\nVUODEN SUKANVARSI {v['vuosi']} ({v['kuukausia']} täyttä kuukautta)")
    print(f"  Säästetty (tulot − menot) {eur(v['saastetty'])}, keskimäärin {eur(v['keskiarvo'])}/kk"
          + (f", säästöaste {v['saastoaste'] * 100:.0f} %" if v.get("saastoaste") is not None else ""))
    print(f"  Sijoitettu {eur(v['sijoitettu'])}" + (f", omista tuloista {eur(v['omista'])}" if v["laina"] else ""))
    print(f"  Säästötavoite täyttyi {v['tavoite_ok']}/{v['kuukausia']} kuukautena, pisin putki {v['pisin_putki']} kk, "
          f"paras kuukausi {v['paras']['nimi'].split()[0].lower()} ({eur(v['paras']['tulos'])})")
    if v["perutut_saastetty"]:
        print(f"  Perutut tilaukset ovat säästäneet {eur(v['perutut_saastetty'])}")


# ---------------------------------------------------------------- kuun päätös

def _pyorista_alas(x, askel=5):
    return math.floor(x / askel) * askel if x > 0 else 0


def kuukausikatsaus(rivit, meta, aset, nyt_kk):
    """Edellisen kuukauden päätös: tulos vs. säästötavoite, mihin rahat menivät verrattuna aiempaan,
    paljonko sijoitettiin ja ehdotus käyttötilille jääneen ylijäämän sijoittamisesta.
    Palauttaa None, jos edellisestä kuukaudesta ei ole tiliotteita."""
    kk = _kk_lisaa(nyt_kk, -1)
    kuut = sorted({r["kk"] for r in rivit})
    if kk not in kuut:
        return None
    y, m = map(int, kk.split("-"))
    loppu = datetime.date(y, m, calendar.monthrange(y, m)[1])
    viimeisin = max(r["kirj"] for r in rivit)
    kiinteat = set(aset["kiinteat"])

    def ryhma(kat):
        if meta.get(kat, {}).get("ryhma") == "Kertaluonteinen":
            return "Kertaluonteinen"
        return "Kiinteä" if kat in kiinteat else "Muuttuva"

    def summat(k):
        s = defaultdict(float)
        for r in rivit:
            if r["kk"] == k:
                s[r["type"]] += r["amt"]
        tulos = s["Tulo"] + s["Meno"] + s["Palautus"]
        return s, tulos

    def menot(k):
        d = defaultdict(float)
        for r in rivit:
            if r["kk"] == k and r["type"] == "Meno":
                d[r["cat"]] -= r["amt"]
        return d

    s, tulos = summat(kk)
    tavoite = aset["saastotavoite"]
    sijoitettu = -s["Sijoitus"]
    aiemmat = [k for k in kuut if k < kk][-3:]
    nyt = menot(kk)
    vrt = defaultdict(float)
    for k in aiemmat:
        for kat, v in menot(k).items():
            vrt[kat] += v / len(aiemmat)
    muutokset = sorted(((kat, round(nyt.get(kat, 0.0), 2), round(vrt.get(kat, 0.0), 2), round(nyt.get(kat, 0.0) - vrt.get(kat, 0.0), 2),
                         ryhma(kat)) for kat in set(nyt) | set(vrt)), key=lambda x: -abs(x[3]))
    muutokset = [x for x in muutokset if abs(x[3]) >= 10] if aiemmat else []
    muuttuvat = sum(v for kat, v in nyt.items() if ryhma(kat) == "Muuttuva")
    muuttuvat_vrt = sum(v for kat, v in vrt.items() if ryhma(kat) == "Muuttuva") if aiemmat else None
    # säästöputki: peräkkäiset kuukaudet (tämä mukaan lukien), joiden tulos ≥ säästötavoite
    putki = 0
    for k in reversed([k for k in kuut if k <= kk]):
        if summat(k)[1] < tavoite - 0.005:
            break
        putki += 1
    jai_tilille = tulos - sijoitettu    # kuukauden tuloksesta sijoittamatta jäänyt osa
    return dict(kk=kk, nimi=kk_nimi(kk), valmis=viimeisin >= loppu, tiliote_pvm=viimeisin.isoformat(),
                tulot=round(s["Tulo"], 2), menot=round(-s["Meno"], 2), palautukset=round(s["Palautus"], 2),
                tulos=round(tulos, 2), tavoite=tavoite, ero=round(tulos - tavoite, 2), tavoite_ok=tulos >= tavoite - 0.005,
                saastoaste=round(tulos / s["Tulo"], 4) if s["Tulo"] > 0 else None,      # osuus tuloista, joka jäi säästöön
                sijoitettu=round(sijoitettu, 2), laina=round(s["Luotto"], 2), jai_tilille=round(jai_tilille, 2),
                ehdotus=_pyorista_alas(jai_tilille), putki=putki, vertailukuukausia=len(aiemmat),
                muuttuvat=round(muuttuvat, 2), muuttuvat_vrt=round(muuttuvat_vrt, 2) if muuttuvat_vrt is not None else None,
                kasvoi=[x for x in muutokset if x[3] > 0][:3], laski=[x for x in muutokset if x[3] < 0][:3])


def tulosta_katsaus(k):
    if not k or not k["valmis"]:
        return
    print(f"\nKUUN PÄÄTÖS – {k['nimi']}")
    print(f"  Tulos {eur(k['tulos'])} (tavoite {eur(k['tavoite'])}): "
          + ("tavoite täyttyi" if k["tavoite_ok"] else f"jäi {eur(-k['ero'])} tavoitteesta")
          + (f", säästöputki {k['putki']} kk" if k["putki"] else ""))
    print(f"  Sijoitettu {eur(k['sijoitettu'])}, sijoittamatta jäi {eur(k['jai_tilille'])}"
          + (f"  -> ehdotus: siirrä {eur(k['ehdotus'])} sijoituksiin" if k["ehdotus"] else ""))
    for x in k["kasvoi"]:
        print(f"    + {x[0][:30].ljust(30)} {eur(x[1]).rjust(8)}  ({'+' if x[3] > 0 else ''}{eur(x[3])} vs. keskiarvo)")
    for x in k["laski"]:
        print(f"    − {x[0][:30].ljust(30)} {eur(x[1]).rjust(8)}  ({eur(x[3])} vs. keskiarvo)")


# ---------------------------------------------------------------- analyysi (puhelimen Analyysi-välilehti)

OSUVUUS_PAIVAT = (7, 14, 21, 28)   # ennustehistoriasta poimittavat kuukauden päivät (kuten jälkitesti)
OSUVUUS_ETAISYYS = 3               # rivi kelpaa päivän edustajaksi enintään näin monen päivän päästä


def _snt(x):
    """Pyöristys senttiin; -0.0 -> 0.0, jotta JSON pysyy siistinä."""
    return round(x, 2) + 0.0


def _hajonta(x):
    """Otoksen keskihajonta fsumilla (statistics-moduulin tulos voi poiketa Python-versioittain viimeisessä bitissä)."""
    n = len(x)
    if n < 2:
        return 0.0
    ka_ = math.fsum(x) / n
    return math.sqrt(math.fsum((v - ka_) ** 2 for v in x) / (n - 1))


def _kuun_loppu(kk):
    y, m = map(int, kk.split("-"))
    return datetime.date(y, m, calendar.monthrange(y, m)[1])


def _kk_luvut(rr, meta, kiinteat):
    """Yhden kuukauden luvut tiliotteen riveistä (sama määritelmä kuin Yleiskatsaus ja vuosikatsaus)."""
    tyypit, kat = defaultdict(list), defaultdict(list)
    for r in rr:
        tyypit[r["type"]].append(r["amt"])
        if r["type"] == "Meno":
            kat[r["cat"]].append(-r["amt"])
    tulot, menot = math.fsum(tyypit["Tulo"]), -math.fsum(tyypit["Meno"])
    palautukset = math.fsum(tyypit["Palautus"])
    tulos = math.fsum(tyypit["Tulo"] + tyypit["Meno"] + tyypit["Palautus"])

    def ryhma(k):
        if meta.get(k, {}).get("ryhma") == "Kertaluonteinen":
            return "Kertaluonteinen"
        return "Kiinteä" if k in kiinteat else "Muuttuva"

    kategoriat = sorted(([k, _snt(math.fsum(v)), ryhma(k)] for k, v in kat.items() if abs(math.fsum(v)) >= 0.005),
                        key=lambda x: (-x[1], x[0]))
    return dict(tulot=_snt(tulot), menot=_snt(menot), palautukset=_snt(palautukset), tulos=_snt(tulos),
                sijoitettu=_snt(-math.fsum(tyypit["Sijoitus"])), laina=_snt(math.fsum(tyypit["Luotto"])),
                saastoaste=round(tulos / tulot, 4) if tulot > 0 else None, kategoriat=kategoriat)


def _kuukausi_tiedot(rr, aiemmat):
    """15 suurinta ostoa, 15 kauppaa ja kategorioiden keskiarvo aiemmista (enintään 3) kuukaudesta."""
    menot = [r for r in rr if r["type"] == "Meno"]
    suurimmat = sorted((r for r in menot if r["amt"] < 0), key=lambda r: (r["amt"], r["date"], r["merch"]))[:15]
    kaupat = defaultdict(list)
    for r in menot:
        kaupat[r["merch"]].append(-r["amt"])
    kaupat = sorted(([n, _snt(math.fsum(v)), len(v)] for n, v in kaupat.items() if math.fsum(v) >= 0.005),
                    key=lambda x: (-x[1], x[0]))[:15]
    ka_kat = defaultdict(list)
    for luvut in aiemmat:
        for k, s, _ in luvut["kategoriat"]:
            ka_kat[k].append(s)
    return dict(suurimmat=[[r["date"].isoformat(), r["merch"], _snt(-r["amt"]), r["cat"]] for r in suurimmat],
                kaupat=kaupat,
                keskiarvo_kategoriat={k: _snt(math.fsum(v) / len(aiemmat)) for k, v in sorted(ka_kat.items())})


def _vuosi_ennuste(kuukaudet, aset, vuosi, enn, vuosimenot):
    """Kuluvan vuoden arvio: valmiit kuukaudet + tiliotteen keskeneräisen kuukauden ennuste + tulevat kuukaudet
    tavallisena kuukautena (enintään 6 viimeisimmän valmiin kuukauden mediaani) vuosimenoilla korjattuna."""
    valmiit = [x for x in kuukaudet if x["valmis"]]
    toteutunut = math.fsum(x["tulos"] for x in valmiit if int(x["kk"][:4]) == vuosi)
    kuluva = None
    if enn and not enn["valmis"] and int(enn["kk"][:4]) == vuosi:
        kuluva = dict(kk=enn["kk"], arvio=_snt(enn["tulos_enn"]), ala=_snt(enn["tulos_ala"]), yla=_snt(enn["tulos_yla"]))
    # tulevat alkavat keskeneräisen (tai viimeisen valmiin) kuukauden jälkeen, aikaisintaan tammikuusta
    viimeisin = max([x["kk"] for x in valmiit] + ([enn["kk"]] if enn and not enn["valmis"] else []), default=None)
    alku = _kk_lisaa(viimeisin, 1) if viimeisin else f"{vuosi}-01"
    alku = max(alku, f"{vuosi}-01")
    vertailu = [x["tulos"] for x in valmiit[-6:]]
    if vertailu:
        tavallinen = _mediaani(vertailu)
        peruste = f"Tavallinen kuukausi {_eur_teksti(tavallinen)} (mediaani {len(vertailu)} kk:sta)"
    elif kuluva:
        tavallinen = kuluva["arvio"]
        peruste = f"Tavallinen kuukausi {_eur_teksti(tavallinen)} (kuluvan kuukauden ennuste)"
    else:
        tavallinen, peruste = 0.0, "Ei vielä valmiita kuukausia"
    budjetissa = aset.get("vuosimenot_budjettiin", True)
    tulevat, korjaukset = [], []
    k = alku
    while k <= f"{vuosi}-12":
        kk_nro = int(k[5:])
        korjaus = math.fsum((v["summa"] - v["summa"] / 12) if budjetissa else v["summa"]
                            for v in (vuosimenot or ()) if v.get("kk") == kk_nro)
        for v in (vuosimenot or ()):
            if v.get("kk") == kk_nro:
                korjaukset.append(f"{v['nimi']} ({KUUKAUDET[kk_nro - 1].lower()})")
        tulevat.append(dict(kk=k, arvio=_snt(tavallinen - korjaus)))
        k = _kk_lisaa(k, 1)
    if not tulevat:
        peruste = "Vuoden kaikki kuukaudet ovat tiliotteella"
    elif korjaukset:
        peruste += "; vuosimenot: " + ", ".join(korjaukset)
    arvio = math.fsum([toteutunut, kuluva["arvio"] if kuluva else 0.0] + [x["arvio"] for x in tulevat])
    ala = yla = None
    if len(valmiit) >= 3:
        vali = 1.28 * _hajonta(vertailu) * math.sqrt(len(tulevat))
        perus = math.fsum([toteutunut] + [x["arvio"] for x in tulevat])
        ala = _snt(perus + (kuluva["ala"] if kuluva else 0.0) - vali)
        yla = _snt(perus + (kuluva["yla"] if kuluva else 0.0) + vali)
    kuut = [x["kk"] for x in kuukaudet]
    eka = max(min(kuut), f"{vuosi}-01") if kuut else f"{vuosi}-01"
    kuukausia = _kk_vali(eka, f"{vuosi}-12") + 1 if eka <= f"{vuosi}-12" else 0
    return dict(vuosi=vuosi, toteutunut=_snt(toteutunut), kuluva=kuluva, tulevat=tulevat, arvio=_snt(arvio),
                ala=ala, yla=yla, tavoite=_snt(aset["saastotavoite"] * kuukausia), tavoite_kuukausia=kuukausia,
                peruste=peruste)


def _osuvuus(hist, kuukaudet):
    """Ennustehistoriasta valmiiden kuukausien 7./14./21./28. päivää lähimmät rivit (±3 pv) ja toteutunut tulos."""
    tulokset = {x["kk"]: x["tulos"] for x in kuukaudet if x["valmis"]}
    kk_rivit = defaultdict(list)
    for h in hist or ():
        kk = (h.get("kuukausi") or "").strip()
        ennuste, paiva = _luku(h.get("tulos_ennuste") or ""), _luku(h.get("paiva") or "")
        if kk in tulokset and ennuste is not None and paiva is not None:
            kk_rivit[kk].append(dict(kk=kk, paiva=int(paiva), tulos_ennuste=_snt(ennuste),
                                     tulos_ala=_luku(h.get("tulos_ala") or ""), tulos_yla=_luku(h.get("tulos_yla") or "")))
    historia, toteutuneet = [], {}
    for kk in sorted(kk_rivit):
        valitut = []
        for kohde in OSUVUUS_PAIVAT:
            ehdokkaat = [x for x in kk_rivit[kk] if abs(x["paiva"] - kohde) <= OSUVUUS_ETAISYYS]
            if ehdokkaat:
                x = min(ehdokkaat, key=lambda x: (abs(x["paiva"] - kohde), x["paiva"]))
                if all(v["paiva"] != x["paiva"] for v in valitut):
                    valitut.append(dict(x, kohde=kohde))
        for x in valitut:
            for a in ("tulos_ala", "tulos_yla"):
                x[a] = _snt(x[a]) if x[a] is not None else None
        if valitut:
            historia += valitut
            toteutuneet[kk] = tulokset[kk]
    return dict(historia=historia, toteutuneet=toteutuneet)


def analyysi(rivit, meta, aset, tilconf, nyt, enn=None, hist=None, vuosimenot=None):
    """Koko analyysi puhelimen Analyysi-välilehdelle tiliotteen riveistä (kuten Excel; ei pikakirjauksia).
    nyt = tämä päivä (date), enn = laske_ennuste (tiliotteen viimeisen kuukauden ennuste), hist = ennustehistoria.csv:n
    rivit, vuosimenot = lue_vuosimenot(). Puhdas funktio: ei lue eikä kirjoita tiedostoja. Ei rivejä -> None.

    Kuukausi on valmis, kun tiliotteen viimeisin kirjauspäivä on kuun viimeinen päivä tai myöhemmin (myöhemmän kuun
    rivit tarkoittavat samaa) tai kun ennuste pitää kuukautta päättyneenä (laske_ennuste: päivää ennen loppua), jotta
    vuoden arviosta ei putoa kuukautta."""
    if not rivit:
        return None
    kiinteat = set(aset["kiinteat"])
    viimeisin = max(r["kirj"] for r in rivit)
    kkt = sorted({r["kk"] for r in rivit})
    kk_rivit = defaultdict(list)
    for r in rivit:
        kk_rivit[r["kk"]].append(r)
    kuukaudet, tiedot = [], {}
    for i, k in enumerate(kkt):
        luvut = _kk_luvut(kk_rivit[k], meta, kiinteat)
        valmis = viimeisin >= _kuun_loppu(k) or bool(enn and enn["kk"] == k and enn["valmis"])
        kuukaudet.append(dict(kk=k, nimi=kk_nimi(k), valmis=valmis, **luvut))
        tiedot[k] = _kuukausi_tiedot(kk_rivit[k], kuukaudet[max(0, i - 3):i])
    # sijoitukset palveluittain
    sij, sij_kk = defaultdict(list), defaultdict(lambda: defaultdict(list))
    for r in rivit:
        if r["type"] == "Sijoitus":
            sij[r["merch"]].append(-r["amt"])
            sij_kk[r["kk"]][r["merch"]].append(-r["amt"])
    palvelut = sorted(sij, key=lambda n: (-math.fsum(sij[n]), n))
    yhteensa = math.fsum(math.fsum(v) for v in sij.values())
    laina = math.fsum(r["amt"] for r in rivit if r["type"] == "Luotto")
    sijoitukset = dict(palvelut=palvelut,
                       kuukaudet=[dict(kk=x["kk"], palvelut={n: _snt(math.fsum(v)) for n, v in sij_kk[x["kk"]].items()},
                                       laina=x["laina"]) for x in kuukaudet],
                       yhteensa=_snt(yhteensa), laina=_snt(laina), omista=_snt(yhteensa - laina))
    # tilaukset (sama päättely kuin Excelin Tilaukset-välilehdellä)
    tilrivit = [dict(r, mon=kk_nimi(r["kk"])) for r in rivit if r["type"] == "Meno" and r["cat"] == TILAUSKATEGORIA]
    tilaukset = [dict(nimi=t["nimi"], tila=t["tila"], taso=t["taso"], kk_kulu=_snt(t["kk_kulu"]),
                      viimeisin=t["vika_pvm"].isoformat() if t["vika_pvm"] else None, huomio=t["huomio"],
                      yhteensa=_snt(math.fsum(t["kk"].values())))
                 for t in tilausdata(tilrivit, [kk_nimi(k) for k in kkt], tilconf or {}, enn)]
    jarj = sorted(range(len(rivit)), key=lambda i: (rivit[i]["date"], rivit[i]["kirj"], i), reverse=True)
    # [maksupäivä, summa, kauppa, kategoria, tyyppi, tunnistamaton, saaja tiliotteella (menoille; ostoksen siirto ja
    # hakusanan osumat), kuukausi vain, jos se poikkeaa maksupäivän kuukaudesta (ensimmäistä kuukautta edeltävät rivit)]
    tapahtumat = [[r["date"].isoformat(), _snt(r["amt"]), r["merch"], r["cat"], r["type"], 1 if r["cat"] in TUNTEMATTOMAT else 0,
                   r["payee"] if r["amt"] < 0 else ""] + ([r["kk"]] if r["kk"] != r["date"].strftime("%Y-%m") else [])
                  for r in (rivit[i] for i in jarj)]
    return dict(vuodet=sorted({int(k[:4]) for k in kkt}), kuukaudet=kuukaudet,
                vuosi_ennuste=_vuosi_ennuste(kuukaudet, aset, nyt.year, enn, vuosimenot),
                kuukausi_tiedot=tiedot, sijoitukset=sijoitukset, tilaukset=tilaukset, tapahtumat=tapahtumat,
                osuvuus=_osuvuus(hist, kuukaudet), tiliote_pvm=viimeisin.isoformat())


# ---------------------------------------------------------------- kategoriarajat

def lue_rajat():
    """rajat.csv: kategoria;raja;huomio  (kuukausiraja euroina muuttuville menoille)."""
    if not os.path.exists(os.path.join(KANSIO, "rajat.csv")):
        return {}
    out = {}
    for r in lue_asetus("rajat.csv"):
        try:
            raja = float((r.get("raja") or "").replace(",", ".").replace(" ", ""))
        except ValueError:
            continue
        if r.get("kategoria") and raja > 0:
            out[r["kategoria"]] = raja
    return out


VAROITUSRAJA = 0.8   # varoitus, kun rajasta on käytetty 80 %


def rajatilanne(kk_kat, rajat, paiva, dim):
    """Kategoriarajojen tilanne tässä kuussa. kk_kat = {kategoria: käytetty} (pankki + pikakirjaukset),
    paiva = kuluva päivä (1..dim). Sama laskenta on puhelimessa (index.html: rajatilanne)."""
    out = []
    for kat, raja in rajat.items():
        k = round(kk_kat.get(kat, 0.0), 2)
        tahti = k / paiva * dim if paiva else 0.0
        jaljella = raja - k
        if k > raja + 0.005:
            tila = "yli"
        elif k >= VAROITUSRAJA * raja or (paiva >= 5 and tahti > raja * 1.05):
            tila = "varoitus"
        else:
            tila = "ok"
        out.append(dict(kategoria=kat, raja=raja, kaytetty=k, osuus=k / raja, jaljella=round(jaljella, 2),
                        pv_jaljella=round(max(0.0, jaljella) / (dim - paiva + 1), 2), tahti=round(tahti, 2), tila=tila))
    jarj = {"yli": 0, "varoitus": 1, "ok": 2}
    out.sort(key=lambda x: (jarj[x["tila"]], -x["osuus"]))
    return out


def rajaehdotukset(rivit, meta, aset, nyt_kk, n=3):
    """Ehdotus rajoiksi: muuttuvien menojen keskiarvo kolmelta edelliseltä täydeltä kuukaudelta, 10 % pienempänä,
    pyöristettynä 5 euroon. Palauttaa [(kategoria, keskiarvo, ehdotus)] suurimmasta alkaen."""
    kiinteat = set(aset["kiinteat"])
    kuut = sorted({r["kk"] for r in rivit if r["kk"] < nyt_kk})[-n:]
    if not kuut:
        return []
    s = defaultdict(float)
    for r in rivit:
        if (r["kk"] in kuut and r["type"] == "Meno" and r["cat"] not in kiinteat
                and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen"):
            s[r["cat"]] -= r["amt"] / len(kuut)
    return [(k, round(v, 2), max(5, round(v * 0.9 / 5) * 5)) for k, v in sorted(s.items(), key=lambda kv: -kv[1]) if v >= 20]


def rajat_paatteelle(rivit, meta, aset, enn):
    rajat = lue_rajat()
    if not rajat or enn["valmis"]:
        return []
    kiinteat = set(aset["kiinteat"])
    kk_kat = defaultdict(float)
    for r in rivit:
        if (r["kk"] == enn["kk"] and r["type"] == "Meno" and r["cat"] not in kiinteat
                and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen"):
            kk_kat[r["cat"]] -= r["amt"]
    return rajatilanne(kk_kat, rajat, enn["paiva"], enn["dim"])


def tulosta_rajat(rt):
    if not rt:
        return
    print("\nKATEGORIARAJAT (tiliotteiden mukaan)")
    for x in rt:
        mk = {"yli": "!!", "varoitus": "! ", "ok": "  "}[x["tila"]]
        print(f" {mk} {x['kategoria'][:28].ljust(28)} {eur(x['kaytetty']).rjust(7)} / {eur(x['raja'])}"
              + (f"   ylitys {eur(-x['jaljella'])}" if x["tila"] == "yli" else f"   jäljellä {eur(x['pv_jaljella'])}/pv")
              + (f", tahdilla {eur(x['tahti'])}" if x["tila"] == "varoitus" else ""))


# ---------------------------------------------------------------- rahavuodot

def _mediaani(x):
    x = sorted(x)
    n = len(x)
    return (x[n // 2] if n % 2 else (x[n // 2 - 1] + x[n // 2]) / 2) if n else 0.0


def vuototarkistus(rivit, meta, aset, tilconf=None, paivia=45):
    """Pienet rahavuodot tiliotteista:
    - uudet: toistuvat kuukausiveloitukset (sama kauppias, yksi samansuuruinen veloitus kuussa vähintään 2 kk peräkkäin),
      joita ei seurata tilauksena eikä kiinteänä menona
    - korotukset: toistuvan veloituksen hinta noussut (myös tilaukset, vuokra ja puhelin)
    - poikkeavat: viimeisten `paivia` päivän ostot, jotka ovat selvästi tavallista suurempia samalta kauppiaalta
      tai samassa kategoriassa (muuttuvat menot)."""
    tilconf = tilconf or {}
    menot = [r for r in rivit if r["type"] == "Meno" and r["amt"] < 0]
    if not menot:
        return dict(uudet=[], korotukset=[], poikkeavat=[], vuosimaksut=[], lkm=0)
    viimeisin = max(r["kirj"] for r in rivit)
    raja_pvm = viimeisin - datetime.timedelta(days=paivia)
    kiinteat = set(aset.get("kiinteat", []))
    kk_kaikki = sorted({r["kk"] for r in rivit})
    kauppias = defaultdict(lambda: defaultdict(list))
    for r in menot:
        kauppias[r["merch"]][r["kk"]].append(r)

    def kerran_kuussa(kuut):
        """Peräkkäiset kuukaudet lopusta alkaen, joissa kauppiaalta on täsmälleen yksi veloitus."""
        sarja = []
        for k in reversed(kk_kaikki):
            v = kuut.get(k, [])
            if len(v) != 1:
                if sarja or k != kk_kaikki[-1]:   # kesken oleva viimeisin kuukausi saa vielä puuttua
                    break
                continue
            sarja.append(v[0])
        return list(reversed(sarja))

    uudet, korotukset = [], []
    for nimi, kuut in kauppias.items():
        if any(len(v) > 2 for v in kuut.values()):
            continue                                   # useita ostoja kuussa: tavallista ostamista, ei veloitus
        sarja = kerran_kuussa(kuut)
        if len(sarja) < 2:
            continue
        summat = [-r["amt"] for r in sarja]
        kat = sarja[-1]["cat"]
        # hinnankorotus: viimeisin vs. edellinen, kun aiemmat ovat olleet samat
        ed, vika = summat[-2], summat[-1]
        if vika - ed > max(0.5, 0.02 * ed) and sarja[-1]["kirj"] >= raja_pvm:
            korotukset.append(dict(nimi=nimi, kategoria=kat, ennen=round(ed, 2), nyt=round(vika, 2),
                                   kk_lisa=round(vika - ed, 2), vuosi_lisa=round(12 * (vika - ed), 2),
                                   pvm=sarja[-1]["date"].isoformat()))
        # uusi toistuva veloitus: samansuuruinen joka kuukausi, ei seurannassa
        tasainen = max(summat) - min(summat) <= max(1.0, 0.05 * max(summat))
        seurattu = kat == TILAUSKATEGORIA or kat in kiinteat or nimi.lower() in tilconf
        if tasainen and not seurattu and meta.get(kat, {}).get("ryhma") != "Kertaluonteinen" and sarja[-1]["kirj"] >= raja_pvm:
            uudet.append(dict(nimi=nimi, kategoria=kat, summa=round(summat[-1], 2), kuukausia=len(sarja),
                              vuodessa=round(12 * summat[-1], 2), ensimmainen=sarja[0]["date"].isoformat()))
    # poikkeavat ostot (muuttuvat menot)
    def muuttuva(r):
        return r["cat"] not in kiinteat and r["cat"] != TILAUSKATEGORIA and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen"
    poikkeavat = []
    for r in sorted(menot, key=lambda r: r["date"]):
        if r["date"] < raja_pvm or not muuttuva(r):
            continue
        summa = -r["amt"]
        aiemmat_k = [-x["amt"] for x in menot if x["merch"] == r["merch"] and x["date"] < r["date"]]
        aiemmat_c = [-x["amt"] for x in menot if x["cat"] == r["cat"] and x["date"] < r["date"]]
        syy = None
        # selvästi suurempi kuin tavallisesti JA suurempi kuin mikään aiempi (tavallinen vaihtelu ei riitä)
        if (len(aiemmat_k) >= 4 and summa > max(2.5 * _mediaani(aiemmat_k), 1.5 * max(aiemmat_k))
                and summa - _mediaani(aiemmat_k) > 25):
            syy = f"tavallisesti {_mediaani(aiemmat_k):.0f} € ({r['merch']})"
        elif (len(aiemmat_c) >= 10 and summa > max(3 * _mediaani(aiemmat_c), 1.3 * sorted(aiemmat_c)[int(0.9 * (len(aiemmat_c) - 1))])
              and summa > 50):
            syy = f"kategoriassa tavallisesti {_mediaani(aiemmat_c):.0f} €"
        if syy:
            poikkeavat.append(dict(nimi=r["merch"], kategoria=r["cat"], summa=round(summa, 2), pvm=r["date"].isoformat(),
                                   tavallinen=round(_mediaani(aiemmat_k if "(" in syy else aiemmat_c), 2), syy=syy))
    poikkeavat = sorted(poikkeavat, key=lambda x: -x["summa"])[:5]
    uudet.sort(key=lambda x: -x["summa"])
    korotukset.sort(key=lambda x: -x["kk_lisa"])
    vuosimaksut = vuosimaksut_tulossa(menot, tilconf, viimeisin)
    return dict(uudet=uudet, korotukset=korotukset, poikkeavat=poikkeavat, vuosimaksut=vuosimaksut,
                lkm=len(uudet) + len(korotukset) + len(poikkeavat) + len(vuosimaksut))


def vuosimaksut_tulossa(menot, tilconf, tanaan, ennakko=35):
    """Kerran vuodessa veloittavat palvelut, joiden seuraava maksu on tulossa `ennakko` päivän sisällä:
    - varma: kauppiaalta kaksi viimeisintä veloitusta 330–400 päivän välein, summat ±15 %
    - mahdollinen: tilauskategorian tai tilaukset.csv:n palvelu, jolta on yksi ainoa veloitus 330–365 päivää sitten.
    Perutuiksi merkittyjä ei muistuteta."""
    perutut = {k for k, c in (tilconf or {}).items() if c.get("tila", "").lower() == "peruttu"}
    kauppiaat = defaultdict(list)
    for r in menot:
        kauppiaat[r["merch"]].append(r)
    out = []
    for nimi, lista in kauppiaat.items():
        if not nimi or nimi.lower() in perutut:
            continue
        lista = sorted(lista, key=lambda r: r["date"])
        vika = lista[-1]
        if len(lista) >= 2:
            vali = (vika["date"] - lista[-2]["date"]).days
            sama = abs(vika["amt"] - lista[-2]["amt"]) <= 0.15 * abs(lista[-2]["amt"])
            varma = 330 <= vali <= 400 and sama
        else:
            varma = False
        mahdollinen = (len(lista) == 1 and -vika["amt"] >= 10
                       and (vika["cat"] == TILAUSKATEGORIA or nimi.lower() in (tilconf or {})))
        if not (varma or mahdollinen):
            continue
        seuraava = vika["date"] + datetime.timedelta(days=365)
        paivia = (seuraava - tanaan).days
        if -5 <= paivia <= ennakko:
            out.append(dict(nimi=nimi, summa=round(-vika["amt"], 2), pvm=seuraava.isoformat(), paivia=paivia,
                            edellinen=vika["date"].isoformat(), varma=varma))
    return sorted(out, key=lambda x: x["paivia"])


def tulosta_vuodot(v):
    if not v or not v["lkm"]:
        return
    print("\nRAHAVUODOT – tarkista")
    for x in v["korotukset"]:
        print(f"  Hinta nousi: {x['nimi'][:24].ljust(24)} {eur(x['ennen'])} → {eur(x['nyt'])}  (+{eur(x['vuosi_lisa'])}/v)")
    for x in v["uudet"]:
        print(f"  Toistuva veloitus: {x['nimi'][:20].ljust(20)} {eur(x['summa'])}/kk, {x['kuukausia']} kk  ({eur(x['vuodessa'])}/v) – ei seurannassa")
    for x in v["poikkeavat"]:
        print(f"  Poikkeava osto: {x['pvm'][8:10]}.{x['pvm'][5:7]}. {x['nimi'][:22].ljust(22)} {eur(x['summa'])}  ({x['syy']})")


def vuodot_exceliin(tl, r, v):
    """Rahavuodot Tilaukset-välilehdelle (havainnot ovat ohjelman päätelmiä, siksi arvoina)."""
    put(tl, r, 1, "Rahavuodot – tarkista", font=Font(name=F, bold=True, size=12)); r += 1
    if not v["lkm"]:
        put(tl, r, 1, "Ei uusia toistuvia veloituksia, hinnankorotuksia tai poikkeavia ostoja.", font=NOTE)
        return r + 1
    hdr(tl, r, ["Havainto", "Kauppias", "Päivä", "Summa (€)", "Huomio"]); r += 1
    for x in v["korotukset"]:
        for c, val in enumerate(["Hinta nousi", x["nimi"], datetime.date.fromisoformat(x["pvm"]), x["nyt"],
                                 f"ennen {x['ennen']:.2f} €, +{x['vuosi_lisa']:.2f} € vuodessa"], 1):
            put(tl, r, c, val, "dd.mm.yyyy" if c == 3 else (EUR if c == 4 else None))
        r += 1
    for x in v["uudet"]:
        for c, val in enumerate(["Toistuva veloitus, ei seurannassa", x["nimi"], datetime.date.fromisoformat(x["ensimmainen"]),
                                 x["summa"], f"{x['kuukausia']} kk peräkkäin, {x['vuodessa']:.2f} € vuodessa ({x['kategoria']})"], 1):
            put(tl, r, c, val, "dd.mm.yyyy" if c == 3 else (EUR if c == 4 else None))
        r += 1
    for x in v["poikkeavat"]:
        for c, val in enumerate(["Poikkeava osto", x["nimi"], datetime.date.fromisoformat(x["pvm"]), x["summa"], x["syy"]], 1):
            put(tl, r, c, val, "dd.mm.yyyy" if c == 3 else (EUR if c == 4 else None))
        r += 1
    put(tl, r, 1, "Tuttu toistuva veloitus? Lisää se tilaukset.csv:hen (tila Aktiivinen), niin sitä ei näytetä uutena.", font=NOTE)
    return r + 1


# ---------------------------------------------------------------- rullaava ennuste

def odotetut_tulot(rivit, aset, pohja, saadut):
    """Tulot, joita odotetaan vielä tässä kuussa: (maksaja, kategoria, summa).
    Toistuvat tulot (palkka, opintotuki) edellisen kuun mukaan; tuntipalkkaisen työn palkka tunneista,
    jos asetukset.csv:ssä on tunnit_kuussa ja tuntipalkka."""
    edm = OrderedDict()
    for r in rivit:
        if r["kk"] == pohja and r["type"] == "Tulo" and r["cat"] in aset["ennustetut_tulot"]:
            edm[(r["merch"], r["cat"])] = edm.get((r["merch"], r["cat"]), 0.0) + r["amt"]
    tp, h, vero = aset.get("tuntipalkka"), aset.get("tunnit_kuussa"), aset.get("veroprosentti", 0.0)
    maksaja = (aset.get("tuntipalkka_maksaja") or "").upper()
    tunti = tp * h * (1 - vero / 100) if tp and h is not None and maksaja else None
    selite = f"Palkka ({h:g} h × {tp:g} €, vero {vero:g} %)".replace(".", ",") if tunti is not None else ""
    out, tunti_mukana = [], False
    for (me, kat), sm in edm.items():
        if tunti is not None and maksaja in me.upper():
            tunti_mukana = True
            if me not in saadut and not any(maksaja in x.upper() for x in saadut):
                out.append((me, selite, tunti))
            continue
        if me not in saadut:
            out.append((me, kat, sm))
    if tunti is not None and not tunti_mukana and not any(maksaja in x.upper() for x in saadut):
        out.append((maksaja.title(), selite, tunti))
    return out


def muuttuvien_malli(rivit, meta, aset, cur, data_pvm, viive=3, sims=3000):
    """Ennustaa loppukuun muuttuvat menot kokonaisuutena.

    - Opetusaineisto: aiemmat päivät (asetus ennuste_kuukaudet rajaa viimeisiin kuukausiin) (muuttuvat menot yhteensä / päivä), matkapäivät pois
      (päivät, joilla on tunnisteella merkittyjä menoja, esim. matka).
    - Viikonpäivät: jokaiselle loppukuun päivälle arvotaan saman viikonpäivän toteutunut päivä historiasta.
    - Kirjausviive: tiliotteen viimeiset `viive` päivää ovat todennäköisesti vajaita; niille ennustetaan
      puuttuva osa (arvottu päivä − jo näkyvä summa).
    - Simulaatio toistetaan `sims` kertaa: keskiarvo on ennuste, 10. ja 90. persentiili vaihteluväli.
    """
    y, m = map(int, cur.split("-"))
    dim = calendar.monthrange(y, m)[1]
    kk_alku, kk_loppu = datetime.date(y, m, 1), datetime.date(y, m, dim)
    kiinteat = set(aset["kiinteat"])

    def muuttuva(r):
        return (r["type"] == "Meno" and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen"
                and r["cat"] not in kiinteat)

    # Yksittäiset suuret ostokset (yli kertaosto_raja, esim. harrastuksen kausimaksu) lasketaan toteutuneisiin,
    # mutta niitä ei käytetä opetusaineistona, jottei yksi iso ostos toistu ennusteessa joka kuukausi.
    raja = aset.get("kertaosto_raja") or 0
    paivat, opetus, katsum, matkapv = defaultdict(float), defaultdict(float), defaultdict(float), set()
    for r in rivit:
        if r["date"] > data_pvm:
            continue
        if r.get("tunniste") and r["amt"] < 0:
            matkapv.add(r["date"])
        if muuttuva(r) and not r.get("tunniste"):
            paivat[r["date"]] += -r["amt"]
            if not (raja and -r["amt"] > raja):
                opetus[r["date"]] += -r["amt"]
    opetus_loppu = data_pvm - datetime.timedelta(days=viive)
    eka = min(r["date"] for r in rivit)
    n_kk = aset.get("ennuste_kuukaudet")
    if n_kk:  # opetusaineistoksi vain viimeiset n_kk kuukautta (tuorein kulutustapa)
        eka = max(eka, opetus_loppu - datetime.timedelta(days=round(n_kk * 30.44)))
    pooli = defaultdict(list)
    d = eka
    while d <= opetus_loppu:
        if d not in matkapv:
            pooli[d.weekday()].append(opetus.get(d, 0.0))
        d += datetime.timedelta(days=1)
    for r in rivit:
        if muuttuva(r) and not r.get("tunniste") and eka <= r["date"] <= opetus_loppu and r["date"] not in matkapv:
            katsum[r["cat"]] += -r["amt"]
    toteutunut = sum(v for dd, v in paivat.items() if kk_alku <= dd <= kk_loppu)
    jaljella = []
    d = max(kk_alku, opetus_loppu + datetime.timedelta(days=1))
    while d <= kk_loppu:
        jaljella.append((d.weekday(), paivat.get(d, 0.0), d))
        d += datetime.timedelta(days=1)
    if not jaljella or not any(pooli.values()):
        return dict(toteutunut=toteutunut, loput=0.0, p10=0.0, p90=0.0, osuudet={}, opetuspaivia=0, polku=[])
    kaikki = [v for p in pooli.values() for v in p]
    for wd in range(7):
        if not pooli[wd]:
            pooli[wd] = kaikki
    rnd = random.Random(2026)
    tulokset = []
    kumul = [[] for _ in jaljella]        # jokaisen päivän kertymä kaikissa simulaatioissa (kaaviota varten)
    for _ in range(sims):
        s = 0.0
        for i, (wd, nakyy, _d) in enumerate(jaljella):
            p = pooli[wd]
            s += max(0.0, p[int(rnd.random() * len(p))] - nakyy)
            kumul[i].append(s)
        tulokset.append(s)
    tulokset.sort()
    polku = []
    for (wd, nakyy, dd), arvot in zip(jaljella, kumul):
        arvot.sort()
        n = len(arvot) - 1
        polku.append(dict(pvm=dd, keski=sum(arvot) / len(arvot), p10=arvot[int(0.1 * n)], p90=arvot[int(0.9 * n)]))
    q = lambda x: tulokset[int(x * (len(tulokset) - 1))]
    yht = sum(katsum.values()) or 1.0
    return dict(toteutunut=toteutunut, loput=sum(tulokset) / len(tulokset), p10=q(0.1), p90=q(0.9),
                osuudet={k: v / yht for k, v in katsum.items()}, opetuspaivia=sum(len(p) for p in pooli.values()),
                polku=polku)


def testaa_ennuste(rivit, meta, aset, paivat=(7, 14, 21, 28)):
    """Jälkitesti: mitä malli olisi ennustanut aiempien kuukausien eri päivinä, ja mitä todella toteutui."""
    if not rivit:
        return []
    data_pvm = max(r["kirj"] for r in rivit)
    eka = min(r["date"] for r in rivit)
    kiinteat = set(aset["kiinteat"])
    out = []
    for kk in sorted({r["kk"] for r in rivit}):
        y, m = map(int, kk.split("-"))
        dim = calendar.monthrange(y, m)[1]
        alku, loppu = datetime.date(y, m, 1), datetime.date(y, m, dim)
        if loppu + datetime.timedelta(days=2) > data_pvm or (alku - eka).days < 21:
            continue
        tod = sum(-r["amt"] for r in rivit if r["kk"] == kk and r["type"] == "Meno" and not r.get("tunniste")
                  and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen" and r["cat"] not in kiinteat)
        for pv in paivat:
            if pv >= dim:
                continue
            leikkaus = datetime.date(y, m, pv)
            osa = [r for r in rivit if r["kirj"] <= leikkaus]
            mm = muuttuvien_malli(osa, meta, aset, kk, leikkaus, sims=1500)
            enn = mm["toteutunut"] + mm["loput"]
            ala, yla = mm["toteutunut"] + mm["p10"], mm["toteutunut"] + mm["p90"]
            out.append(dict(kk=kk, nimi=kk_nimi(kk), paiva=pv, ennuste=enn, toteutunut=tod, virhe=enn - tod,
                            ala=ala, yla=yla, osui=ala <= tod <= yla))
    return out



def laske_ennuste(rivit, meta, tilconf, aset):
    """Ennustaa viimeisimmän kuukauden lopputuloksen tähänastisten tapahtumien perusteella.

    - Kiinteät menot (vuokra, puhelin, tilaukset): edellisen kuun veloitukset, joita ei vielä ole tullut.
    - Muuttuvat menot: päivätahti painotettuna historialla. Kuun alussa luotetaan enemmän
      aiempien kuukausien keskiarvoon, kuun lopussa tämän kuun omaan tahtiin.
    - Kertaluonteiset menot: vain toteutuneet.
    - Tulot: toistuvat tulot (palkka, opintotuki), jotka tulivat edellisessä kuussa mutta eivät vielä tässä.
    """
    kkt = sorted({r["kk"] for r in rivit})
    cur = kkt[-1]
    prev = kkt[-2] if len(kkt) > 1 else None
    hist = kkt[:-1][-3:]
    y, m = map(int, cur.split("-"))
    dim = calendar.monthrange(y, m)[1]
    cr = [r for r in rivit if r["kk"] == cur]
    # Tiliotteen tilannepäivä = viimeisin kirjauspäivä. Jos se on jo seuraavassa kuussa, kuukausi on päättynyt.
    data_pvm = max(r["kirj"] for r in rivit)
    kuun_loppu = datetime.date(y, m, dim)
    tilanne = min(data_pvm, kuun_loppu)
    paiva = tilanne.day
    valmis = data_pvm > kuun_loppu or paiva >= dim - 1
    jalj = 0 if valmis else dim - paiva
    # Kuukausi määräytyy ostopäivän mukaan, joten edellisen kuun lopun ostot eivät enää
    # sotke uuden kuun alkua. Päivätahti lasketaan kuun alusta tilannepäivään.
    tehollinen = paiva
    perutut = {k for k, c in tilconf.items() if c.get("tila", "").lower() == "peruttu"}
    kiinteat = set(aset["kiinteat"])

    def summa_kk(kk, typ, kat=None, merch=None):
        return sum(r["amt"] for r in rivit if r["kk"] == kk and r["type"] == typ
                   and (kat is None or r["cat"] == kat) and (merch is None or r["merch"] == merch))

    kategoriat = [k for k, mt in meta.items() if mt["tyyppi"] == "Meno"]
    kategoriat += sorted({r["cat"] for r in rivit if r["type"] == "Meno"} - set(kategoriat))
    menot, odotettavat = [], []
    for kat in kategoriat:
        act = -summa_kk(cur, "Meno", kat)
        ed = -summa_kk(prev, "Meno", kat) if prev else 0.0
        if meta.get(kat, {}).get("ryhma") == "Kertaluonteinen":
            ryhma = "Kertaluonteinen"
        elif kat in kiinteat:
            ryhma = "Kiinteä"
        else:
            ryhma = "Muuttuva"
        odot, peruste = 0.0, ""
        if valmis:
            peruste = "Kuukausi päättynyt"
        elif ryhma == "Kiinteä":
            nyt = {r["merch"] for r in cr if r["type"] == "Meno" and r["cat"] == kat}
            edm = OrderedDict()
            for r in rivit:
                if r["kk"] == prev and r["type"] == "Meno" and r["cat"] == kat:
                    edm[r["merch"]] = edm.get(r["merch"], 0.0) - r["amt"]
            for me, sm in edm.items():
                if me not in nyt and me.lower() not in perutut:
                    odot += sm
                    odotettavat.append(("Meno", me, kat, sm))
            peruste = "Edellisen kuun veloitukset, joita ei vielä tullut" if odot else "Kaikki odotetut veloitukset tulleet"
        elif ryhma == "Muuttuva":
            peruste = "ennuste"      # täytetään alla kokonaismallista
        else:
            peruste = "Vain toteutuneet (ei ennusteta)"
        if act or odot or ed or ryhma == "Muuttuva":
            menot.append(dict(kat=kat, ryhma=ryhma, act=act, odot=odot, ed=ed, peruste=peruste))
    malli = None
    if not valmis:
        malli = muuttuvien_malli(rivit, meta, aset, cur, data_pvm)
        for x in menot:
            if x["ryhma"] == "Muuttuva":
                osuus = malli["osuudet"].get(x["kat"], 0.0)
                x["odot"] = malli["loput"] * osuus
                x["peruste"] = f"{osuus * 100:.0f} % muuttuvien menojen kokonaisennusteesta".replace(".", ",")
    menot = [x for x in menot if x["act"] or x["odot"] or x["ed"]]
    act_tulo = summa_kk(cur, "Tulo")
    odot_tulo = 0.0
    if not valmis and prev:
        saadut = {r["merch"] for r in cr if r["type"] == "Tulo"}
        for me, kat, sm in odotetut_tulot(rivit, aset, prev, saadut):
            odot_tulo += sm
            odotettavat.append(("Tulo", me, kat, sm))
    palautukset = summa_kk(cur, "Palautus")
    menot_act = sum(x["act"] for x in menot)
    menot_enn = menot_act + sum(x["odot"] for x in menot)
    tulot_enn = act_tulo + odot_tulo
    tulos_enn = tulot_enn - menot_enn + palautukset
    kiinteat_odot = sum(x["odot"] for x in menot if x["ryhma"] == "Kiinteä")
    muuttuvat_odot = sum(x["odot"] for x in menot if x["ryhma"] == "Muuttuva")
    tavoite = aset["saastotavoite"]
    kaytettavissa = tulot_enn + palautukset - tavoite - menot_act - kiinteat_odot
    if malli:
        # vaihteluväli: muuttuvat menot 10. ja 90. persentiilissä, muut erät kuten ennusteessa
        tulos_ala = tulos_enn + muuttuvat_odot - malli["p90"]
        tulos_yla = tulos_enn + muuttuvat_odot - malli["p10"]
    else:
        tulos_ala = tulos_yla = tulos_enn
    return dict(kk=cur, nimi=kk_nimi(cur), prev=kk_nimi(prev) if prev else None, tilanne=tilanne, paiva=paiva,
                tehollinen=tehollinen, tulos_ala=tulos_ala, tulos_yla=tulos_yla, malli=malli,
                dim=dim, jalj=jalj, valmis=valmis, menot=menot, odotettavat=odotettavat,
                act_tulo=act_tulo, odot_tulo=odot_tulo, palautukset=palautukset, menot_act=menot_act,
                menot_enn=menot_enn, tulot_enn=tulot_enn, tulos_enn=tulos_enn, tavoite=tavoite,
                kaytettavissa=kaytettavissa, paivabudjetti=(kaytettavissa / jalj) if jalj else None,
                nykytahti=(muuttuvat_odot / jalj) if jalj else None,
                ed_tulos=(summa_kk(prev, "Tulo") + summa_kk(prev, "Meno") + summa_kk(prev, "Palautus")) if prev else None)


def laske_paivabudjetti(rivit, meta, tilconf, aset, enn):
    """Päiväbudjetti: paljonko muuttuviin menoihin (ruoka, ravintolat, liikenne...) voi käyttää päivässä,
    jotta kuun säästötavoite täyttyy. Jos viimeisin kuukausi on päättynyt, budjetti tehdään seuraavalle
    kuukaudelle edellisen kuun tulojen ja kiinteiden menojen perusteella."""
    kkt = sorted({r["kk"] for r in rivit})
    cur = kkt[-1]
    perutut = {k for k, c in tilconf.items() if c.get("tila", "").lower() == "peruttu"}
    kiinteat = set(aset["kiinteat"])

    def ryhma(kat):
        if meta.get(kat, {}).get("ryhma") == "Kertaluonteinen":
            return "Kertaluonteinen"
        return "Kiinteä" if kat in kiinteat else "Muuttuva"

    if enn["valmis"]:
        y, m = map(int, cur.split("-"))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        kohde, pohja, paiva = f"{y}-{m:02d}", cur, 0
    else:
        kohde, pohja, paiva = cur, (kkt[-2] if len(kkt) > 1 else None), enn["paiva"]
    dim = calendar.monthrange(*map(int, kohde.split("-")))[1]
    jalj = dim - paiva
    # tulot
    if aset.get("tulot_kuussa") is not None:
        tulot, tulo_peruste = aset["tulot_kuussa"], "asetukset.csv (tulot_kuussa)"
    elif enn["valmis"]:
        tulot = sum(sm for _, _, sm in odotetut_tulot(rivit, aset, pohja, set()))
        tulo_peruste = f"{kk_nimi(pohja)}: " + ", ".join(aset["ennustetut_tulot"]).lower() + (
            ", tuntipalkka tunneista" if aset.get("tunnit_kuussa") is not None and aset.get("tuntipalkka") else "")
    else:
        tulot, tulo_peruste = enn["tulot_enn"], "tähän mennessä saadut + vielä odotettavissa olevat"
    palautukset = 0.0 if enn["valmis"] else enn["palautukset"]
    # kiinteät ja kertaluonteiset
    if enn["valmis"]:
        kiinteat_menot = 0.0
        for r in rivit:
            if r["kk"] == pohja and r["type"] == "Meno" and ryhma(r["cat"]) == "Kiinteä" and r["merch"].lower() not in perutut:
                kiinteat_menot -= r["amt"]
        kerta, muuttuvat_nyt = 0.0, 0.0
    else:
        kiinteat_menot = sum(x["act"] + x["odot"] for x in enn["menot"] if x["ryhma"] == "Kiinteä")
        kerta = sum(x["act"] for x in enn["menot"] if x["ryhma"] == "Kertaluonteinen")
        muuttuvat_nyt = sum(x["act"] for x in enn["menot"] if x["ryhma"] == "Muuttuva")
    varaus = aset.get("varaus", 0.0)
    oik = budjettioikaisut(kohde, aset)       # vuosimenojen varaus ja usealle kuukaudelle jaetut ostot

    def kaytettavissa(tavoite):
        return tulot + palautukset - tavoite - kiinteat_menot - kerta - varaus - oik["yht"]

    tavoite = aset["saastotavoite"]
    koko = kaytettavissa(tavoite)
    pv_koko = koko / dim
    jaljella = koko - muuttuvat_nyt
    pv_jalj = jaljella / jalj if jalj else None
    sallittu_nyt = pv_koko * (0 if enn["valmis"] else enn["tehollinen"])
    # vertailu ja ehdotettu jako aiempien täysien kuukausien muuttuvista menoista
    taydet = [k for k in kkt if k != cur or enn["valmis"]][-3:]
    osuudet, yht = defaultdict(float), 0.0
    for r in rivit:
        if r["kk"] in taydet and r["type"] == "Meno" and ryhma(r["cat"]) == "Muuttuva":
            osuudet[r["cat"]] -= r["amt"]
            yht -= r["amt"]
    paivia = sum(calendar.monthrange(*map(int, k.split("-")))[1] for k in taydet) or 1
    ed_pv = yht / paivia
    jako = [(k, v / yht) for k, v in sorted(osuudet.items(), key=lambda kv: -kv[1]) if v > 0] if yht else []
    if jalj and paiva:
        skenaariot = [(t, (kaytettavissa(t) - muuttuvat_nyt) / jalj) for t in sorted({0.0, 100.0, tavoite})]
    else:
        skenaariot = [(t, kaytettavissa(t) / dim) for t in sorted({0.0, 100.0, tavoite})]
    paras_tulos = tavoite + (jaljella if paiva else koko)   # tulos, jos loppukuussa ei kuluisi muuttuviin menoihin mitään
    return dict(kohde=kohde, nimi=kk_nimi(kohde), pohja=kk_nimi(pohja) if pohja else None, paiva=paiva, dim=dim,
                jalj=jalj, alkamassa=enn["valmis"], tulot=tulot, tulo_peruste=tulo_peruste, palautukset=palautukset,
                kiinteat=kiinteat_menot, kerta=kerta, varaus=varaus, oikaisut=oik, tavoite=tavoite, koko=koko, pv_koko=pv_koko,
                muuttuvat_nyt=muuttuvat_nyt, jaljella=jaljella, pv_jalj=pv_jalj, sallittu_nyt=sallittu_nyt,
                ed_pv=ed_pv, paras_tulos=paras_tulos, taydet=[kk_nimi(k) for k in taydet], jako=jako, skenaariot=skenaariot)


HISTORIA = os.path.join(KANSIO, "ennustehistoria.csv")
HIST_KENTAT = ["kuukausi", "tilanne", "paiva", "menot_toteutunut", "menot_ennuste", "tulot_ennuste",
               "tulos_ennuste", "tulos_ala", "tulos_yla", "paivabudjetti", "tavoite", "ajettu"]


def paivita_historia(enn, pb):
    """Tallentaa jokaisen ajon ennusteen ja päiväbudjetin, jotta kehitystä voi seurata kuun aikana.
    Sama tiliotteen tilannepäivä korvaa aiemman rivin, joten saman päivän uudelleenajo ei tuplaa."""
    rivit = []
    if os.path.exists(HISTORIA):
        with open(HISTORIA, encoding="utf-8") as f:
            rivit = list(csv.DictReader(f, delimiter=";"))
    if pb["alkamassa"]:
        uusi = dict(kuukausi=pb["kohde"], tilanne=enn["tilanne"].isoformat(), paiva=0, menot_toteutunut=0,
                    menot_ennuste="", tulot_ennuste=round(pb["tulot"], 2), tulos_ennuste="",
                    paivabudjetti=round(pb["pv_koko"], 2), tavoite=pb["tavoite"])
    elif not enn["valmis"]:
        uusi = dict(kuukausi=enn["kk"], tilanne=enn["tilanne"].isoformat(), paiva=enn["paiva"],
                    menot_toteutunut=round(enn["menot_act"], 2), menot_ennuste=round(enn["menot_enn"], 2),
                    tulot_ennuste=round(enn["tulot_enn"], 2), tulos_ennuste=round(enn["tulos_enn"], 2),
                    tulos_ala=round(enn["tulos_ala"], 2), tulos_yla=round(enn["tulos_yla"], 2),
                    paivabudjetti=round(pb["pv_jalj"], 2) if pb["pv_jalj"] is not None else "", tavoite=pb["tavoite"])
    else:
        uusi = None
    if uusi:
        uusi["ajettu"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        rivit = [r for r in rivit if not (r["kuukausi"] == uusi["kuukausi"] and r["tilanne"] == uusi["tilanne"])]
        rivit.append({k: str(v) for k, v in uusi.items()})
        rivit.sort(key=lambda r: (r["kuukausi"], r["tilanne"]))
        try:
            with open(HISTORIA, "w", encoding="utf-8", newline="") as f:
                w = csv.DictWriter(f, fieldnames=HIST_KENTAT, delimiter=";", restval="", extrasaction="ignore")
                w.writeheader(); w.writerows(rivit)
        except OSError:
            pass
    return rivit


def lue_kauppiaat():
    if not os.path.exists(os.path.join(KANSIO, "kauppiaat.csv")):
        return []
    return [(r["hakusana"].upper(), r["nimi"]) for r in lue_asetus("kauppiaat.csv")]


# ---------------------------------------------------------------- tiliotteiden luku

KENTAT = ["Kirjauspäivä", "Maksupäivä", "Summa", "Tapahtumalaji", "Maksaja", "Saajan nimi", "Viesti"]


def pvm(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    return datetime.datetime.strptime(str(v).strip(), "%d.%m.%Y").date()


def summa(v):
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace("+", "").replace("\xa0", "").replace(" ", "").replace(",", "."))


def lue_tiedosto(polku):
    """Palauttaa tiliotteen rivit sanakirjoina (sarakkeet nimen perusteella)."""
    if polku.lower().endswith((".xlsx", ".xlsm")):
        try:
            _tuo_openpyxl()
        except ImportError:
            raise ValueError("Excel-tiliotteita ei voi lukea tässä laitteessa. Tallenna tiliote CSV-muodossa.")
        ws = load_workbook(polku, data_only=True).active
        data = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        for enc in ("utf-8-sig", "cp1252"):
            try:
                with open(polku, encoding=enc) as f:
                    data = list(csv.reader(f, delimiter=";"))
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError(f"{os.path.basename(polku)}: ei tekstitiedosto (merkistö tuntematon)")
    if not data:
        raise ValueError(f"{os.path.basename(polku)}: tyhjä tiedosto")
    otsikko = [str(x).strip().lstrip("﻿") if x is not None else "" for x in data[0]]
    puuttuu = [k for k in KENTAT if k not in otsikko]
    if puuttuu:
        raise ValueError(f"{os.path.basename(polku)}: puuttuvat sarakkeet {puuttuu}")
    ix = {k: otsikko.index(k) for k in KENTAT}
    rivit = []
    for r in data[1:]:
        if not r or len(r) <= ix["Summa"] or r[ix["Summa"]] in (None, ""):
            continue
        g = lambda k: r[ix[k]] if r[ix[k]] is not None else ""
        rivit.append(dict(kirj=pvm(g("Kirjauspäivä")), date=pvm(g("Maksupäivä")), amt=summa(g("Summa")),
                          lji=str(g("Tapahtumalaji")).strip(), payer=str(g("Maksaja")).strip(),
                          payee=str(g("Saajan nimi")).strip(), msg=str(g("Viesti")).strip().strip("'")))
    return rivit


def tapahtuma_avain(r):
    """Tapahtuman tunniste päällekkäisten poistoon (sama kuin lue_tiliotteet)."""
    return (r["kirj"], r["date"], round(r["amt"], 2), r["lji"], r["payer"], r["payee"], r["msg"])


TUONTI_PAIVAT = 14   # vain tätä tuoreemmat lataukset tuodaan (vanhoihin tiedostoihin ei kosketa)


def tuo_tiliotteet(lahde, kohde=None, ika=TUONTI_PAIVAT):
    """Siirtää lähdekansiosta (esim. Lataukset) pankin tiliotteet tiliotteet-kansioon. Tiedoston nimellä ei ole
    väliä (pankki lataa aina export.csv): tiliote tunnistetaan sarakkeista. Uusi nimi tulee tapahtumien
    kuukausista (2026-11.csv tai 2026-10_2026-11.csv). Saman niminen vanha tiliote korvataan, jos uusi sisältää
    kaikki sen tapahtumat; jos tapahtumat ovat jo tallessa, ladattu tiedosto vain poistetaan; muuten tallennetaan
    rinnalle (-2, -3...). Palauttaa [(ladattu tiedosto, tulos)]."""
    kohde = kohde or TILIOTTEET
    lahde = os.path.expanduser(lahde)
    if not os.path.isdir(lahde):
        return []
    os.makedirs(kohde, exist_ok=True)
    raja = time.time() - ika * 86400
    tulokset = []
    for nimi in sorted(os.listdir(lahde)):
        polku = os.path.join(lahde, nimi)
        if not nimi.lower().endswith(".csv") or nimi.startswith(".") or not os.path.isfile(polku):
            continue
        try:
            if os.path.getmtime(polku) < raja:
                continue
            rivit = lue_tiedosto(polku)
        except (ValueError, OSError, UnicodeDecodeError, IndexError):
            continue                                   # ei pankin tiliote (tai keskeneräinen lataus)
        if not rivit:
            continue
        kuut = sorted({r["date"].strftime("%Y-%m") for r in rivit})
        perus = kuut[0] if len(kuut) == 1 else f"{kuut[0]}_{kuut[-1]}"
        uudet = Counter(tapahtuma_avain(r) for r in rivit)
        tulos, i = None, 1
        while tulos is None:
            ehdokas = os.path.join(kohde, f"{perus}.csv" if i == 1 else f"{perus}-{i}.csv")
            if not os.path.exists(ehdokas):
                shutil.move(polku, ehdokas)
                tulos = f"tallennettu: {os.path.basename(ehdokas)}"
                break
            try:
                vanhat = Counter(tapahtuma_avain(r) for r in lue_tiedosto(ehdokas))
            except (ValueError, OSError, UnicodeDecodeError, IndexError):
                vanhat = None
            if vanhat is not None and not (vanhat - uudet):          # uusi sisältää kaiken vanhan
                if uudet == vanhat:
                    os.remove(polku)
                    tulos = f"jo tallessa: {os.path.basename(ehdokas)}"
                else:
                    shutil.move(polku, ehdokas + ".uusi")          # ensin viereen, sitten vanhan tilalle kerralla
                    os.replace(ehdokas + ".uusi", ehdokas)
                    tulos = f"päivitetty: {os.path.basename(ehdokas)}"
            elif vanhat is not None and not (uudet - vanhat):        # kaikki jo tallessa
                os.remove(polku)
                tulos = f"jo tallessa: {os.path.basename(ehdokas)}"
            i += 1
        tulokset.append((nimi, tulos))
    return tulokset


def lue_tiliotteet():
    if not os.path.isdir(TILIOTTEET):
        os.makedirs(TILIOTTEET)
    tiedostot = sorted(f for f in os.listdir(TILIOTTEET)
                       if f.lower().endswith((".csv", ".xlsx", ".xlsm")) and not f.startswith(("~$", ".")))
    if not tiedostot:
        sys.exit(f"Kansiossa {TILIOTTEET} ei ole tiliotteita (CSV tai XLSX).")
    # Sama tapahtuma voi olla useassa tiedostossa (esim. puolikas ja koko kuukausi):
    # otetaan kukin tapahtuma niin monta kertaa kuin se esiintyy yhdessä tiedostossa enintään.
    maarat, esim = Counter(), {}
    for f in tiedostot:
        c = Counter()
        for r in lue_tiedosto(os.path.join(TILIOTTEET, f)):
            k = (r["kirj"], r["date"], round(r["amt"], 2), r["lji"], r["payer"], r["payee"], r["msg"])
            c[k] += 1
            esim[k] = r
        for k, n in c.items():
            maarat[k] = max(maarat[k], n)
    rivit = []
    # Kuukausi määräytyy maksupäivän (ostopäivän) mukaan. Ensimmäisen tiliotteen alussa voi olla
    # edellisen kuun viimeisten päivien ostoja; niistä ei tehdä omaa vajaata kuukautta, vaan ne
    # jäävät kirjauskuukaudelleen.
    eka_kk = min(k[0] for k in maarat).strftime("%Y-%m") if maarat else ""
    for k, n in maarat.items():
        for _ in range(n):
            r = dict(esim[k])
            kk = r["date"].strftime("%Y-%m")
            r["kk"] = kk if kk >= eka_kk else r["kirj"].strftime("%Y-%m")
            rivit.append(r)
    rivit.sort(key=lambda r: (r["kk"], r["date"], r["kirj"]))
    return rivit, tiedostot


# ---------------------------------------------------------------- luokittelu

def luokittele(rivit, saannot, meta, poikkeukset, kauppiaat, luotto_sana=None):
    """Tyyppi ja kategoria jokaiselle riville. Luottokortin laskun maksu (asetus luottokortin_lasku; None = luetaan
    asetuksista) saa kategorian LUOTTOKORTTI ja merkin r["luottolasku"], ellei poikkeus siirrä sitä muualle."""
    if luotto_sana is None:
        luotto_sana = lue_asetukset().get("luottokortin_lasku") or ""
    luotto_sana = luotto_sana.strip().upper()
    for r in rivit:
        sisaan = r["amt"] > 0
        if sisaan:
            teksti = " | ".join([r["payer"], r["lji"], r["msg"], r["payee"]]).upper()
        else:
            teksti = " | ".join([r["payee"], r["lji"]]).upper()
        tyyppi, kat = None, None
        for t, k, suunta, sanat in saannot:
            if (suunta == "+" and not sisaan) or (suunta == "-" and sisaan):
                continue
            if any(s in teksti for s in sanat):
                tyyppi, kat = t, k
                break
        if tyyppi is None:
            tyyppi, kat = ("Palautus", PALAUTUS_MUUT) if sisaan else ("Meno", "Muut")
        r["tunniste"] = ""
        # käteisnosto: tunnistamaton nosto omaan kategoriaansa (ei kysytä), merkki lompakkolaskentaa varten
        r["kateinen"] = (not sisaan) and any(x in r["lji"].upper() for x in KATEISNOSTO_SANAT)
        if r["kateinen"] and tyyppi == "Meno" and kat == "Muut":
            kat = KATEINEN
        koko = " | ".join([r["payer"], r["lji"], r["msg"], r["payee"]]).upper()
        if luotto_sana and not sisaan and luotto_sana in koko:
            tyyppi, kat = "Meno", LUOTTOKORTTI
            r["kateinen"] = False
        for p in poikkeukset:
            if p["kk"] and p["kk"] != r["kk"]:
                continue
            if p["sana"] and p["sana"] not in koko:
                continue
            if p["mn"] is not None and r["amt"] < p["mn"]:
                continue
            if p["mx"] is not None and r["amt"] > p["mx"]:
                continue
            if p["tyyppi"]:
                tyyppi = p["tyyppi"]
            if p["kategoria"]:
                kat = p["kategoria"]
            if p["tunniste"]:
                r["tunniste"] = p["tunniste"]
        r["type"], r["cat"] = tyyppi, kat
        r["kateinen"] = r["kateinen"] and tyyppi == "Meno"
        r["luottolasku"] = bool(luotto_sana) and not sisaan and tyyppi == "Meno" and kat == LUOTTOKORTTI
        if kat not in meta:
            meta[kat] = dict(tyyppi=tyyppi, ryhma="Toistuva", tiivistelma=kat)
        # kauppiaan nimi
        if sisaan:
            if "VIPPS" in r["payer"].upper() and r["msg"].lower().startswith("mobilepay"):
                osat = r["msg"].split()
                r["merch"] = "MobilePay: " + (osat[1] if len(osat) > 1 else "")
            else:
                r["merch"] = r["payer"].title()
        else:
            nimi = None
            for s, n in kauppiaat:
                if s in r["payee"].upper():
                    nimi = n
                    break
            r["merch"] = nimi or (r["payee"].title() if r["payee"].isupper() else r["payee"])
    return rivit


# ---------------------------------------------------------------- Excel

F = "Arial"
EUR = '#,##0.00 €;-#,##0.00 €;-'
PCT = '0.0%'


def muotoile(ch, legenda=True, arvot=False):
    """Näkyvät akselit, otsikot ja selitteet kaavioille (openpyxl piilottaa akselit oletuksena)."""
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
    def teksti(koko, lihava=False):
        cp = CharacterProperties(sz=koko, b=lihava)
        return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.numFmt = '#,##0 €'
    ch.x_axis.txPr = teksti(900)
    ch.y_axis.txPr = teksti(900)
    ch.x_axis.tickLblPos = "low"
    if ch.title is not None:
        ch.title.overlay = False
    if legenda:
        ch.legend.position = "b"
        ch.legend.overlay = False
    else:
        ch.legend = None
    if arvot:
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showVal = True
        ch.dataLabels.showSerName = False
        ch.dataLabels.showCatName = False
        ch.dataLabels.showLegendKey = False
        ch.dataLabels.numFmt = '#,##0 €'
        ch.dataLabels.txPr = teksti(800)
    return ch


def hdr(ws, row, vals, col=1):
    for i, v in enumerate(vals):
        c = ws.cell(row, col + i, v)
        c.font, c.fill = H, HF
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def put(ws, r, c, v, fmt=None, font=None):
    x = ws.cell(r, c, v)
    x.font = font or N
    if fmt:
        x.number_format = fmt
    return x


def col(n):
    s = ""
    while n:
        n, m = divmod(n - 1, 26)
        s = chr(65 + m) + s
    return s


# Kaavioiden sarjavärit kiinteässä järjestyksessä (värisokeille testattu paletti); 8. = "Muut"
SARJAVARIT = ["2A78D6", "EB6834", "1BAF7A", "EDA100", "E87BA4", "008300", "6250D6", "8C8C8C"]


def lyhyt_kk(nimi, kesken=False):
    """'Tammikuu 2026' -> 'Tammi 26' (kaavioiden akselille; pitkät nimet painoivat kaaviot kasaan)."""
    osat = nimi.split()
    if len(osat) != 2:
        return nimi
    kk = osat[0][:-3] if osat[0].endswith("kuu") else osat[0]
    return f"{kk} {osat[1][-2:]}" + ("*" if kesken else "")


def yleiskatsauksen_kaaviot(wb, ts, r, nimet, kesken, kc, rt, rk, rajat, ryhmat, rivit, tavoite):
    """Yleiskatsauksen kaaviot taulukoiden alle. Kaavioiden luvut ovat piilotetulla _kaavio-välilehdellä
    kaavoina (viittaukset Yleiskatsaukseen), kuukausilla lyhyet nimet. Palauttaa _kaavio-välilehden."""
    from openpyxl.chart import LineChart
    n = len(nimet)
    kv = wb.create_sheet("_kaavio")
    kv.sheet_state = "hidden"
    YK = "Yleiskatsaus!"
    # ryhmät (tiivistelmärivit) suuruusjärjestykseen
    summat = defaultdict(float)
    for ryhma in ("Toistuva", "Kertaluonteinen"):
        g0 = rajat[ryhma][0]
        for i, (lab, cats) in enumerate(ryhmat(ryhma).items()):
            summat[(ryhma, lab, g0 + i)] = -sum(x["amt"] for x in rivit if x["type"] == "Meno" and x["cat"] in cats)
    toistuvat = sorted((k for k in summat if k[0] == "Toistuva" and summat[k] > 0.005), key=lambda k: -summat[k])
    nakyvat, muut = (toistuvat, []) if len(toistuvat) <= 6 else (toistuvat[:5], toistuvat[5:])
    otsikot = ["Kuukausi", "Tulot", "Kulut", "Tulos", "Säästötavoite"] + [k[1] for k in nakyvat]
    if muut:
        otsikot.append("Muut toistuvat")
    otsikot.append("Kertaluonteiset")
    for j, o in enumerate(otsikot, 1):
        kv.cell(1, j, o)
    for i, m in enumerate(nimet):
        rr, c = 2 + i, kc[i]
        kv.cell(rr, 1, lyhyt_kk(m, kesken and i == n - 1))
        kv.cell(rr, 2, f"={YK}{c}{rt}")
        kv.cell(rr, 3, f"={YK}{c}{rk}")
        kv.cell(rr, 4, f"={YK}{c}{rk + 2}")
        kv.cell(rr, 5, tavoite)
        j = 6
        for k in nakyvat:
            kv.cell(rr, j, f"={YK}{c}{k[2]}"); j += 1
        if muut:
            kv.cell(rr, j, "=" + "+".join(f"{YK}{c}{k[2]}" for k in muut)); j += 1
        kv.cell(rr, j, f"={YK}{c}{rajat['Kertaluonteinen'][2]}")
    viim = 1 + n
    kats = Reference(kv, min_col=1, min_row=2, max_row=viim)

    # otsikkorivien korkeus kiinteäksi, jotta kaaviot osuvat taulukon alle myös LibreOfficessa
    for rr in range(1, r):
        if ts.cell(rr, 1).fill == HF:
            ts.row_dimensions[rr].height = 42
    put(ts, r, 1, "Kaaviot", font=T)
    put(ts, r + 1, 1, ("* = kuukausi on kesken. " if kesken else "") +
        "Kaavioiden luvut tulevat yllä olevista taulukoista.", font=NOTE)
    rivi0 = r + 3

    # 1) tulot ja kulut pylväinä, tulos ja säästötavoite viivoina (sama €-akseli)
    c1 = BarChart(); c1.type = "col"; c1.title = "Tulot, kulut ja tulos kuukausittain"
    for cc, vari in [(2, "1F7A4D"), (3, "B3261E")]:
        c1.add_data(Reference(kv, min_col=cc, min_row=1, max_row=viim), titles_from_data=True)
        s = c1.series[-1]
        s.graphicalProperties.solidFill = vari
        s.graphicalProperties.line.noFill = True
    c1.gapWidth = 60
    c1.set_categories(kats)
    lc = LineChart()
    for cc, vari, viiva, lev in [(4, "1F3864", None, 28000), (5, "C26A1B", "dash", 19000)]:
        lc.add_data(Reference(kv, min_col=cc, min_row=1, max_row=viim), titles_from_data=True)
        s = lc.series[-1]
        s.smooth = False
        s.graphicalProperties.line.solidFill = vari
        s.graphicalProperties.line.width = lev
        if viiva:
            s.graphicalProperties.line.dashStyle = viiva
        s.marker.symbol = "circle" if not viiva else "none"
        if not viiva:
            s.marker.size = 6
            s.marker.graphicalProperties.solidFill = vari
            s.marker.graphicalProperties.line.solidFill = vari
    c1 += lc
    muotoile(c1, arvot=n <= 4)
    leveys = max(20, min(34, 8 + 2.2 * n))
    c1.height = 10; c1.width = leveys
    ts.add_chart(c1, f"A{rivi0}")

    # 2) menot pinottuina: mihin rahat menevät kuukaudesta toiseen (enintään 8 sarjaa)
    c2 = BarChart(); c2.type = "col"; c2.grouping = "stacked"; c2.overlap = 100; c2.gapWidth = 50
    c2.title = "Menot kuukausittain: mihin rahat menivät"
    sarjat = len(otsikot) - 5
    # toistuvat kiinteässä värijärjestyksessä, "Muut toistuvat" harmaa, kertaluonteiset tummanpunainen
    varit = SARJAVARIT[:len(nakyvat)] + ([SARJAVARIT[-1]] if muut else []) + ["B3261E"]
    for j in range(sarjat):
        c2.add_data(Reference(kv, min_col=6 + j, min_row=1, max_row=viim), titles_from_data=True)
        s = c2.series[-1]
        s.graphicalProperties.solidFill = varit[j]
        s.graphicalProperties.line.solidFill = "FFFFFF"
        s.graphicalProperties.line.width = 6350
    c2.set_categories(kats)
    muotoile(c2)
    c2.height = 13; c2.width = leveys
    ts.add_chart(c2, f"A{rivi0 + 21}")

    # 3) keskimääräiset menot kategorioittain, suurin ensin (yksi sarja, ei selitettä)
    kaikki = sorted((k for k in summat if summat[k] > 0.005), key=lambda k: -summat[k])
    if kaikki:
        ka = col(2 + n)
        kv.cell(1, 20, "Kategoria"); kv.cell(1, 21, "Keskimäärin €/kk")
        for i, k in enumerate(kaikki, 2):
            kv.cell(i, 20, k[1])
            kv.cell(i, 21, f"={YK}{ka}{k[2]}")
        c3 = BarChart(); c3.type = "bar"; c3.gapWidth = 40
        c3.title = "Menot keskimäärin kuukaudessa" + (" (täydet kuukaudet)" if kesken and n > 1 else "")
        c3.add_data(Reference(kv, min_col=21, min_row=2, max_row=1 + len(kaikki)))
        c3.set_categories(Reference(kv, min_col=20, min_row=2, max_row=1 + len(kaikki)))
        c3.series[0].graphicalProperties.solidFill = SARJAVARIT[0]
        c3.series[0].graphicalProperties.line.noFill = True
        c3.x_axis.scaling.orientation = "maxMin"
        muotoile(c3, legenda=False, arvot=True)
        c3.height = max(7, 0.75 * len(kaikki) + 3); c3.width = 20
        ts.add_chart(c3, f"A{rivi0 + 21 + 27}")
    return kv


def tee_excel(rivit, meta, polku, tilconf=None, enn=None, pb=None, hist=None, testi=None, aset_kaavio=None, tav=None):
    kkt = sorted({r["kk"] for r in rivit})
    nimet = [kk_nimi(k) for k in kkt]
    for r in rivit:
        r["mon"] = kk_nimi(r["kk"])
    _openpyxl()
    wb = Workbook()
    wb.calculation = CalcProperties(fullCalcOnLoad=True)

    # --- Tapahtumat
    tx = wb.active
    tx.title = "Tapahtumat"
    hdr(tx, 1, ["Kuukausi", "Päivä", "Saaja / maksaja", "Kauppias", "Tapahtumalaji", "Summa (€)",
                "Tyyppi", "Kategoria", "Tunniste"])
    for i, r in enumerate(rivit, 2):
        nimi = r["payee"] if r["amt"] < 0 else r["payer"]
        for j, v in enumerate([r["mon"], r["date"], nimi, r["merch"], r["lji"], r["amt"], r["type"],
                               r["cat"], r["tunniste"]], 1):
            put(tx, i, j, v)
        tx.cell(i, 2).number_format = "dd.mm.yyyy"
        tx.cell(i, 6).number_format = EUR
        if r["amt"] > 0:
            tx.cell(i, 6).font = Font(name=F, color="008000")
    last = len(rivit) + 1
    for c, w in zip("ABCDEFGHI", [15, 12, 34, 26, 16, 13, 12, 30, 16]):
        tx.column_dimensions[c].width = w
    tx.freeze_panes = "A2"
    tx.auto_filter.ref = f"A1:I{last}"
    R = lambda c: f"Tapahtumat!${c}$2:${c}${last}"
    MON, AMT, TYP, CAT, MERC, TAG = R("A"), R("F"), R("G"), R("H"), R("D"), R("I")

    def menot(mon):
        d = defaultdict(float)
        for x in rivit:
            if x["mon"] == mon and x["type"] == "Meno":
                d[x["cat"]] += -x["amt"]
        return d

    tulokat = [k for k, m in meta.items() if m["tyyppi"] == "Tulo"]
    tulokat += sorted({r["cat"] for r in rivit if r["type"] == "Tulo"} - set(tulokat))

    n = len(nimet)
    kesken = bool(enn) and not enn["valmis"]
    kk_otsikko = lambda m: f"{m} (kesken) (€)" if kesken and m == nimet[-1] else f"{m} (€)"
    kc = [col(2 + i) for i in range(n)]          # kuukausisarakkeet
    vika, edel = kc[-1], (kc[-2] if n > 1 else None)
    muutos_otsikko = (f"Muutos {nimet[-2].split()[0].lower()}→{nimet[-1].split()[0].lower()}"
                      + (" (kesken)" if kesken else "") + " (€)") if n > 1 else None

    # --- Tiivistelmä
    ts = wb.create_sheet("Yleiskatsaus", 0)
    ts["A1"] = f"Yleiskatsaus {nimet[0]} – {nimet[-1]}"; ts["A1"].font = T
    ts["A2"] = ("Sivuun rajatut (esim. toisen kuukauden kulut), opintolainan nostot ja sijoitukset eivät "
                "sisälly tuloihin eikä kuluihin. Kaikki luvut lasketaan Tapahtumat-välilehdeltä. Kaaviot ovat taulukoiden alla."); ts["A2"].font = NOTE
    ka, yht = col(2 + n), col(3 + n)
    HD = [kk_otsikko(m) for m in nimet] + ["Keskiarvo (€/kk, täydet kuut)" if kesken and n > 1 else "Keskiarvo (€/kk)", "Yhteensä (€)"]
    ka_loppu = kc[-2] if kesken and n > 1 else kc[-1]

    def avg_tot(r, font=None):
        put(ts, r, 2 + n, f"=AVERAGE({kc[0]}{r}:{ka_loppu}{r})", EUR, font)
        put(ts, r, 3 + n, f"=SUM({kc[0]}{r}:{vika}{r})", EUR, font)

    def rivi(r, lab, kaava, font=None):
        put(ts, r, 1, lab, font=font)
        for i, m in enumerate(nimet):
            put(ts, r, 2 + i, kaava(m), EUR, font)
        avg_tot(r, font)

    r = 4
    hdr(ts, r, ["Pääluvut"] + HD); r += 1
    rivi(r, "Tulot", lambda m: f'=SUMIFS({AMT},{MON},"{m}",{TYP},"Tulo")', B); rt = r; r += 1
    rivi(r, "Kulut", lambda m: f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Meno")', B); rk = r; r += 1
    rivi(r, "Palautukset (MobilePay, hyvitykset)", lambda m: f'=SUMIFS({AMT},{MON},"{m}",{TYP},"Palautus")'); rm = r; r += 1
    put(ts, r, 1, "Tulos", font=B)
    for c in kc:
        put(ts, r, kc.index(c) + 2, f"={c}{rt}-{c}{rk}+{c}{rm}", EUR, B)
    avg_tot(r, B)
    for cc in range(1, 4 + n):
        ts.cell(r, cc).fill = SUB
    r += 1
    # säästöaste = tulos / tulot (vertailukelpoinen, kun tulot vaihtelevat)
    put(ts, r, 1, "Säästöaste (tulos / tulot)")
    for j in range(n + 2):
        c = col(2 + j)
        put(ts, r, 2 + j, f'=IF({c}{rt}=0,"",{c}{r - 1}/{c}{rt})', PCT)
    r += 2

    def ryhmat(ryhma):
        g = OrderedDict()
        for k, m in meta.items():
            if m["tyyppi"] == "Meno" and m["ryhma"] == ryhma:
                g.setdefault(m["tiivistelma"], []).append(k)
        return g

    rajat = {}
    for ryhma, otsikko in [("Toistuva", "Toistuvat menot"), ("Kertaluonteinen", "Kertaluonteiset menot")]:
        hdr(ts, r, [otsikko] + HD); r += 1
        g0 = r
        for lab, cats in ryhmat(ryhma).items():
            rivi(r, lab, lambda m, cats=cats: "=" + "+".join(
                f'-SUMIFS({AMT},{MON},"{m}",{TYP},"Meno",{CAT},"{c}")' for c in cats))
            r += 1
        g1 = r - 1
        put(ts, r, 1, otsikko + " yhteensä", font=B)
        for j in range(n + 2):
            c = col(2 + j)
            put(ts, r, 2 + j, f"=SUM({c}{g0}:{c}{g1})" if g1 >= g0 else 0, EUR, B)
        for cc in range(1, 4 + n):
            ts.cell(r, cc).fill = SUB
        rajat[ryhma] = (g0, g1, r)
        r += 2
    put(ts, r - 1, 1, "Tarkistus: toistuvat + kertaluonteiset − kulut (pitää olla 0)", font=NOTE)
    for c in kc:
        put(ts, r - 1, kc.index(c) + 2,
            f"={c}{rajat['Toistuva'][2]}+{c}{rajat['Kertaluonteinen'][2]}-{c}{rk}", EUR, NOTE)
    r += 1
    hdr(ts, r, ["Opintolaina ja sijoitukset"] + HD); r += 1
    rivi(r, "Opintolainaa nostettu (netto, nostomaksut vähennetty)",
         lambda m: f'=SUMIFS({AMT},{MON},"{m}",{TYP},"Luotto")'); r += 1
    rivi(r, "Sijoitettu (sijoituspalvelut)", lambda m: f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Sijoitus")'); r += 1
    put(ts, r, 1, "Lainaa jäänyt elämiseen (nostot − sijoitukset)", font=B)
    put(ts, r, 3 + n, f"={yht}{r - 2}-{yht}{r - 1}", EUR, B)
    r += 2
    if any(x["type"] == "Sivuun" for x in rivit):
        hdr(ts, r, ["Sivuun rajatut (netto)"] + HD); r += 1
        for c in sorted({x["cat"] for x in rivit if x["type"] == "Sivuun"}):
            rivi(r, c, lambda m, c=c: f'=SUMIFS({AMT},{MON},"{m}",{TYP},"Sivuun",{CAT},"{c}")'); r += 1
        r += 1
    ts.column_dimensions["A"].width = 58
    for j in range(n + 2):
        ts.column_dimensions[col(2 + j)].width = 15
    ts.freeze_panes = "B5"
    kaavio_ka = yleiskatsauksen_kaaviot(wb, ts, r, nimet, kesken, kc, rt, rk, rajat, ryhmat, rivit,
                                        (aset_kaavio or lue_asetukset())["saastotavoite"])

    # --- Tilaukset
    tl = wb.create_sheet("Tilaukset")
    tl["A1"] = "Tilaukset ja sovellukset"; tl["A1"].font = T
    tl["A2"] = ("Tila päätellään veloituksista. Perutut tilaukset merkitään tilaukset.csv-tiedostoon; "
                "jos perutulta palvelulta tulee veloitus perumisen jälkeen, rivi näkyy punaisena."); tl["A2"].font = NOTE
    otsikot = ["Palvelu", "Tila", "Viimeisin veloitus", "Kuukausikulu (€)"] + [kk_otsikko(m) for m in nimet] + ["Yhteensä (€)", "Huomio"]
    hdr(tl, 4, otsikot)
    tdata = tilausdata(rivit, nimet, tilconf or {}, enn)
    VARIT = {3: "F8CBAD", 2: "FFE699", 1: "E2EFDA", 0: "EDEDED"}
    r = 5
    for t in tdata:
        put(tl, r, 1, t["nimi"], font=B); put(tl, r, 2, t["tila"], font=B if t["taso"] == 3 else N)
        put(tl, r, 3, t["vika_pvm"], "dd.mm.yyyy"); put(tl, r, 4, round(t["kk_kulu"], 2) if t["kk_kulu"] else None, EUR)
        for i, m in enumerate(nimet):
            put(tl, r, 5 + i, f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Meno",{CAT},"{TILAUSKATEGORIA}",{MERC},$A{r})', EUR)
        put(tl, r, 5 + n, f"=SUM({col(5)}{r}:{col(4 + n)}{r})", EUR)
        put(tl, r, 6 + n, t["huomio"])
        for cc in range(1, 7 + n):
            tl.cell(r, cc).fill = PatternFill("solid", fgColor=VARIT[t["taso"]])
        r += 1
    t0, t1 = 5, r - 1
    put(tl, r, 1, "Yhteensä", font=B)
    for j in range(n + 2):
        c = col(4 + j)
        put(tl, r, 4 + j, f"=SUM({c}{t0}:{c}{t1})", EUR, B)
    for cc in range(1, 7 + n):
        tl.cell(r, cc).fill = SUB
    r += 2
    put(tl, r, 1, "Aktiiviset tilaukset, kuukausikulu yhteensä", font=B)
    put(tl, r, 4, f'=SUMIFS(D{t0}:D{t1},B{t0}:B{t1},"Aktiivinen*")', EUR, B); r += 1
    put(tl, r, 1, "Sama vuodessa (arvio, × 12)")
    put(tl, r, 4, f"=D{r - 1}*12", EUR); r += 2
    for txt, taso in [("Vihreä = aktiivinen (veloitus viimeisimmässä kuussa tai odotettavissa myöhemmin tässä kuussa)", 1),
                      ("Keltainen = veloitus edellisessä kuussa mutta ei viimeisimmässä – peruttu vai vielä tulossa?", 2),
                      ("Harmaa = peruttu tai ei viimeaikaisia veloituksia", 0),
                      ("Punainen = perutulta palvelulta tullut veloitus perumisen jälkeen – tarkista heti!", 3)]:
        put(tl, r, 1, txt, font=NOTE); tl.cell(r, 1).fill = PatternFill("solid", fgColor=VARIT[taso]); r += 1
    put(tl, r, 1, "Huom. Applen kautta voi olla useita tilauksia samalla nimellä (Apple); erittely löytyy Applen tilaushistoriasta.", font=NOTE)
    r += 2
    vuodot_exceliin(tl, r, vuototarkistus(rivit, meta, aset_kaavio or lue_asetukset(), tilconf))
    for c, w in zip("ABCD", [24, 34, 16, 18]):
        tl.column_dimensions[c].width = w
    for j in range(n + 1):
        tl.column_dimensions[col(5 + j)].width = 15
    tl.column_dimensions[col(6 + n)].width = 40
    tl.freeze_panes = "B5"

    tark = [x for x in rivit if x["cat"] in TUNTEMATTOMAT]

    # --- Tämä kuukausi: päiväbudjetti, ennuste (kaavio ylhäällä oikealla) ja ennusteen kehitys
    tkk = wb.create_sheet("Tämä kuukausi", 1)
    tk_r = 1
    # --- Päiväbudjetti
    if pb:
        ps = tkk
        ps["A1"] = f"Päiväbudjetti – {pb['nimi']}"; ps["A1"].font = T
        ps["A2"] = ("Paljonko muuttuviin menoihin (ruoka, ravintolat, liikenne, harrastukset...) voi käyttää päivässä, "
                    "jotta säästötavoite täyttyy. Kiinteät menot (vuokra, puhelin, tilaukset) on jo vähennetty."); ps["A2"].font = NOTE
        ISO = Font(name=F, bold=True, size=16, color="1F3864")
        r = 4
        if pb["alkamassa"]:
            put(ps, r, 1, "Päiväbudjetti koko kuulle", font=B); put(ps, r, 2, round(pb["pv_koko"], 2), EUR, ISO); r += 1
            put(ps, r, 1, "Viikkobudjetti"); put(ps, r, 2, f"=B{r - 1}*7", EUR, B); r += 1
        else:
            put(ps, r, 1, f"Päiväbudjetti loppukuulle ({pb['jalj']} pv jäljellä)", font=B)
            put(ps, r, 2, round(max(0.0, pb["pv_jalj"]), 2), EUR,
                ISO if pb["pv_jalj"] >= 0 else Font(name=F, bold=True, size=16, color="C00000")); r += 1
            put(ps, r, 1, "Viikkobudjetti loppukuulle"); put(ps, r, 2, f"=B{r - 1}*7", EUR, B); r += 1
            put(ps, r, 1, f"Alkuperäinen päiväbudjetti koko kuulle"); put(ps, r, 2, round(pb["pv_koko"], 2), EUR); r += 1
            put(ps, r, 1, f"Budjetin mukaan käytettävissä {pb['paiva']}. päivään mennessä"); put(ps, r, 2, round(pb["sallittu_nyt"], 2), EUR); r += 1
            put(ps, r, 1, "Muuttuviin menoihin käytetty tähän mennessä"); put(ps, r, 2, round(pb["muuttuvat_nyt"], 2), EUR); r += 1
            put(ps, r, 1, "Ero budjettiin (+ = säästössä, − = yli)", font=B)
            put(ps, r, 2, f"=B{r - 2}-B{r - 1}", EUR, B); r += 1
        put(ps, r, 1, f"Vertailu: muuttuvat menot keskimäärin ({', '.join(m.split()[0].lower() for m in pb['taydet'])})")
        put(ps, r, 2, round(pb["ed_pv"], 2), '#,##0.00 "€/pv"'); r += 2
        hdr(ps, r, ["Laskelma", "€"]); r += 1; l0 = r
        put(ps, r, 1, f"Odotetut tulot ({pb['tulo_peruste']})"); put(ps, r, 2, round(pb["tulot"], 2), EUR); r += 1
        if pb["palautukset"]:
            put(ps, r, 1, "Palautukset (MobilePay, hyvitykset) tähän mennessä"); put(ps, r, 2, round(pb["palautukset"], 2), EUR); r += 1
        put(ps, r, 1, "− Säästötavoite (asetukset.csv)"); put(ps, r, 2, -pb["tavoite"], EUR); r += 1
        put(ps, r, 1, "− Kiinteät menot (vuokra, puhelin, tilaukset; perutut pois)"); put(ps, r, 2, round(-pb["kiinteat"], 2), EUR); r += 1
        if pb["kerta"]:
            put(ps, r, 1, "− Kertaluonteiset menot tähän mennessä"); put(ps, r, 2, round(-pb["kerta"], 2), EUR); r += 1
        put(ps, r, 1, "− Varaus kertaluonteisiin (asetukset.csv)"); put(ps, r, 2, -pb["varaus"], EUR); r += 1
        for nimi_o, summa_o in budjettirivit_oikaisuista(pb["oikaisut"]):
            put(ps, r, 1, nimi_o); put(ps, r, 2, summa_o, EUR); r += 1
        put(ps, r, 1, "Muuttuviin menoihin koko kuussa yhteensä", font=B); put(ps, r, 2, f"=SUM(B{l0}:B{r - 1})", EUR, B)
        for cc in (1, 2):
            ps.cell(r, cc).fill = SUB
        koko_r = r; r += 1
        put(ps, r, 1, f"÷ {pb['dim']} päivää = päiväbudjetti"); put(ps, r, 2, f"=B{koko_r}/{pb['dim']}", EUR, B); r += 2
        nyky = pb["pv_koko"] if pb["alkamassa"] or not pb["jalj"] else pb["pv_jalj"]
        if nyky < 0:
            put(ps, r, 1, "Säästötavoite ei täyty enää tässä kuussa. Katso alta päiväbudjetti pienemmillä tavoitteilla.",
                font=Font(name=F, bold=True, color="C00000")); r += 1
            put(ps, r, 1, "Paras mahdollinen tulos, jos muuttuviin menoihin ei kuluisi enää mitään:")
            put(ps, r, 2, round(pb["paras_tulos"], 2), EUR, B); r += 2
        hdr(ps, r, ["Jos säästötavoite olisi...", "Päiväbudjetti (€/pv)" if pb["alkamassa"] else "Päiväbudjetti loppukuulle (€/pv)"]); r += 1
        for t, pv in pb["skenaariot"]:
            put(ps, r, 1, f"{t:,.0f} €".replace(",", " ") + ("  (nykyinen tavoite)" if t == pb["tavoite"] else ""),
                font=B if t == pb["tavoite"] else N)
            put(ps, r, 2, round(pv, 2), EUR, Font(name=F, bold=t == pb["tavoite"], color="C00000" if pv < 0 else "000000")); r += 1
        r += 1
        if pb["jako"]:
            hdr(ps, r, ["Ehdotettu jako (aiempien kuukausien suhteessa)", "Kuukaudessa (€)", "Viikossa (€)", "Osuus"]); r += 1
            for kat, osuus in pb["jako"]:
                put(ps, r, 1, kat); put(ps, r, 2, f"=MAX(0,$B${koko_r})*D{r}", EUR)
                put(ps, r, 3, f"=B{r}/{pb['dim']}*7", EUR); put(ps, r, 4, round(osuus, 4), PCT); r += 1
            put(ps, r, 1, "Jako on suuntaa antava: voit siirtää rahaa kategoriasta toiseen, kunhan kokonaisuus pysyy.", font=NOTE); r += 1
        ps.column_dimensions["A"].width = 64
        for c in "BCD":
            ps.column_dimensions[c].width = 18

    tk_r = (r + 3) if pb else 1

    # --- Ennuste
    if enn:
        es = tkk
        E0 = tk_r
        tila = "päättynyt – luvut ovat toteutuneita" if enn["valmis"] else f"tilanne {enn['tilanne']:%d.%m.%Y}, {enn['paiva']}/{enn['dim']} päivää kulunut"
        put(es, E0, 1, f"Rullaava ennuste – {enn['nimi']}", font=T)
        put(es, E0 + 1, 1, f"Kuukausi {tila}. Ennuste on arvio, joka tarkentuu jokaisen uuden tiliotteen myötä.", font=NOTE)
        r = E0 + 3
        put(es, r, 1, "Ennustettu tulos kuun lopussa", font=B); tul_r = r
        put(es, r, 2, round(enn["tulos_enn"], 2), EUR, Font(name=F, bold=True, size=13,
            color="C00000" if enn["tulos_enn"] < 0 else "008000")); r += 1
        if not enn["valmis"]:
            put(es, r, 1, "Todennäköinen vaihteluväli (80 %)")
            put(es, r, 2, f"{eur(enn['tulos_ala'])} … {eur(enn['tulos_yla'])}"); es.cell(r, 2).alignment = Alignment(horizontal="right"); r += 1
        put(es, r, 1, "Säästötavoite (asetukset.csv)"); put(es, r, 2, enn["tavoite"], EUR); r += 1
        put(es, r, 1, "Ero tavoitteeseen", font=B); put(es, r, 2, f"=B{tul_r}-B{r - 1}", EUR, B); r += 1
        if enn["jalj"]:
            put(es, r, 1, f"Päiväbudjetti loppukuulle tavoitteeseen ({enn['jalj']} pv, muuttuvat menot)", font=B)
            put(es, r, 2, round(enn["paivabudjetti"], 2), EUR, B); r += 1
            put(es, r, 1, "Ennusteen mukainen päivätahti loppukuulle"); put(es, r, 2, round(enn["nykytahti"], 2), EUR); r += 1
        if enn["ed_tulos"] is not None:
            put(es, r, 1, f"Vertailu: {enn['prev']} toteutunut tulos"); put(es, r, 2, round(enn["ed_tulos"], 2), EUR); r += 1
        r += 1
        hdr(es, r, ["Menot", "Toteutunut (€)", "Vielä odotettavissa (€)", "Ennuste koko kuu (€)",
                    f"{enn['prev'] or 'Edellinen'} (€)", "Ero edelliseen (€)", "Peruste"]); r += 1
        ryhmarivit = []
        for ryhma in ["Kiinteä", "Muuttuva", "Kertaluonteinen"]:
            xs = [x for x in enn["menot"] if x["ryhma"] == ryhma]
            if not xs:
                continue
            put(es, r, 1, {"Kiinteä": "Kiinteät", "Muuttuva": "Muuttuvat", "Kertaluonteinen": "Kertaluonteiset"}[ryhma], font=B); r += 1
            g0 = r
            for x in sorted(xs, key=lambda x: -(x["act"] + x["odot"])):
                put(es, r, 1, "   " + x["kat"]); put(es, r, 2, round(x["act"], 2), EUR); put(es, r, 3, round(x["odot"], 2), EUR)
                put(es, r, 4, f"=B{r}+C{r}", EUR); put(es, r, 5, round(x["ed"], 2), EUR); put(es, r, 6, f"=D{r}-E{r}", EUR)
                put(es, r, 7, x["peruste"], font=NOTE); r += 1
            ryhmarivit.append((g0, r - 1))
        put(es, r, 1, "Menot yhteensä", font=B)
        for c in "BCDEF":
            put(es, r, " ABCDEF".index(c), "=" + "+".join(f"SUM({c}{a}:{c}{b})" for a, b in ryhmarivit), EUR, B)
        for cc in range(1, 8):
            es.cell(r, cc).fill = SUB
        r += 2
        hdr(es, r, ["Tulot", "Toteutunut (€)", "Vielä odotettavissa (€)", "Ennuste koko kuu (€)"]); r += 1
        put(es, r, 1, "Tulot"); put(es, r, 2, round(enn["act_tulo"], 2), EUR); put(es, r, 3, round(enn["odot_tulo"], 2), EUR)
        put(es, r, 4, f"=B{r}+C{r}", EUR); r += 1
        put(es, r, 1, "Palautukset (MobilePay, hyvitykset)"); put(es, r, 2, round(enn["palautukset"], 2), EUR)
        put(es, r, 4, f"=B{r}+C{r}", EUR); r += 2
        if enn["odotettavat"]:
            hdr(es, r, ["Vielä odotettavissa tässä kuussa", "Summa (€)", "Kategoria"]); r += 1
            for typ, me, kat, sm in enn["odotettavat"]:
                put(es, r, 1, ("+ " if typ == "Tulo" else "− ") + me); put(es, r, 2, round(sm if typ == "Tulo" else -sm, 2), EUR)
                put(es, r, 3, kat); r += 1
            put(es, r, 1, "Toistuvat tulot edellisen kuun mukaan, tuntipalkka asetukset.csv:n tunneista.", font=NOTE); r += 2
        put(es, r, 1, "Kiinteät menot: edellisen kuun veloitukset, joita ei vielä ole tullut. Muuttuvat menot ennustetaan "
                      "kokonaisuutena: jokaiselle loppukuun päivälle arvotaan saman viikonpäivän toteutunut päivä aiemmista "
                      "kuukausista (matkapäivät pois), ja tiliotteen viimeisille päiville lisätään kirjausviiveen vuoksi "
                      "puuttuva osa. Simulaatio toistetaan 3000 kertaa; keskiarvo on ennuste ja 10.–90. persentiili "
                      "vaihteluväli. Kategoriajako on suuntaa antava.", font=NOTE); r += 2
        if testi:
            hdr(es, r, ["Ennusteen luotettavuus (jälkitesti aiemmilla kuukausilla)", "Ennuste (€)", "Toteutui (€)",
                        "Virhe (€)", "Vaihteluväli (€)", "Osuiko väliin"]); r += 1
            for x in testi:
                put(es, r, 1, f"   {x['nimi']}, tilanne {x['paiva']}. päivänä (muuttuvat menot)")
                put(es, r, 2, round(x["ennuste"]), EUR); put(es, r, 3, round(x["toteutunut"]), EUR)
                put(es, r, 4, round(x["virhe"]), EUR)
                put(es, r, 5, f"{eur(x['ala'])} … {eur(x['yla'])}")
                put(es, r, 6, "kyllä" if x["osui"] else "ei", font=Font(name=F, color="008000" if x["osui"] else "C00000"))
                r += 1
            mae = sum(abs(x["virhe"]) for x in testi) / len(testi)
            put(es, r, 1, "Keskimääräinen virhe / osumat", font=B); put(es, r, 4, round(mae), EUR, B)
            put(es, r, 6, f"{sum(x['osui'] for x in testi)}/{len(testi)}", font=B); r += 1
            put(es, r, 1, "Testi toistetaan joka ajolla; luotettavuus paranee, kun historiaa kertyy.", font=NOTE); r += 1
        # --- kaavio: muuttuvien menojen kertymä, ennuste ja tavoitepolku
        if not enn["valmis"] and enn.get("malli") and enn["malli"]["polku"] and pb and pb["kohde"] == enn["kk"]:
            y, m = map(int, enn["kk"].split("-"))
            kiint = set(aset_kaavio["kiinteat"]) if aset_kaavio else set()
            muut = defaultdict(float)
            for x in rivit:
                if (x["kk"] == enn["kk"] and x["type"] == "Meno" and x["cat"] not in kiint
                        and meta.get(x["cat"], {}).get("ryhma") != "Kertaluonteinen"):
                    muut[x["date"]] += -x["amt"]
            kpolku = {p["pvm"]: p for p in enn["malli"]["polku"]}
            alku_pvm = min(kpolku)
            kumul, k0 = 0.0, None
            K = 18   # sarake R (kaavion aputaulukko)
            r0 = 4
            hdr(es, r0, ["Päivä", "Toteutunut (€)", "Ennuste (€)", "Ennuste, alaraja (€)", "Ennuste, yläraja (€)",
                         "Tavoitepolku (€)"], K)
            for dpv in range(1, enn["dim"] + 1):
                d = datetime.date(y, m, dpv)
                rr = r0 + dpv
                put(es, rr, K, dpv)
                if d < alku_pvm:
                    kumul += muut.get(d, 0.0)
                    put(es, rr, K + 1, round(kumul, 2), EUR)
                    if d == alku_pvm - datetime.timedelta(days=1):
                        for c in (2, 3, 4):
                            put(es, rr, K + c, round(kumul, 2), EUR)
                else:
                    if k0 is None:
                        k0 = kumul
                    p = kpolku[d]
                    nakyy = k0 + sum(v for dd, v in muut.items() if alku_pvm <= dd <= min(d, enn["tilanne"]))
                    if d <= enn["tilanne"]:
                        put(es, rr, K + 1, round(nakyy, 2), EUR)
                    put(es, rr, K + 2, round(nakyy + p["keski"], 2), EUR)
                    put(es, rr, K + 3, round(nakyy + p["p10"], 2), EUR)
                    put(es, rr, K + 4, round(nakyy + p["p90"], 2), EUR)
                put(es, rr, K + 5, round(pb["koko"] * dpv / enn["dim"], 2), EUR)
            from openpyxl.chart import LineChart
            lc = LineChart()
            lc.title = f"{enn['nimi']}: muuttuvat menot kertymänä"
            lc.add_data(Reference(es, min_col=K + 1, max_col=K + 5, min_row=r0, max_row=r0 + enn["dim"]), titles_from_data=True)
            lc.set_categories(Reference(es, min_col=K, min_row=r0 + 1, max_row=r0 + enn["dim"]))
            tyylit = [("1F3864", None, 28000), ("C26A1B", "dash", 22000), ("E8C7A8", "sysDot", 12000),
                      ("E8C7A8", "sysDot", 12000), ("1F7A4D", "dash", 22000)]
            for ser, (vari, viiva, lev) in zip(lc.series, tyylit):
                ser.smooth = False
                ser.graphicalProperties.line.solidFill = vari
                ser.graphicalProperties.line.width = lev
                if viiva:
                    ser.graphicalProperties.line.dashStyle = viiva
            muotoile(lc)
            lc.y_axis.title = "€ (kertymä)"
            lc.x_axis.title = "Kuukauden päivä"
            lc.height = 11; lc.width = 22
            es.add_chart(lc, "F4")
            jaljella_tav = pb["koko"] - (k0 + sum(v for dd, v in muut.items() if alku_pvm <= dd <= enn["tilanne"]))
            put(es, 27, 6, (f"Tavoitepolku: muuttuviin menoihin {eur(pb['koko'])} koko kuussa. Jotta tavoite täyttyy, "
                                              f"loppukuussa saa käyttää enintään {eur(jaljella_tav)}."), font=NOTE)
            for c, w in zip(range(K, K + 6), [8, 15, 15, 17, 17, 16]):
                es.column_dimensions[col(c)].width = w
        es.column_dimensions["A"].width = 64
        for c in "BCDEF":
            es.column_dimensions[c].width = 18
        es.column_dimensions["G"].width = 46

    tk_r = (r + 3) if enn else tk_r

    # --- Ennustehistoria
    if hist:
        hs = tkk
        H0 = tk_r
        put(hs, H0, 1, "Ennusteen ja päiväbudjetin kehitys", font=T)
        put(hs, H0 + 1, 1, ("Jokainen ajo tallentaa tilanteen tiedostoon ennustehistoria.csv. Aja ohjelma esim. päivittäin "
                            "tai viikoittain kesken kuun otetulla tiliotteella, niin näet, miten ennuste ja budjetti kehittyvät."), font=NOTE)
        num = lambda v: float(v) if v not in ("", None) else None
        viim = hist[-1]["kuukausi"]
        r = H0 + 3
        hdr(hs, r, ["Kuukausi", "Tiliotteen tilanne", "Päivä", "Menot toteutunut (€)", "Menot ennuste (€)",
                    "Tulot ennuste (€)", "Ennustettu tulos (€)", "Päiväbudjetti loppukuulle (€/pv)", "Tavoite (€)"]); r += 1
        c0 = None
        for h in hist:
            if h["kuukausi"] == viim and c0 is None:
                c0 = r
            put(hs, r, 1, kk_nimi(h["kuukausi"]))
            put(hs, r, 2, datetime.date.fromisoformat(h["tilanne"]), "dd.mm.yyyy")
            put(hs, r, 3, int(float(h["paiva"])))
            for j, k in enumerate(["menot_toteutunut", "menot_ennuste", "tulot_ennuste", "tulos_ennuste", "paivabudjetti", "tavoite"]):
                put(hs, r, 4 + j, num(h[k]), EUR)
            if h["kuukausi"] == viim:
                for cc in range(1, 10):
                    hs.cell(r, cc).fill = PatternFill("solid", fgColor="E2EFDA")
            r += 1
        c1 = r - 1
        if c0 and c1 > c0:
            ch = BarChart(); ch.type = "col"
            from openpyxl.chart import LineChart
            lc = LineChart(); lc.title = f"{kk_nimi(viim)}: ennustettu tulos ja päiväbudjetti"
            lc.add_data(Reference(hs, min_col=7, min_row=c0, max_row=c1)); lc.series[0].tx = SeriesLabel(v="Ennustettu tulos (€)")
            lc.series[0].smooth = False; lc.series[0].marker.symbol = "circle"
            lc.set_categories(Reference(hs, min_col=2, min_row=c0, max_row=c1))
            l2 = LineChart(); l2.add_data(Reference(hs, min_col=8, min_row=c0, max_row=c1))
            l2.series[0].tx = SeriesLabel(v="Päiväbudjetti (€/pv, oikea akseli)")
            l2.series[0].smooth = False; l2.series[0].marker.symbol = "circle"
            l2.y_axis.axId = 200; l2.y_axis.crosses = "max"; l2.y_axis.title = "€/pv"
            muotoile(lc); lc.x_axis.number_format = "dd.mm."
            l2.y_axis.delete = False
            lc += l2
            lc.height = 10; lc.width = 22
            hs.add_chart(lc, f"A{c1 + 3}")
        elif c0:
            put(hs, c1 + 2, 1, "Kaavio piirtyy, kun tälle kuulle on vähintään kaksi ajoa eri tilannepäiviltä.", font=NOTE)

    # --- Tapahtumat: tunnistamattomat korostetaan, apusarake valitun kuukauden suurimmille ostoille
    KELT = PatternFill("solid", fgColor="FFF2CC")
    put(tx, 1, 10, "Apu (valittu kk)")
    for i, x in enumerate(rivit, 2):
        tx.cell(i, 10).value = f'=IF(AND($A{i}=Kuukausi!$B$3,$G{i}="Meno"),-$F{i}+ROW()/10000000,"")'
        if x["cat"] in TUNTEMATTOMAT:
            for cc in range(1, 10):
                tx.cell(i, cc).fill = KELT
    tx.column_dimensions["J"].hidden = True
    APU = f"Tapahtumat!$J$2:$J${last}"

    # --- Kuukausi: valittava kuukausi pudotusvalikosta
    from openpyxl.worksheet.datavalidation import DataValidation
    kv = wb.create_sheet("Kuukausi")
    apu = wb.create_sheet("_apu")
    for i, m in enumerate(nimet, 1):
        apu.cell(i, 1, m)
    apu.sheet_state = "hidden"
    kv["A1"] = "Kuukauden erittely"; kv["A1"].font = T
    kv["A2"] = "Valitse kuukausi keltaisesta solusta (pudotusvalikko). Kaikki luvut, listat ja kaavio päivittyvät."; kv["A2"].font = NOTE
    put(kv, 3, 1, "Kuukausi:", font=B)
    put(kv, 3, 2, nimet[-1], font=Font(name=F, bold=True, size=13))
    kv.cell(3, 2).fill = KELT
    dv = DataValidation(type="list", formula1=f"=_apu!$A$1:$A${len(nimet)}", allow_blank=False)
    kv.add_data_validation(dv); dv.add("B3")
    MS = "$B$3"
    r = 5
    hdr(kv, r, ["Pääluvut", "Summa (€)"]); r += 1; p0 = r
    for lab, kaava, fmt in [
            ("Tulot", f'=SUMIFS({AMT},{MON},{MS},{TYP},"Tulo")', EUR),
            ("Kulut", f'=-SUMIFS({AMT},{MON},{MS},{TYP},"Meno")', EUR),
            ("Palautukset (MobilePay, hyvitykset)", f'=SUMIFS({AMT},{MON},{MS},{TYP},"Palautus")', EUR),
            ("Tulos (tulot − kulut + palautukset)", f"=B{p0}-B{p0 + 1}+B{p0 + 2}", EUR),
            ("Säästöaste", f"=IF(B{p0}=0,0,B{p0 + 3}/B{p0})", PCT),
            ("Sijoitettu (sijoituspalvelut)", f'=-SUMIFS({AMT},{MON},{MS},{TYP},"Sijoitus")', EUR),
            ("Opintolainaa nostettu", f'=SUMIFS({AMT},{MON},{MS},{TYP},"Luotto")', EUR),
            ("Sivuun rajatut (netto)", f'=SUMIFS({AMT},{MON},{MS},{TYP},"Sivuun")', EUR)]:
        put(kv, r, 1, lab, font=B if lab.startswith("Tulos") else N)
        put(kv, r, 2, kaava, fmt, B if lab.startswith("Tulos") else N)
        r += 1
    r += 1
    hdr(kv, r, ["Tulot kategorioittain", "Summa (€)"]); r += 1
    for c in tulokat:
        put(kv, r, 1, c); put(kv, r, 2, f'=SUMIFS({AMT},{MON},{MS},{TYP},"Tulo",{CAT},A{r})', EUR); r += 1
    r += 1
    hdr(kv, r, ["Kulut kategorioittain", "Summa (€)", "Osuus", "Tapahtumia"]); r += 1
    kaikki_t = defaultdict(float)
    for x in rivit:
        if x["type"] == "Meno":
            kaikki_t[x["cat"]] += -x["amt"]
    k0 = r
    for c in sorted(kaikki_t, key=lambda k: -kaikki_t[k]):
        put(kv, r, 1, c)
        put(kv, r, 2, f'=-SUMIFS({AMT},{MON},{MS},{TYP},"Meno",{CAT},A{r})', EUR)
        put(kv, r, 4, f'=COUNTIFS({MON},{MS},{TYP},"Meno",{CAT},A{r})')
        r += 1
    k1 = r - 1
    for rr in range(k0, k1 + 1):
        put(kv, rr, 3, f"=IF($B${r}=0,0,B{rr}/$B${r})", PCT)
    put(kv, r, 1, "Kulut yhteensä", font=B); put(kv, r, 2, f"=SUM(B{k0}:B{k1})", EUR, B)
    put(kv, r, 4, f"=SUM(D{k0}:D{k1})", font=B)
    for cc in range(1, 5):
        kv.cell(r, cc).fill = SUB
    r += 2
    if k1 >= k0:
        ch = BarChart(); ch.type = "bar"; ch.style = 10; ch.title = "Kulut kategorioittain valitussa kuussa (€)"
        ch.add_data(Reference(kv, min_col=2, min_row=k0, max_row=k1))
        ch.set_categories(Reference(kv, min_col=1, min_row=k0, max_row=k1))
        ch.x_axis.scaling.orientation = "maxMin"
        muotoile(ch, legenda=False, arvot=True)
        ch.height = 14; ch.width = 20
        kv.add_chart(ch, "G5")
    # suurimmat ostot
    hdr(kv, r, ["15 suurinta ostosta", "Päivä", "Saaja", "Kategoria", "Summa (€)"]); r += 1
    for nro in range(1, 16):
        put(kv, r, 10, f"=IFERROR(LARGE({APU},{nro}),\"\")")
        put(kv, r, 11, f'=IF(J{r}="","",IFERROR(MATCH(J{r},{APU},0)+1,""))')
        put(kv, r, 1, nro)
        put(kv, r, 2, f'=IF($K{r}="","",INDEX(Tapahtumat!$B:$B,$K{r}))', "dd.mm.yyyy")
        put(kv, r, 3, f'=IF($K{r}="","",INDEX(Tapahtumat!$C:$C,$K{r}))')
        put(kv, r, 4, f'=IF($K{r}="","",INDEX(Tapahtumat!$H:$H,$K{r}))')
        put(kv, r, 5, f'=IF($J{r}="","",ROUND($J{r},2))', EUR)
        r += 1
    r += 1
    # kauppiaat (aputaulukko piilotetulla välilehdellä)
    kp = wb.create_sheet("_kauppiaat")
    kp.sheet_state = "hidden"
    kauppiaat_t = defaultdict(float)
    for x in rivit:
        if x["type"] == "Meno":
            kauppiaat_t[x["merch"]] += -x["amt"]
    kl = col(1 + n)
    put(kp, 1, 1, "Kauppias")
    for i, m in enumerate(nimet):
        put(kp, 1, 2 + i, m)
    put(kp, 1, 2 + n, "Valittu kk")
    for j, me in enumerate(sorted(kauppiaat_t, key=lambda k: -kauppiaat_t[k]), 2):
        put(kp, j, 1, me)
        for i, m in enumerate(nimet):
            put(kp, j, 2 + i, f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Meno",{MERC},$A{j})')
        put(kp, j, 2 + n, f"=INDEX(B{j}:{kl}{j},MATCH(Kuukausi!$B$3,$B$1:${kl}$1,0))+ROW()/10000000")
    kp_last = 1 + len(kauppiaat_t)
    KPV = f"_kauppiaat!${col(2 + n)}$2:${col(2 + n)}${kp_last}"
    hdr(kv, r, ["Kauppiaat, joihin rahaa meni eniten", "Käyntejä", "Summa (€)", "Keskiostos (€)"]); r += 1
    for nro in range(1, 16):
        put(kv, r, 10, f"=IFERROR(LARGE({KPV},{nro}),\"\")")
        put(kv, r, 11, f'=IF(OR(J{r}="",J{r}<0.005),"",MATCH(J{r},{KPV},0)+1)')
        put(kv, r, 1, f'=IF($K{r}="","",INDEX(_kauppiaat!$A:$A,$K{r}))')
        put(kv, r, 2, f'=IF($K{r}="","",COUNTIFS({MON},{MS},{TYP},"Meno",{MERC},A{r}))')
        put(kv, r, 3, f'=IF($K{r}="","",ROUND(J{r},2))', EUR)
        put(kv, r, 4, f'=IF($K{r}="","",IF(B{r}=0,0,C{r}/B{r}))', EUR)
        r += 1
    r += 1
    tagit_kaikki = sorted({x["tunniste"] for x in rivit if x["tunniste"]})
    sivuun_kaikki = sorted({x["cat"] for x in rivit if x["type"] == "Sivuun"})
    if tagit_kaikki or sivuun_kaikki:
        hdr(kv, r, ["Tunnisteet ja sivuun rajatut", "Menot (€)", "Saatu takaisin (€)", "Netto (€)"]); r += 1
        for tg in tagit_kaikki:
            put(kv, r, 1, f"Tunniste: {tg}")
            put(kv, r, 2, f'=-SUMIFS({AMT},{MON},{MS},{TAG},"{tg}",{AMT},"<0")', EUR)
            put(kv, r, 3, f'=SUMIFS({AMT},{MON},{MS},{TAG},"{tg}",{AMT},">0")', EUR)
            put(kv, r, 4, f"=C{r}-B{r}", EUR); r += 1
        for c in sivuun_kaikki:
            put(kv, r, 1, f"Sivuun: {c}")
            put(kv, r, 2, f'=-SUMIFS({AMT},{MON},{MS},{TYP},"Sivuun",{CAT},"{c}",{AMT},"<0")', EUR)
            put(kv, r, 3, f'=SUMIFS({AMT},{MON},{MS},{TYP},"Sivuun",{CAT},"{c}",{AMT},">0")', EUR)
            put(kv, r, 4, f"=C{r}-B{r}", EUR); r += 1
    for c, w in zip("ABCDE", [40, 16, 30, 26, 14]):
        kv.column_dimensions[c].width = w
    kv.column_dimensions["J"].hidden = True
    kv.column_dimensions["K"].hidden = True
    kv.freeze_panes = "A4"

    # --- Sijoitukset
    sj = wb.create_sheet("Sijoitukset")
    sj["A1"] = "Sijoitukset, tulot ja kulut"; sj["A1"].font = T
    sij_t = defaultdict(float)
    for x in rivit:
        if x["type"] == "Sijoitus":
            sij_t[x["merch"]] += -x["amt"]
    palvelut = sorted(sij_t, key=lambda k: -sij_t[k]) or ["Sijoituspalvelu"]
    sj["A2"] = ("Sijoitukset = kaikki siirrot sijoituspalveluihin (" + ", ".join(palvelut) + "). Opintolainan nostot näytetään erikseen, "
                "jotta näet, paljonko sijoituksista on rahoitettu omista tuloista ja paljonko lainalla."); sj["A2"].font = NOTE
    r = 4
    hdr(sj, r, ["Mittari (koko ajanjakso)", "€"]); r += 1; m0 = r
    put(sj, r, 1, "Sijoitettu yhteensä", font=B); put(sj, r, 2, f'=-SUMIFS({AMT},{TYP},"Sijoitus")', EUR, Font(name=F, bold=True, size=13)); r += 1
    put(sj, r, 1, "− Opintolainaa nostettu yhteensä"); put(sj, r, 2, f'=SUMIFS({AMT},{TYP},"Luotto")', EUR); r += 1
    put(sj, r, 1, "Sijoitettu omista tuloista (netto)", font=B); put(sj, r, 2, f"=B{m0}-B{m0 + 1}", EUR, B); r += 1
    put(sj, r, 2, f'=IF(B{r - 1}>=0,"Sijoitukset on rahoitettu omista tuloista tältä osin.","Lainaa on käytetty sijoitusten lisäksi myös kulutukseen tämän verran.")', font=NOTE)
    put(sj, r, 1, ""); r += 1
    put(sj, r, 1, "Tulos yhteensä (tulot − kulut + palautukset)"); put(sj, r, 2,
        f'=SUMIFS({AMT},{TYP},"Tulo")+SUMIFS({AMT},{TYP},"Meno")+SUMIFS({AMT},{TYP},"Palautus")', EUR); r += 2
    n_p = len(palvelut)
    cG = 5 + n_p; cH, cI, cJ, cK = cG + 1, cG + 2, cG + 3, cG + 4
    lG, lH = col(cG), col(cH)
    hdr(sj, r, ["Kuukausi", "Tulot (€)", "Kulut (€)", "Tulos (€)"] + [f"{p_} (€)" for p_ in palvelut] +
        ["Sijoitettu yhteensä (€)", "Opintolainan nostot (€)", "Sijoitettu − laina (€)", "Kumul. sijoitettu (€)",
         "Kumul. laina (€)"]); r += 1
    s0 = r
    for m in nimet:
        put(sj, r, 1, kk_otsikko(m).replace(" (€)", ""))
        put(sj, r, 2, f'=SUMIFS({AMT},{MON},"{m}",{TYP},"Tulo")', EUR)
        put(sj, r, 3, f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Meno")', EUR)
        put(sj, r, 4, f'=B{r}-C{r}+SUMIFS({AMT},{MON},"{m}",{TYP},"Palautus")', EUR)
        for j, p_ in enumerate(palvelut):
            put(sj, r, 5 + j, f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Sijoitus",{MERC},"{p_}")', EUR)
        put(sj, r, cG, f'=-SUMIFS({AMT},{MON},"{m}",{TYP},"Sijoitus")', EUR, B)
        put(sj, r, cH, f'=SUMIFS({AMT},{MON},"{m}",{TYP},"Luotto")', EUR)
        put(sj, r, cI, f"={lG}{r}-{lH}{r}", EUR)
        put(sj, r, cJ, f"=SUM({lG}${s0}:{lG}{r})", EUR)
        put(sj, r, cK, f"=SUM({lH}${s0}:{lH}{r})", EUR)
        r += 1
    s1 = r - 1
    put(sj, r, 1, "Yhteensä", font=B)
    for cc in range(2, cI + 1):
        put(sj, r, cc, f"=SUM({col(cc)}{s0}:{col(cc)}{s1})", EUR, B)
    for cc in range(1, cK + 1):
        sj.cell(r, cc).fill = SUB
    r += 2
    if tav and tav["tavoitteet"]:
        r = sijoitustavoitteet_exceliin(sj, r, tav, kkt, s0, palvelut, cG, cH) + 1
    c1 = BarChart(); c1.type = "col"; c1.style = 10; c1.title = "Tulot, kulut ja sijoitukset kuukausittain (€)"
    for cc, nimi_s, vari in [(2, "Tulot", "1F7A4D"), (3, "Kulut", "B3261E"), (cG, "Sijoitettu", "1F3864")]:
        c1.add_data(Reference(sj, min_col=cc, min_row=s0 - 1, max_row=s1), titles_from_data=True)
        c1.series[-1].graphicalProperties.solidFill = vari
        c1.series[-1].tx = SeriesLabel(v=nimi_s)
    c1.set_categories(Reference(kaavio_ka, min_col=1, min_row=2, max_row=1 + len(nimet)))
    muotoile(c1); c1.height = 10; c1.width = 22
    sj.add_chart(c1, f"A{r}")
    from openpyxl.chart import LineChart
    c2 = LineChart(); c2.title = "Kertymä: sijoitettu vs. opintolaina (€)"
    for cc, nimi_s, vari in [(cJ, "Sijoitettu (kumul.)", "1F3864"), (cK, "Opintolaina (kumul.)", "C26A1B")]:
        c2.add_data(Reference(sj, min_col=cc, min_row=s0 - 1, max_row=s1), titles_from_data=True)
        c2.series[-1].tx = SeriesLabel(v=nimi_s)
        c2.series[-1].graphicalProperties.line.solidFill = vari
        c2.series[-1].graphicalProperties.line.width = 28000
        c2.series[-1].smooth = False
    c2.set_categories(Reference(kaavio_ka, min_col=1, min_row=2, max_row=1 + len(nimet)))
    muotoile(c2); c2.height = 10; c2.width = 18
    sj.add_chart(c2, f"H{r}")
    for cc, w in enumerate([40, 14, 14, 14] + [15] * n_p + [16, 16, 15, 15, 15], 1):
        sj.column_dimensions[col(cc)].width = w

    if tark:
        put(ts, 3, 1, f"{len(tark)} tunnistamatonta tapahtumaa on korostettu keltaisella Tapahtumat-välilehdellä.",
            font=Font(name=F, italic=True, color="9C6500", size=9))

    jarj = ["Yleiskatsaus", "Tämä kuukausi", "Kuukausi", "Sijoitukset", "Tilaukset", "Tapahtumat"]
    wb._sheets = [wb[x] for x in jarj if x in wb.sheetnames] + [w for w in wb.worksheets if w.title not in jarj]
    wb.active = 0
    wb.save(polku)
    return nimet, tark, tdata


def sijoitustavoitteet_exceliin(sj, r, tav, kkt, s0, palvelut, cG, cH):
    """Sijoitustavoitteet Sijoitukset-välilehdelle. Summat ovat kaavoja kuukausitaulukkoon (rivit s0...);
    tahti on kolmen viimeisimmän täyden kuukauden keskiarvo, putki ja arvio lasketaan ohjelmassa."""
    rivi_kk = {m: s0 + i for i, m in enumerate(kkt)}
    nyt_kk = tav["nyt_kk"]
    put(sj, r, 1, f"Sijoitustavoitteet – {kk_nimi(nyt_kk)}", font=Font(name=F, bold=True, size=12)); r += 1
    put(sj, r, 1, "Tavoitteet: tavoitteet.csv. Tässä kuussa ja kertynyt luetaan yllä olevasta taulukosta.", font=NOTE); r += 1
    hdr(sj, r, ["Tavoite", "Tyyppi", "Tavoite (€)", "Takaraja", "Tässä kuussa (€)", "Kertynyt (€)", "Puuttuu (€)",
                "Tarvitaan / kk (€)", "Tahti / kk (€)", "Tilanne"]); r += 1
    for t in tav["tavoitteet"]:
        sar = [col(5 + j) for j, p_ in enumerate(palvelut) if p_.lower() in t["palvelut"]] if t["palvelut"] else [col(cG)]

        def solu(row):
            if not sar:
                return "0"
            return "(" + "+".join(f"{c}{row}" for c in sar) + (f"-{col(cH)}{row}" if t["omat"] else "") + ")"

        def vali(rivit_):
            return "+".join(solu(x) for x in rivit_) if rivit_ else "0"

        omat_rivit = [rivi_kk[m] for m in kkt if m >= t["alku"]]
        taydet = [rivi_kk[m] for m in kkt if t["alku"] <= m < nyt_kk][-3:]
        put(sj, r, 1, t["nimi"], font=B); put(sj, r, 2, t["tyyppi"]); put(sj, r, 3, t["summa"], EUR)
        put(sj, r, 4, kk_nimi(t["takaraja"]) if t["takaraja"] else "")
        put(sj, r, 5, f"={solu(rivi_kk[nyt_kk])}" if nyt_kk in rivi_kk else 0, EUR)
        put(sj, r, 6, f"={vali(omat_rivit)}", EUR)
        if t["tyyppi"] == "Kuukausi":
            put(sj, r, 7, f"=MAX(0,C{r}-E{r})", EUR)
            put(sj, r, 8, f"=C{r}", EUR)
            tila_ = (f"Tavoite täynnä tässä kuussa. " if t["valmis"] else "") + (
                f"Putki: {t['putki']} kk peräkkäin" + (f", {t['osumat']}/{t['osuma_kuukausia']} viime kuukautta" if t["osuma_kuukausia"] else ""))
        else:
            put(sj, r, 7, f"=MAX(0,C{r}-F{r})", EUR)
            if t["kuukausia"]:
                put(sj, r, 8, f"=IF(G{r}=0,0,(G{r}+E{r})/{t['kuukausia']})", EUR)
            else:
                put(sj, r, 8, f"=G{r}" if t["takaraja"] else "", EUR)
            tila_ = ("Valmis!" if t["valmis"] else
                     (("Aikataulussa" if t["aikataulussa"] else "Jäljessä aikataulusta") + ". " if t["takaraja"] else "")
                     + (f"Nykyisellä tahdilla valmis {kk_nimi(t['arvio']).lower()}." if t["arvio"] and t["arvio"] != "valmis" else
                        "Arvio tarkentuu, kun täysiä kuukausia kertyy."))
        put(sj, r, 9, f"=({vali(taydet)})/{len(taydet)}" if taydet else "", EUR)
        put(sj, r, 10, tila_ + (f" ({t['huomio']})" if t["huomio"] else ""), font=NOTE)
        r += 1
    put(sj, r, 1, "Tavoitteet vaativat yhteensä / kk", font=B); put(sj, r, 8, tav["kk_tarve"], EUR, B)
    if tav.get("paallekkaiset"):
        put(sj, r, 10, "Tavoitteet mittaavat osin samoja siirtoja, joten tarpeena on suurin yksittäinen tavoite.", font=NOTE)
    r += 1
    if tav["ehdotus"]:
        put(sj, r, 1, tav["ehdotus"], font=Font(name=F, italic=True, color="9C6500", size=10)); r += 1
    return r


def tulosta_tavoitteet(tav):
    if not tav or not tav["tavoitteet"]:
        return
    print(f"\nSIJOITUSTAVOITTEET – {kk_nimi(tav['nyt_kk'])}")
    for t in tav["tavoitteet"]:
        if t["tyyppi"] == "Kuukausi":
            print(f"  {t['nimi'][:28].ljust(28)} {eur(t['tama_kk']).rjust(8)} / {eur(t['summa'])} tässä kuussa"
                  + ("  ✓" if t["valmis"] else f"  (puuttuu {eur(t['puuttuu'])})") + f"   putki {t['putki']} kk")
        else:
            lisa = ("valmis!" if t["valmis"] else
                    (f"tarvitaan {eur(t['kk_tarve'])}/kk" + (", aikataulussa" if t["aikataulussa"] else ", jäljessä")
                     if t["takaraja"] else "") + (f", tahdilla valmis {kk_nimi(t['arvio']).lower()}" if t["arvio"] and t["arvio"] != "valmis" else ""))
            print(f"  {t['nimi'][:28].ljust(28)} {eur(t['kertynyt']).rjust(8)} / {eur(t['summa'])} ({t['osuus'] * 100:.0f} %)  {lisa.lstrip(', ')}")
    if tav["ehdotus"]:
        print("  " + tav["ehdotus"])


# ---------------------------------------------------------------- päätetuloste

def eur(x):
    return f"{x:,.0f} €".replace(",", " ").replace("-", "−")


def tulosta(rivit, nimet, tark, tiedostot, tdata=(), enn=None, pb=None, testi=None, tav=None, katsaus=None, vuodot=None, rajat=None,
            aset=None, vuosi=None, viikko=None):
    def s(mon, typ):
        return sum(r["amt"] for r in rivit if r["mon"] == mon and r["type"] == typ)
    print(f"\nLuettu {len(tiedostot)} tiliotetta, {len(rivit)} tapahtumaa.\n")
    w = max(len(m) for m in nimet) + 2
    print("Kuukausi".ljust(w) + "Tulot".rjust(10) + "Kulut".rjust(10) + "Palautukset".rjust(13) + "Tulos".rjust(10))
    print("-" * (w + 43))
    for m in nimet:
        tu, ku, mp = s(m, "Tulo"), -s(m, "Meno"), s(m, "Palautus")
        print(m.ljust(w) + eur(tu).rjust(10) + eur(ku).rjust(10) + eur(mp).rjust(13) + eur(tu - ku + mp).rjust(10))
    vika = nimet[-1]
    edel = nimet[-2] if len(nimet) > 1 else None
    kat = defaultdict(float); kat0 = defaultdict(float)
    for r in rivit:
        if r["type"] == "Meno":
            if r["mon"] == vika:
                kat[r["cat"]] -= r["amt"]
            elif r["mon"] == edel:
                kat0[r["cat"]] -= r["amt"]
    print(f"\nSuurimmat kulut, {vika}" + (f" (muutos vs. {edel.split()[0].lower()})" if edel else "") + ":")
    for c in sorted(kat, key=lambda k: -kat[k])[:6]:
        mu = f"   ({'+' if kat[c] - kat0[c] >= 0 else ''}{eur(kat[c] - kat0[c])})" if edel else ""
        print(f"  {c[:34].ljust(34)} {eur(kat[c]).rjust(9)}{mu}")
    sivuun = [r for r in rivit if r["type"] == "Sivuun"]
    if sivuun:
        print(f"\nSivuun rajattu (ei lasketa): {len(sivuun)} tapahtumaa, netto {eur(sum(r['amt'] for r in sivuun))}")
    if pb:
        print("\n" + "=" * 60)
        if pb["alkamassa"]:
            print(f"PÄIVÄBUDJETTI – {pb['nimi']}:  {eur(pb['pv_koko'])}/pv  ({eur(pb['pv_koko'] * 7)}/vk)")
        else:
            print(f"PÄIVÄBUDJETTI – {pb['nimi']}:  {eur(pb['pv_jalj'])}/pv loppukuulle ({pb['jalj']} pv)")
            if pb["pv_jalj"] < 0:
                nolla = dict(pb["skenaariot"]).get(0.0)
                print(f"  Tavoite ei täyty enää tässä kuussa. Nollatulokseen: {eur(nolla)}/pv" if nolla and nolla > 0 else
                      f"  Kuukausi jää miinukselle, vaikka muuttuviin menoihin ei kuluisi enää mitään (paras tulos {eur(pb['paras_tulos'])})")
            ero = pb["sallittu_nyt"] - pb["muuttuvat_nyt"]
            print(f"  Tähän mennessä {'säästössä' if ero >= 0 else 'yli budjetin'} {eur(abs(ero))}")
        print(f"  Tavoite {eur(pb['tavoite'])}, tulot {eur(pb['tulot'])}, kiinteät menot {eur(pb['kiinteat'])}"
              + (f", varaus {eur(pb['varaus'])}" if pb["varaus"] else ""))
        for nimi_o, summa_o in budjettirivit_oikaisuista(pb["oikaisut"]):
            print(f"  {nimi_o}: {eur(summa_o)}")
        print(f"  Vertailu: muuttuvat menot ovat olleet keskimäärin {eur(pb['ed_pv'])}/pv")
        print("=" * 60)
    if enn:
        print(f"\nENNUSTE – {enn['nimi']}" + (" (kuukausi päättynyt)" if enn["valmis"] else
              f" (tilanne {enn['tilanne']:%d.%m.}, {enn['jalj']} päivää jäljellä)"))
        print(f"  Menot: toteutunut {eur(enn['menot_act'])}, ennuste koko kuulle {eur(enn['menot_enn'])}")
        print(f"  Tulot: toteutunut {eur(enn['act_tulo'])}, ennuste {eur(enn['tulot_enn'])}"
              + (f"  (+ palautukset {eur(enn['palautukset'])})" if enn["palautukset"] else ""))
        print(f"  Ennustettu tulos: {eur(enn['tulos_enn'])}   (tavoite {eur(enn['tavoite'])})")
        if not enn["valmis"]:
            print(f"  Todennäköinen vaihteluväli (80 %): {eur(enn['tulos_ala'])} … {eur(enn['tulos_yla'])}")
        if testi:
            mae = sum(abs(x["virhe"]) for x in testi) / len(testi)
            print(f"  Luotettavuus: aiempien kuukausien testeissä keskivirhe ±{eur(mae)}, "
                  f"vaihteluväli osui {sum(x['osui'] for x in testi)}/{len(testi)} kertaa")
        if enn["jalj"]:
            print(f"  Tavoitteeseen pääsemiseksi muuttuviin menoihin saa käyttää {eur(enn['paivabudjetti'])}/pv"
                  f" (nykyinen tahti {eur(enn['nykytahti'])}/pv)")
        for typ, me, kat, sm in enn["odotettavat"]:
            print(f"    odotettavissa: {('+' if typ == 'Tulo' else '−')} {me[:28].ljust(28)} {eur(sm).rjust(8)}")
    if tdata:
        vika = nimet[-1]
        akt = [t for t in tdata if t["taso"] == 1]
        print(f"\nTilaukset: aktiivisia {len(akt)}, yhteensä noin {eur(sum(t['kk_kulu'] for t in akt))}/kk")
        for t in tdata:
            mk = {3: "!!", 2: "? ", 1: "  ", 0: "- "}[t["taso"]]
            sm = f"{t['kk_kulu']:.2f} €/kk".replace(".", ",") if t["kk_kulu"] else ""
            pv = f"{t['vika_pvm']:%d.%m.}" if t["vika_pvm"] else ""
            print(f" {mk} {t['nimi'][:20].ljust(20)} {t['tila'][:44].ljust(44)} {pv.rjust(6)} {sm.rjust(12)}")
    tulosta_rajat(rajat)
    tulosta_katsaus(katsaus)
    tulosta_vuodot(vuodot)
    tulosta_tavoitteet(tav)
    if aset and tav:
        tulosta_tulevaisuus(rivit, aset, tav["nyt_kk"])
    tulosta_vuosi(vuosi)
    tulosta_viikko(viikko)
    if tark:
        print(f"\nTarkistettavaa: {len(tark)} tunnistamatonta tapahtumaa (korostettu Tapahtumat-välilehdellä):")
        for x in tark[-8:]:
            print(f"  {x['date']:%d.%m.%Y}  {(x['payee'] if x['amt'] < 0 else x['payer'])[:30].ljust(30)} {eur(x['amt']).rjust(8)}")
    print(f"\nExcel tallennettu: {TULOS}\n")


# ---------------------------------------------------------------- tuntemattomien kauppojen kysely

def ehdota_hakusana(nimi):
    """'HESBURGER 11203' -> 'HESBURGER': poistetaan lopusta numeroita sisältävät osat."""
    osat = nimi.upper().split()
    while len(osat) > 1 and re.search(r"\d", osat[-1]):
        osat.pop()
    return " ".join(osat).replace(";", "").replace(",", "")


def lisaa_kategoriatiedostoon(kategoria, hakusana, uusi_ryhma=None, tyyppi="Meno", suunta="-", ensin=False):
    """Lisää hakusanan olemassa olevalle kategoriariville tai luo uuden kategoriarivin.
    Uusi meno lisätään ennen yleistä Muut-riviä; muut tyypit (tulot, siirrot...) ennen ensimmäistä Meno-riviä,
    koska rivit luetaan ylhäältä alas ja ensimmäinen osuma ratkaisee.

    ensin=True (ostoksen siirto puhelimesta, siirra_hakusanalla): sääntö menee ennen kaikkia sääntöjä, jotka voivat osua
    menoon (suunta - tai tyhjä), jotta se voittaa kaupan aiemman säännön; täsmälleen sama hakusana poistetaan muilta
    riveiltä. Jos ensimmäinen menoon osuva rivi on jo saman kategorian, sana lisätään siihen; muuten uusi rivi saa
    kategorian ensimmäisen rivin ryhmän ja tiivistelmän (kategorian tiedot luetaan ensimmäiseltä riviltä)."""
    polku = os.path.join(KANSIO, "kategoriat.csv")
    with open(polku, encoding="utf-8-sig") as f:
        rivit = f.read().splitlines()
    on_saanto = lambda r: len(r.split(";")) >= 6 and not r.lstrip().startswith("#") and not r.startswith("tyyppi;")  # noqa: E731
    if ensin:
        hs = hakusana.upper()
        malli = None
        for i, r in enumerate(rivit):
            if not on_saanto(r):
                continue
            o = r.split(";")
            if o[1] == kategoria and malli is None:
                malli = o
            sanat = [x for x in o[5].split(",") if x != ""]
            if any(x.upper() == hs for x in sanat):
                o[5] = ",".join(x for x in sanat if x.upper() != hs)
                rivit[i] = ";".join(o)
        ix = next((i for i, r in enumerate(rivit) if on_saanto(r) and r.split(";")[4] in ("-", "")), None)
        if ix is None:
            ix = len(rivit)
        o = rivit[ix].split(";") if ix < len(rivit) else None
        if o and o[1] == kategoria and o[4] == "-":
            o[5] = (o[5] + "," + hakusana) if o[5] else hakusana
            rivit[ix] = ";".join(o)
        else:
            ryhma, tiiv = (malli[2], malli[3]) if malli else ((uusi_ryhma or "Toistuva") if tyyppi == "Meno" else "", "")
            rivit.insert(ix, f"{malli[0] if malli else tyyppi};{kategoria};{ryhma};{tiiv};-;{hakusana}")
        _kirjoita_rivit("kategoriat.csv", rivit)
        return
    for i, r in enumerate(rivit):
        o = r.split(";")
        if len(o) >= 6 and not r.lstrip().startswith("#") and o[1] == kategoria and o[0] != "tyyppi":
            o[5] = (o[5] + "," + hakusana) if o[5] else hakusana
            rivit[i] = ";".join(o)
            break
    else:
        if tyyppi == "Meno":
            uusi = f"Meno;{kategoria};{uusi_ryhma or 'Toistuva'};{kategoria};-;{hakusana}"
            ix = next((i for i, r in enumerate(rivit) if r.startswith("Meno;Muut;")), len(rivit))
        else:
            uusi = f"{tyyppi};{kategoria};;;{suunta};{hakusana}"
            ix = next((i for i, r in enumerate(rivit) if r.startswith("Meno;")), len(rivit))
        rivit.insert(ix, uusi)
    with open(polku, "w", encoding="utf-8") as f:
        f.write("\n".join(rivit) + "\n")


ISOT_HANKINNAT = "Isot hankinnat"


def isot_menot(rivit, meta, kuukausia=2, raja=50.0, kiinteat=()):
    """Viimeisten kuukausien isot menot, joita ei ole vielä merkitty kertaluonteisiksi (Nuuka-valikko: iso ostos).
    Esim. iso ostos käteisnostoilla: nostot näkyvät arjen menoina ja sotkevat ennusteen ja vertailut."""
    kkt = sorted({r["kk"] for r in rivit})[-kuukausia:]
    return sorted((r for r in rivit if r["kk"] in kkt and r["type"] == "Meno" and -r["amt"] >= raja
                   and r["cat"] not in kiinteat and meta.get(r["cat"], {}).get("ryhma") != "Kertaluonteinen"),
                  key=lambda r: (r["date"], r["amt"]))


def merkitse_kertaluonteiseksi(valitut, selite="", kategoria=ISOT_HANKINNAT):
    """Merkitsee valitut tiliotteen rivit kertaluonteiseksi menoksi: luo kategorian (ryhmä Kertaluonteinen, ei hakusanoja)
    ja lisää poikkeukset.csv:hen rivin per tapahtuma (kuukausi + nimi + täsmälleen sama summa), joten muut saman
    kaupan tai tulevat nostot eivät muutu. Kuun tulos ei muutu, mutta ostosta ei käytetä ennusteen opetusaineistona
    eikä arjen menojen vertailuissa. Palauttaa lisättyjen poikkeusten määrän."""
    _, meta = lue_kategoriat()
    if kategoria not in meta:
        lisaa_kategoriatiedostoon(kategoria, "", "Kertaluonteinen")
    return lisaa_poikkeukset(valitut, kategoria, "Meno", selite)


def lisaa_poikkeukset(valitut, kategoria, tyyppi="Meno", selite=""):
    """Yksi poikkeukset.csv-rivi per tiliotteen rivi (kuukausi + nimi + täsmälleen sama summa ±0,005), joten muut saman
    kaupan rivit eivät muutu. Palauttaa lisättyjen rivien määrän (sama rivi ei tule kahdesti)."""
    polku = os.path.join(KANSIO, "poikkeukset.csv")
    if os.path.exists(polku):
        with open(polku, encoding="utf-8-sig") as f:
            rivit = f.read().splitlines()
    else:
        rivit = ["kuukausi;hakusana;summa_min;summa_max;tyyppi;kategoria;tunniste;selite"]
    selite = selite.replace(";", ",").strip()
    lisatty = 0
    for r in valitut:
        sana = next((x for x in (r["payee"] if r["amt"] < 0 else r["payer"], r["lji"])
                     if x and x.strip() not in ("-", "")), "").replace(";", " ").strip()
        uusi = f"{r['kk']};{sana};{r['amt'] - 0.005:.3f};{r['amt'] + 0.005:.3f};{tyyppi};{kategoria};;{selite}"
        if uusi not in rivit:
            rivit.append(uusi)
            lisatty += 1
    _kirjoita_rivit("poikkeukset.csv", rivit)
    return lisatty


def kategorioiden_nimet():
    """Kaikki kategoriat: kategoriat.csv:n rivit ja poikkeukset.csv:ssä annetut (esim. "Matka: kavereiden osuudet")."""
    nimet = list(lue_kategoriat()[1])
    if os.path.exists(os.path.join(KANSIO, "poikkeukset.csv")):
        nimet += [p["kategoria"] for p in lue_poikkeukset() if p["kategoria"] and p["kategoria"] not in nimet]
    return list(dict.fromkeys(nimet))


def _kirjoita_rivit(nimi, rivit):
    with open(os.path.join(KANSIO, nimi), "w", encoding="utf-8") as f:
        f.write("\n".join(rivit) + "\n")


def yhdista_kategoriat(lahteet, kohde):
    """Yhdistää kategoriat (esim. matkakulujen eri kategoriat) kohdekategoriaan (esim. Matkat ja majoitus):
    - kategoriat.csv: lähteiden hakusanat siirtyvät kohteen riville ja lähderivit poistuvat (jos kohteella ei ole
      riviä, ensimmäinen lähderivi nimetään kohteeksi)
    - poikkeukset.csv: kategoria vaihtuu kohteeksi (tyyppi, esim. Sivuun, säilyy)
    - rajat.csv: lähteen raja siirtyy kohteelle, jos kohteella ei ole omaa
    - asetukset.csv: kiinteiden menojen listassa lähde korvataan kohteella
    Palauttaa yhteenvedon muutoksista."""
    lahteet = [x for x in lahteet if x and x != kohde]
    tulos = dict(hakusanat=0, kategoriarivit=0, poikkeukset=0, rajat=0, kiinteat=0)
    if not lahteet:
        return tulos
    lue = lambda n: open(os.path.join(KANSIO, n), encoding="utf-8-sig").read().splitlines()  # noqa: E731
    on_data = lambda r: r.strip() and not r.lstrip().startswith("#")  # noqa: E731
    # kategoriat.csv
    rivit = lue("kategoriat.csv")
    sanat, poistettavat = [], []
    for i, r in enumerate(rivit):
        o = r.split(";")
        if on_data(r) and len(o) >= 6 and o[1] in lahteet:
            sanat += [w for w in o[5].split(",") if w]
            poistettavat.append(i)
    kohde_i = next((i for i, r in enumerate(rivit) if on_data(r) and len(r.split(";")) >= 6 and r.split(";")[1] == kohde), None)
    if kohde_i is None and poistettavat:
        kohde_i = poistettavat.pop(0)
        o = rivit[kohde_i].split(";")
        o[1] = kohde
        o[3] = kohde if o[3] in lahteet or not o[3] else o[3]
        o[5] = ""
        rivit[kohde_i] = ";".join(o)
    if kohde_i is not None and (sanat or poistettavat):
        o = rivit[kohde_i].split(";")
        vanhat = [w for w in o[5].split(",") if w]
        uudet = [w for w in sanat if w.upper() not in {v.upper() for v in vanhat}]
        o[5] = ",".join(vanhat + list(dict.fromkeys(uudet)))
        rivit[kohde_i] = ";".join(o)
        tulos["hakusanat"] = len(set(uudet))
    tulos["kategoriarivit"] = len(poistettavat)
    rivit = [r for i, r in enumerate(rivit) if i not in set(poistettavat)]
    _kirjoita_rivit("kategoriat.csv", rivit)
    # poikkeukset.csv
    if os.path.exists(os.path.join(KANSIO, "poikkeukset.csv")):
        rivit = lue("poikkeukset.csv")
        otsikko_i = next((i for i, r in enumerate(rivit) if on_data(r)), None)
        if otsikko_i is not None:
            sarakkeet = [x.strip() for x in rivit[otsikko_i].split(";")]
            k = sarakkeet.index("kategoria") if "kategoria" in sarakkeet else None
            for i, r in enumerate(rivit):
                o = r.split(";")
                if k is not None and i > otsikko_i and on_data(r) and len(o) > k and o[k].strip() in lahteet:
                    o[k] = kohde
                    rivit[i] = ";".join(o)
                    tulos["poikkeukset"] += 1
            _kirjoita_rivit("poikkeukset.csv", rivit)
    # rajat.csv
    if os.path.exists(os.path.join(KANSIO, "rajat.csv")):
        rivit = lue("rajat.csv")
        kohteella = any(on_data(r) and r.split(";")[0].strip() == kohde for r in rivit)
        uudet = []
        for r in rivit:
            o = r.split(";")
            if on_data(r) and o[0].strip() in lahteet:
                tulos["rajat"] += 1
                if not kohteella:
                    o[0] = kohde
                    uudet.append(";".join(o))
                    kohteella = True
                continue
            uudet.append(r)
        _kirjoita_rivit("rajat.csv", uudet)
    # asetukset.csv: kiinteät menot
    kiinteat = lue_asetukset()["kiinteat"]
    if any(x in kiinteat for x in lahteet) and os.path.exists(os.path.join(KANSIO, "asetukset.csv")):
        uusi = list(dict.fromkeys(kohde if x in lahteet else x for x in kiinteat))
        rivit = [("kiinteat;" + ",".join(uusi)) if r.split(";")[0].strip().lower() == "kiinteat" else r
                 for r in lue("asetukset.csv")]
        _kirjoita_rivit("asetukset.csv", rivit)
        tulos["kiinteat"] = 1
    return tulos


def lisaa_kiinteisiin(kategoria):
    """Lisää kategorian asetukset.csv:n kiinteiden menojen listaan (kiinteat;A,B,...). Muut rivit säilyvät."""
    polku = os.path.join(KANSIO, "asetukset.csv")
    nykyiset = lue_asetukset()["kiinteat"]
    if kategoria in nykyiset:
        return
    uusi = "kiinteat;" + ",".join(nykyiset + [kategoria])
    rivit = open(polku, encoding="utf-8-sig").read().splitlines() if os.path.exists(polku) else ["asetus;arvo"]
    ix = next((i for i, r in enumerate(rivit) if r.split(";")[0].strip().lower() == "kiinteat"), None)
    if ix is None:
        rivit.append(uusi)
    else:
        rivit[ix] = uusi
    with open(polku, "w", encoding="utf-8") as f:
        f.write("\n".join(rivit) + "\n")


# Uuden kategorian tyypit kyselyssä: (näkyvä nimi, tyyppi, menon ryhmä, kiinteä meno)
UUDET_MENOT = [("Arjen meno (ruoka, harrastukset... – lasketaan päiväbudjettiin)", "Meno", "Toistuva", False),
               ("Kiinteä kuukausimeno (vuokra, puhelin, vakuutus kuukausittain)", "Meno", "Toistuva", True),
               ("Kertaluonteinen meno (matkat, isot hankinnat)", "Meno", "Kertaluonteinen", False),
               ("Sijoitus (sijoituspalvelu)", "Sijoitus", None, False),
               ("Siirto omalle tilille (ei meno)", "Oma siirto", None, False),
               ("Ei lasketa ollenkaan", "Sivuun", None, False)]
UUDET_TULOT = [("Palautus tai hyvitys (oma lohko, ei lasketa tuloksi)", "Palautus", None, False),
               ("Tulo (palkka, tuki, myynti)", "Tulo", None, False),
               ("Opintolainan nosto", "Luotto", None, False),
               ("Siirto omalta tililtä (ei tulo)", "Oma siirto", None, False),
               ("Ei lasketa ollenkaan", "Sivuun", None, False)]


def _kysy(teksti):
    try:
        return input(teksti).strip()
    except EOFError:
        return None


def _numerolista(vaihtoehdot):
    puoli = (len(vaihtoehdot) + 1) // 2
    for i in range(puoli):
        vasen = f"{i + 1:>3}) {vaihtoehdot[i]}"
        oikea = f"{i + 1 + puoli:>3}) {vaihtoehdot[i + puoli]}" if i + puoli < len(vaihtoehdot) else ""
        print(vasen[:40].ljust(42) + oikea)


def tuntemattomat(rivit):
    """Tunnistamattomat menot (kategoria Muut) saajan mukaan ryhmiteltynä: nimi, kpl, summa, enintään 3 esimerkkiä
    ja hakusanaehdotus. Järjestys on rivien järjestys (ensimmäinen esiintyminen)."""
    ryhmat = OrderedDict()
    for r in rivit:
        if r["type"] == "Meno" and r["cat"] == "Muut":
            ryhmat.setdefault(r["payee"], []).append(r)
    return [dict(nimi=nimi, kpl=len(rr), summa=sum(x["amt"] for x in rr),
                 esimerkit=[dict(pvm=x["date"].isoformat(), summa=x["amt"]) for x in rr[:3]],
                 ehdotus=ehdota_hakusana(nimi))
            for nimi, rr in ryhmat.items()]


def menokategoriat(meta):
    """Kategoriat, joista tunnistamaton meno voidaan valita."""
    return [k for k, m in meta.items() if m["tyyppi"] in ("Meno", "Sijoitus", "Oma siirto", "Sivuun") and k != "Muut"]


def tallenna_luokitus(nimi, kategoria, hakusana=None, uusi_tyyppi=None):
    """Tallentaa saajalle hakusanan kategoriaan. uusi_tyyppi = 1-pohjainen indeksi UUDET_MENOT-listaan
    (luo uuden kategorian). Palauttaa tallennetun hakusanan."""
    kategoria = (kategoria or "").replace(";", "").replace(",", " ").strip()
    if not kategoria:
        raise ValueError("Kategoria puuttuu")
    hs = (hakusana or "").upper().replace(";", "").replace(",", "").strip() or ehdota_hakusana(nimi)
    tyyppi, ryhma, kiintea, suunta = "Meno", None, False, "-"
    if uusi_tyyppi is not None:
        if not 1 <= uusi_tyyppi <= len(UUDET_MENOT):
            raise ValueError("Tuntematon kategoriatyyppi")
        _, tyyppi, ryhma, kiintea = UUDET_MENOT[uusi_tyyppi - 1]
        if tyyppi in ("Oma siirto", "Sivuun"):
            suunta = ""
    else:
        tyyppi = lue_kategoriat()[1].get(kategoria, {}).get("tyyppi", "Meno")
    lisaa_kategoriatiedostoon(kategoria, hs, ryhma, tyyppi, suunta)
    if kiintea:
        lisaa_kiinteisiin(kategoria)
    return hs


def kysy_tuntemattomat(rivit, meta):
    """Kysyy analyysin alussa tunnistamattomien menojen kategorian. Kategorian voi valita listasta tai luoda uuden (0).
    Tunnistamattomia plussia (palautukset, hyvitykset) ei kysytä: ne menevät kaikki samaan kategoriaan
    PALAUTUS_MUUT. Vastaukset tallentuvat kategoriat.csv:hen, joten samaa ei kysytä uudelleen."""
    tunt = tuntemattomat(rivit)
    if not tunt:
        return False
    menokat = menokategoriat(meta)
    tulokat = [k for k, m in meta.items() if m["tyyppi"] in ("Tulo", "Palautus", "Luotto", "Oma siirto", "Sivuun")
               and k not in ("Muut tulot", PALAUTUS_MUUT)]
    yht = sum(x["kpl"] for x in tunt)
    print("\n" + "=" * 60)
    print(f"UUSIA TUNNISTAMATTOMIA MENOJA: {len(tunt)} saajaa, {yht} tapahtumaa")
    print("Valitse kategoria numerolla, tai 0 = luo uusi kategoria.")
    print("Enter = ohita tällä kertaa (näkyy keltaisena Excelissä), q = lopeta kysely.")
    print(f"(Tunnistamattomat plussat menevät automaattisesti kategoriaan {PALAUTUS_MUUT}, niitä ei kysytä.)")
    print("=" * 60)
    muutettu = False
    viestit = {}
    for r in rivit:
        if r["type"] == "Meno" and r["cat"] == "Muut" and r.get("msg") and r["msg"] != "-":
            viestit.setdefault((r["payee"], r["date"].isoformat(), r["amt"]), r["msg"])
    for tk in tunt:
        laji, nimi = "meno", tk["nimi"]
        kat = menokat
        print("\n" + "-" * 60)
        print(f"MENO: {nimi}   ({tk['kpl']} kpl, yhteensä {eur(tk['summa'])})")
        for x in tk["esimerkit"]:
            pv = datetime.date.fromisoformat(x["pvm"])
            viesti = viestit.get((nimi, x["pvm"], x["summa"]))
            print(f"   {pv:%d.%m.%Y}  {eur(x['summa'])}" + (f"   {viesti[:30]}" if viesti else ""))
        print("  0) + Uusi kategoria")
        _numerolista(kat)
        v = _kysy("Valinta: ")
        if v is None or v.lower() == "q":
            break
        if v == "":
            continue
        uusi_tyyppi, kiintea = None, False
        if v == "0":
            valittu = (_kysy("Uuden kategorian nimi: ") or "").replace(";", "").replace(",", " ").strip()
            if not valittu:
                print("Ei nimeä, ohitetaan.")
                continue
            tyypit = UUDET_MENOT if laji == "meno" else UUDET_TULOT
            print("Millainen kategoria?")
            for i, (teksti, *_ ) in enumerate(tyypit, 1):
                print(f"  {i}) {teksti}")
            t = _kysy("Tyyppi [1]: ")
            if t is None:
                break
            t = int(t) if t.isdigit() and 1 <= int(t) <= len(tyypit) else 1
            uusi_tyyppi = t
            _, tyyppi, ryhma, kiintea = tyypit[t - 1]
            kat.append(valittu)
            meta[valittu] = dict(tyyppi=tyyppi, ryhma=ryhma or "Toistuva", tiivistelma=valittu)
        elif v.isdigit() and 1 <= int(v) <= len(kat):
            valittu = kat[int(v) - 1]
        else:
            print("Tuntematon valinta, ohitetaan.")
            continue
        oletus = tk["ehdotus"]
        hs = _kysy(f"Hakusana [{oletus}] (Enter = hyväksy): ")
        if hs is None:
            break
        hs = tallenna_luokitus(nimi, valittu, hs or oletus, uusi_tyyppi)
        muutettu = True
        print(f"  -> '{hs}' tallennettu kategoriaan {valittu}" + (" (kiinteä meno)" if kiintea else ""))
    return muutettu


def tuo_latauksista(tulosta_=print):
    """Tuo uudet tiliotteet asetuksen tiliotteiden_tuonti kansiosta (oletus Lataukset). 'pois' = ei tuontia."""
    kansio = lue_asetukset().get("tiliotteiden_tuonti") or "~/Downloads"
    if kansio.lower() in ("pois", "ei", "-") or os.environ.get("NUUKA_EI_TUONTIA"):   # testit eivät koske Latauksiin
        return []
    try:
        tulokset = tuo_tiliotteet(kansio)
    except OSError as e:     # esim. macOS ei salli Latauksia taustaohjelmalle
        tulosta_(f"Tiliotteiden tuonti kansiosta {kansio} ei onnistunut: {e}")
        return []
    for nimi, tulos in tulokset:
        tulosta_(f"Tiliote {nimi} kansiosta {kansio}: {tulos}")
    return tulokset


def _laske(rivit, meta):
    """Ennuste, päiväbudjetti, vuosimenojen alku ja ennustehistoria (ei Exceliä, ei tulostusta)."""
    tilconf = lue_tilaukset()
    aset = lue_asetukset()
    enn = laske_ennuste(rivit, meta, tilconf, aset)
    pb = laske_paivabudjetti(rivit, meta, tilconf, aset, enn)
    if varmista_vuosimenojen_alku(pb["kohde"]):
        aset = lue_asetukset()
        pb = laske_paivabudjetti(rivit, meta, tilconf, aset, enn)
    hist = paivita_historia(enn, pb)
    return tilconf, aset, enn, pb, hist


def paivita_tiedot(tanaan=None):
    """Sama ketju kuin main() ilman Exceliä ja tulostusta: lue, luokittele, ennusta, laske päiväbudjetti ja
    tallenna ennustehistoria. Ei tiliotteita -> {"rivit": 0, "tuntemattomat": 0}.
    `tanaan` on varattu rajapinnassa; ketju päättelee tilannepäivän tiliotteesta, joten sitä ei käytetä."""
    tuo_latauksista()
    if not _tiliotteita():
        return {"rivit": 0, "tuntemattomat": 0}
    saannot, meta = lue_kategoriat()
    rivit, _ = lue_tiliotteet()
    luokittele(rivit, saannot, meta, lue_poikkeukset(), lue_kauppiaat())
    _laske(rivit, meta)
    return {"rivit": len(rivit), "tuntemattomat": len(tuntemattomat(rivit))}


def _tiliotteita():
    return os.path.isdir(TILIOTTEET) and any(f.lower().endswith((".csv", ".xlsx", ".xlsm")) and not f.startswith(("~$", "."))
                                             for f in os.listdir(TILIOTTEET))


def main():
    tuo_latauksista()
    saannot, meta = lue_kategoriat()
    rivit, tiedostot = lue_tiliotteet()
    poik, kaup = lue_poikkeukset(), lue_kauppiaat()
    luokittele(rivit, saannot, meta, poik, kaup)
    interaktiivinen = (sys.stdin.isatty() or "--kysy" in sys.argv) and "--ei-kysy" not in sys.argv
    if interaktiivinen and kysy_tuntemattomat(rivit, meta):
        saannot, meta = lue_kategoriat()
        luokittele(rivit, saannot, meta, poik, kaup)
    try:
        tilconf, aset, enn, pb, hist = _laske(rivit, meta)
        testi = testaa_ennuste(rivit, meta, aset)
        tav = tavoitetiedot(rivit, lue_tavoitteet(), pb["kohde"], aset["saastotavoite"])
        nimet, tark, tdata = tee_excel(rivit, meta, TULOS, tilconf, enn, pb, hist, testi, aset, tav)
    except PermissionError:
        sys.exit(f"En voi tallentaa tiedostoa {TULOS}. Sulje se Excelistä ja aja uudelleen.")
    tulosta(rivit, nimet, tark, tiedostot, tdata, enn, pb, testi, tav, kuukausikatsaus(rivit, meta, aset, pb["kohde"]),
            vuototarkistus(rivit, meta, aset, tilconf), rajat_paatteelle(rivit, meta, aset, enn), aset,
            vuosikatsaus(rivit, meta, aset, pb["kohde"], tilconf), viikkokatsaus(rivit, meta, aset, datetime.date.today()))
    if "--ei-avaa" not in sys.argv:
        if sys.platform == "darwin":
            subprocess.call(["open", TULOS])
        elif sys.platform == "win32":
            os.startfile(TULOS)  # noqa: S606 – avaa Excelin Windowsissa


if __name__ == "__main__":
    main()
