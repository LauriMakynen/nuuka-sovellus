"""
Säästösovelluksen laskenta. Käyttää kuluanalyysi.py:n luokittelua, ennustetta ja päiväbudjettia,
ja lisää päälle pikakirjaukset (puhelimella kirjatut ostot, jotka eivät vielä näy tiliotteella).
"""
import calendar
import csv
import datetime
import os
import sys
import uuid
from collections import defaultdict

SOVELLUS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(SOVELLUS))
import kuluanalyysi as ka  # noqa: E402
KANSIO = ka.KANSIO  # datakansio (KULUANALYYSI_DATA tai ohjelman kansio)

# Sovelluksen omat tiedostot (pikakirjaukset, PIN, varmenteet). SAASTO_DATA vaihtaa kansion (testit).
DATA = os.path.abspath(os.environ.get("SAASTO_DATA") or os.path.join(SOVELLUS, "data"))
PIKA = os.path.join(DATA, "pikakirjaukset.csv")
PIKA_KENTAT = ["id", "pvm", "aika", "summa", "kategoria", "selite", "kateinen", "luotto"]   # 1 = maksettu käteisellä / luottokortilla
os.makedirs(DATA, exist_ok=True)


# ---------------------------------------------------------------- pikakirjaukset

def lue_pikakirjaukset(polku=None):
    """Pikakirjaukset tiedostosta (oletus PIKA; siirto lukee toisen tiedoston samoilla säännöillä)."""
    polku = polku or PIKA
    if not os.path.exists(polku):
        return []
    with open(polku, encoding="utf-8") as f:
        out = []
        for r in csv.DictReader(f, delimiter=";"):
            try:
                out.append(dict(id=r["id"], pvm=datetime.date.fromisoformat(r["pvm"]), aika=r.get("aika", ""),
                                summa=float(r["summa"]), kategoria=r["kategoria"], selite=r.get("selite", ""),
                                kateinen=(r.get("kateinen") or "") == "1", luotto=(r.get("luotto") or "") == "1"))
            except (ValueError, KeyError):
                continue
        return out


def _tallenna(kirjaukset):
    tmp = PIKA + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=PIKA_KENTAT, delimiter=";")
        w.writeheader()
        for k in kirjaukset:
            w.writerow(dict(id=k["id"], pvm=k["pvm"].isoformat(), aika=k["aika"], summa=f"{k['summa']:.2f}",
                            kategoria=k["kategoria"], selite=k["selite"], kateinen="1" if k.get("kateinen") else "",
                            luotto="1" if k.get("luotto") else ""))
    os.replace(tmp, PIKA)


def lisaa_pikakirjaus(summa, kategoria, selite="", pvm=None, kid=None, aika=None, kateinen=False, luotto=False):
    """Lisää pikakirjauksen. Sama id lisätään vain kerran (puhelimen synkronointi voi lähettää uudelleen)."""
    k = lue_pikakirjaukset()
    if kid and any(x["id"] == kid for x in k):
        return False
    nyt = datetime.datetime.now()
    k.append(puhdista_kirjaus(dict(id=kid or uuid.uuid4().hex[:10], pvm=pvm or nyt.date(),
                                   aika=aika or nyt.strftime("%H:%M"), summa=summa, kategoria=kategoria,
                                   selite=selite, kateinen=kateinen, luotto=luotto)))
    _tallenna(k)
    return True


def puhdista_kirjaus(k):
    """Pikakirjaus tallennettavaan muotoon: id enintään 40 merkkiä, summa positiivinen, ei puolipisteitä eikä
    rivinvaihtoja kategoriassa tai selitteessä (selite enintään 60 merkkiä)."""
    return dict(id=str(k["id"])[:40], pvm=k["pvm"], aika=str(k.get("aika") or "")[:5], summa=round(abs(k["summa"]), 2),
                kategoria=str(k["kategoria"]).replace(";", ",").replace("\n", " "),
                selite=str(k.get("selite") or "").replace(";", ",").replace("\n", " ")[:60],
                kateinen=bool(k.get("kateinen")), luotto=bool(k.get("luotto")) and not k.get("kateinen"))


def poista_pikakirjaus(kid):
    """Poistaa pikakirjauksen, jos sitä ei ole vielä täsmätty tiliotteeseen."""
    k = lue_pikakirjaukset()
    tasm = tasmayta(k, lataa()["rivit"]) if k else set()
    _tallenna([x for x in k if x["id"] != kid or x["id"] in tasm])


# ---------------------------------------------------------------- tiliotteiden lataus (välimuistilla)

_valimuisti = {"avain": None, "data": None}


def _tiedostoavain():
    polut = [os.path.join(ka.KANSIO, f) for f in ("kategoriat.csv", "poikkeukset.csv", "kauppiaat.csv",
                                               "tilaukset.csv", "asetukset.csv", "tavoitteet.csv", "rajat.csv",
                                               "vuosimenot.csv", "jaksotukset.csv")]
    if os.path.isdir(ka.TILIOTTEET):
        polut += [os.path.join(ka.TILIOTTEET, f) for f in sorted(os.listdir(ka.TILIOTTEET))]
    return tuple((p, os.path.getmtime(p)) for p in polut if os.path.exists(p))


def lataa():
    """Lukee tiliotteet ja laskee ennusteen. Luetaan uudelleen vain, jos jokin tiedosto on muuttunut."""
    avain = _tiedostoavain()
    if _valimuisti["avain"] == avain:
        return _valimuisti["data"]
    saannot, meta = ka.lue_kategoriat()
    try:
        rivit, _ = ka.lue_tiliotteet()
    except SystemExit:
        rivit = []
    if rivit:
        ka.luokittele(rivit, saannot, meta, ka.lue_poikkeukset(), ka.lue_kauppiaat())
        tilconf, aset = ka.lue_tilaukset(), ka.lue_asetukset()
        enn = ka.laske_ennuste(rivit, meta, tilconf, aset)
        pb = ka.laske_paivabudjetti(rivit, meta, tilconf, aset, enn)
    else:
        tilconf, aset, enn, pb = {}, ka.lue_asetukset(), None, None
    data = dict(rivit=rivit, meta=meta, aset=aset, tilconf=tilconf, enn=enn, pb=pb)
    _valimuisti.update(avain=avain, data=data)
    return data


_analyysi_muisti = {"avain": None, "tulos": None}


def lue_ennustehistoria():
    """ennustehistoria.csv:n rivit sanakirjoina (kuten paivita_historia lukee); puuttuva tai rikkinäinen -> []."""
    if not os.path.exists(ka.HISTORIA):
        return []
    try:
        with open(ka.HISTORIA, encoding="utf-8") as f:
            return list(csv.DictReader(f, delimiter=";"))
    except (OSError, csv.Error, UnicodeDecodeError):
        return []


def analyysi(tanaan=None):
    """Analyysi-välilehden tiedot (ka.analyysi) tiliotteesta. Lasketaan vain pyydettäessä, ja tulos pidetään muistissa,
    kunnes jokin tiedosto (myös ennustehistoria) muuttuu tai päivä vaihtuu. Ei tiliotteita -> None."""
    tanaan = tanaan or datetime.date.today()
    hist_aika = os.path.getmtime(ka.HISTORIA) if os.path.exists(ka.HISTORIA) else None
    avain = (_tiedostoavain(), ka.HISTORIA, hist_aika, tanaan)
    if _analyysi_muisti["avain"] == avain:
        return _analyysi_muisti["tulos"]
    data = lataa()
    tulos = None
    if data["rivit"]:
        tulos = ka.analyysi(data["rivit"], data["meta"], data["aset"], data["tilconf"], tanaan, enn=data["enn"],
                            hist=lue_ennustehistoria(), vuosimenot=ka.lue_vuosimenot())
    _analyysi_muisti.update(avain=avain, tulos=tulos)
    return tulos


def ryhma(kat, meta, aset):
    if meta.get(kat, {}).get("ryhma") == "Kertaluonteinen":
        return "Kertaluonteinen"
    return "Kiinteä" if kat in set(aset["kiinteat"]) else "Muuttuva"


def kirjauskategoriat(data):
    """Pikakirjauksen kategoriat: muuttuvat menot, yleisimmät ensin."""
    meta, aset = data["meta"], data["aset"]
    lkm = defaultdict(int)
    for r in data["rivit"]:
        if r["type"] == "Meno":
            lkm[r["cat"]] += 1
    kat = [k for k, m in meta.items() if m["tyyppi"] == "Meno" and ryhma(k, meta, aset) == "Muuttuva"
           and k not in (ka.KATEINEN, ka.LUOTTOKORTTI)]   # nosto ja laskun maksu eivät ole ostoksia
    kat.sort(key=lambda k: (k == "Muut", -lkm[k]))
    return kat


LYHYET = {"Ravintolat ja kahvilat": "Ravintola", "Ruokakauppa": "Ruoka", "Liikenne ja pysäköinti": "Liikenne",
          "Liikunta ja harrastukset": "Harrastus", "Vaatteet ja ostokset": "Ostokset", "Polttoaine": "Bensa",
          "MobilePay kavereille": "MobilePay", "Terveys": "Terveys", "Veikkaus": "Veikkaus", "Alko": "Alko",
          "Muut": "Muu"}


def lyhyt(kat):
    return LYHYET.get(kat, kat)


# ---------------------------------------------------------------- täsmäytys ja tilanne

def tasmayta(pika, rivit):
    """Yhdistää pikakirjauksen tiliotteen tapahtumaan: sama summa (±1 snt), pankin maksupäivä 1 pv ennen – 6 pv jälkeen.
    Käteisellä ja luottokortilla maksettuja ei täsmätä: ne eivät näy tiliotteella (ks. lompakko, luottotili).
    Palauttaa joukon täsmättyjen pikakirjausten id:itä."""
    vapaat = [r for r in rivit if r["type"] in ("Meno", "Sivuun") and r["amt"] < 0 and not r.get("luottolasku")]
    kaytetyt, tasmatyt = set(), set()
    for k in sorted((x for x in pika if not x.get("kateinen") and not x.get("luotto")), key=lambda x: (x["pvm"], x["aika"])):
        for i, r in enumerate(vapaat):
            if i in kaytetyt:
                continue
            if abs(-r["amt"] - k["summa"]) <= 0.011 and -1 <= (r["date"] - k["pvm"]).days <= 6:
                kaytetyt.add(i)
                tasmatyt.add(k["id"])
                break
    return tasmatyt


def lompakko(nostot, kateisostot, alku):
    """Käteislompakko: käteisnosto näkyy tiliotteella menona, ja käteisellä maksetut pikakirjaukset kertovat, mihin
    raha meni. Ostot kuluttavat ensin edelliseltä kuulta jääneen käteisen (alku), sitten tämän kuun nostot; vain
    nostot ylittävä osa on uutta kulutusta. Palauttaa kertoimet, joilla summat lasketaan budjettiin kerran:
    nosto_k (tiliotteen käteisnostot), osto_k (käteiskirjaukset) ja jaljella (erittelemätön käteinen).
    Sama laskenta puhelimessa (index.html: lompakko)."""
    vanhasta = min(kateisostot, alku)
    uusista = kateisostot - vanhasta
    nostoista = min(uusista, nostot)
    return dict(nosto_k=(nostot - nostoista) / nostot if nostot > 0 else 1.0,
                osto_k=uusista / kateisostot if kateisostot > 0 else 1.0,
                jaljella=round(alku - vanhasta + nostot - nostoista, 2))


def luottotili(rivit, pika):
    """Luottokortti: kirjaukset maksutavalla Luotto lasketaan menoksi ostopäivänä, ja laskun maksu käyttötililtä
    (r["luottolasku"]) kuittaa ne. Laskutuskausi on kalenterikuukausi: kuussa M maksettu lasku kattaa vain ennen
    kuuta M tehdyt ostot (vanhimmat ensin); saman kuun ostot odottavat seuraavaa laskua. Laskun ylittävä osa on
    kirjaamattomia ostoja, jotka lasketaan menoksi laskun päivänä. Palauttaa jaljella (maksamaton velka) ja
    kirjaamatta [{pvm, summa}]."""
    laskut = sorted((r["date"], -r["amt"]) for r in rivit if r.get("luottolasku"))
    avoimet = sorted([k["pvm"], k["summa"]] for k in pika if k.get("luotto"))   # [ostopäivä, maksamatta]
    kirjaamatta = []
    for pvm, summa in laskut:
        kauden_loppu = pvm.replace(day=1)
        jaljella = summa
        for o in avoimet:
            if o[0] >= kauden_loppu or jaljella <= 0.005:
                break
            maksu = min(o[1], jaljella)
            o[1] -= maksu
            jaljella -= maksu
        avoimet = [o for o in avoimet if o[1] > 0.005]
        if jaljella > 0.005:
            kirjaamatta.append(dict(pvm=pvm, summa=round(jaljella, 2)))
    return dict(jaljella=round(sum(o[1] for o in avoimet), 2), kirjaamatta=kirjaamatta)


LUOTTO_KIRJAAMATTA = "Luottokortti, kirjaamatta"


def muuttuvat_pankista(rivit, meta, aset, pika, kk=None):
    """Tiliotteen muuttuvat menot budjettia varten [{pvm, summa, kat, nimi, kateinen}]: luottokortin laskun maksut
    korvataan niiden kirjaamattomalla osalla (luottokirjaukset ovat jo mukana ostopäivänään). kk = None: kaikki."""
    out = [dict(pvm=r["date"], summa=-r["amt"], kat=r["cat"], nimi=r["merch"], kateinen=bool(r.get("kateinen")))
           for r in rivit if (kk is None or r["kk"] == kk) and r["type"] == "Meno" and not r.get("luottolasku")
           and ryhma(r["cat"], meta, aset) == "Muuttuva"]
    out += [dict(pvm=x["pvm"], summa=x["summa"], kat=ka.LUOTTOKORTTI, nimi=LUOTTO_KIRJAAMATTA, kateinen=False)
            for x in luottotili(rivit, pika)["kirjaamatta"] if kk is None or x["pvm"].strftime("%Y-%m") == kk]
    return out


def lompakon_alku(rivit, pika, meta, aset, M):
    """Edellisen kuukauden erittelemättä jäänyt käteinen (nostot − käteiskirjaukset, vähintään 0)."""
    y, m = map(int, M.split("-"))
    ed = f"{y - 1}-12" if m == 1 else f"{y}-{m - 1:02d}"
    nostot = sum(-r["amt"] for r in rivit if r["kk"] == ed and r.get("kateinen") and ryhma(r["cat"], meta, aset) == "Muuttuva")
    ostot = sum(k["summa"] for k in pika if k.get("kateinen") and k["pvm"].strftime("%Y-%m") == ed)
    return round(max(0.0, nostot - ostot), 2)


def tilanne(tanaan=None):
    tanaan = tanaan or datetime.date.today()
    data = lataa()
    rivit, meta, aset, pb, enn = data["rivit"], data["meta"], data["aset"], data["pb"], data["enn"]
    M = tanaan.strftime("%Y-%m")
    dim = calendar.monthrange(tanaan.year, tanaan.month)[1]
    pika = lue_pikakirjaukset()
    tasm = tasmayta(pika, rivit)
    viimeisin = max((r["kirj"] for r in rivit), default=None)
    varoitukset = []
    if pb is None:
        return dict(ok=False, viesti="Tiliotteita ei löytynyt. Lisää tiliote kansioon tiliotteet/.")
    if pb["kohde"] != M:
        varoitukset.append(f"Tiliotteet ovat ajalta ennen {ka.kk_nimi(M).lower()}a – budjetti perustuu kuukauteen "
                           f"{pb['nimi'].lower()}. Lisää tuorein tiliote.")
    elif viimeisin and (tanaan - viimeisin).days > 7:
        varoitukset.append(f"Viimeisin tiliote {viimeisin:%d.%m.}. Lisää uusi, niin luku tarkentuu.")
    koko = pb["koko"]
    # muuttuvat menot tässä kuussa: pankin tapahtumat + täsmäämättömät pikakirjaukset
    tapahtumat = []
    if pb["kohde"] == M:
        tapahtumat += [dict(t, lahde="pankki") for t in muuttuvat_pankista(rivit, meta, aset, pika, M)]
    if aset.get("luottokortin_lasku"):
        for x in luottotili(rivit, pika)["kirjaamatta"]:
            if 0 <= (tanaan - x["pvm"]).days < 7:
                varoitukset.append(f"Luottokortin laskussa oli {x['summa']:.2f} € kirjaamattomia ostoja – laskettu menoksi.".replace(".", ",", 1))
    for k in pika:
        if k["id"] not in tasm and k["pvm"].strftime("%Y-%m") == M:
            tapahtumat.append(dict(pvm=k["pvm"], summa=k["summa"], kat=k["kategoria"], nimi=k["selite"] or lyhyt(k["kategoria"]),
                                   lahde="pika", kateinen=bool(k.get("kateinen"))))
    # käteislompakko: nostot ja käteisostot lasketaan budjettiin vain kerran
    lomp_alku = lompakon_alku(rivit, pika, meta, aset, M)
    lomp = lompakko(sum(t["summa"] for t in tapahtumat if t["kateinen"] and t["lahde"] == "pankki"),
                    sum(t["summa"] for t in tapahtumat if t["kateinen"] and t["lahde"] == "pika"), lomp_alku)
    for t in tapahtumat:
        if t["kateinen"]:
            t["summa"] *= lomp["nosto_k"] if t["lahde"] == "pankki" else lomp["osto_k"]
    s = lambda ehto: sum(t["summa"] for t in tapahtumat if ehto(t))
    kaytetty = s(lambda t: True)
    ennen_tanaan = s(lambda t: t["pvm"] < tanaan)
    tanaan_kaytetty = s(lambda t: t["pvm"] >= tanaan)
    paivia = dim - tanaan.day + 1
    pv_budjetti = (koko - ennen_tanaan) / paivia
    # kuun alusta sukanvarteen jäänyt (+) tai ylitetty (−): tasainen tahti eilisiltaan asti − käytetty ennen tätä päivää
    saastossa = koko * (tanaan.day - 1) / dim - ennen_tanaan
    tanaan_jaljella = pv_budjetti - tanaan_kaytetty
    # huomisesta alkaen päivässä (Tänään-kortti, kun tämä päivä on ylitetty): paivia sisältää tämän päivän
    huomisesta = lambda jaljella: jaljella / (paivia - 1) if paivia > 1 else None
    # toipumistila: säästötavoite ei enää täyty, vaikka loppukuussa ei kuluisi mitään -> uusi tavoite on nollatulos
    toipuminen = None
    if pb["kohde"] == M and koko - ennen_tanaan < -0.005:
        koko_t = koko + pb["tavoite"]
        toipuminen = dict(koko=koko_t, pv=(koko_t - ennen_tanaan) / paivia, vaje=ennen_tanaan - koko)
        toipuminen["tanaan_jaljella"] = toipuminen["pv"] - tanaan_kaytetty
    # viikko (ma–su, rajattuna tähän kuukauteen)
    ma = tanaan - datetime.timedelta(days=tanaan.weekday())
    vk_alku = max(ma, tanaan.replace(day=1))
    vk_loppu = min(ma + datetime.timedelta(days=6), tanaan.replace(day=dim))
    ennen_vk = s(lambda t: t["pvm"] < vk_alku)
    vk_budjetti = (koko - ennen_vk) / (dim - vk_alku.day + 1) * ((vk_loppu - vk_alku).days + 1)
    vk_kaytetty = s(lambda t: vk_alku <= t["pvm"])
    if toipuminen:
        toipuminen["vk_budjetti"] = (toipuminen["koko"] - ennen_vk) / (dim - vk_alku.day + 1) * ((vk_loppu - vk_alku).days + 1)
        toipuminen.update(vk_jaljella=toipuminen["vk_budjetti"] - vk_kaytetty, kk_jaljella=toipuminen["koko"] - kaytetty)
        toipuminen["huomisesta"] = huomisesta(toipuminen["kk_jaljella"])
    vk_kat = defaultdict(float)
    for t in tapahtumat:
        if t["pvm"] >= vk_alku:
            vk_kat[t["kat"]] += t["summa"]
    kk_kat = defaultdict(float)
    for t in tapahtumat:
        kk_kat[t["kat"]] += t["summa"]
    jako = {k: koko * o for k, o in pb["jako"]} if koko > 0 else {}
    kaikki = list(jako) + [k for k in kk_kat if k not in jako]
    kat_vertailu = sorted(((k, kk_kat.get(k, 0.0), jako.get(k, 0.0)) for k in kaikki),
                          key=lambda x: -(max(x[1], x[2])))
    viimeiset = sorted(pika, key=lambda k: (k["pvm"], k["aika"]), reverse=True)[:12]
    for k in viimeiset:
        k["tasmatty"] = k["id"] in tasm
    rajat = ka.rajatilanne(dict(kk_kat), ka.lue_rajat(), tanaan.day, dim)
    return dict(ok=True, toipuminen=toipuminen, lompakko=lomp["jaljella"], lompakko_alku=lomp_alku, rajat=rajat, saastossa=saastossa, tanaan=tanaan, kk=ka.kk_nimi(M), dim=dim, paivia=paivia, koko=koko, kaytetty=kaytetty,
                kk_jaljella=koko - kaytetty, huomisesta=huomisesta(koko - kaytetty), pv_budjetti=pv_budjetti, tanaan_kaytetty=tanaan_kaytetty,
                tanaan_jaljella=tanaan_jaljella, vk_alku=vk_alku, vk_loppu=vk_loppu, vk_budjetti=vk_budjetti,
                vk_kaytetty=vk_kaytetty, vk_jaljella=vk_budjetti - vk_kaytetty,
                vk_kat=sorted(vk_kat.items(), key=lambda kv: -kv[1]),
                kk_kat=sorted(kk_kat.items(), key=lambda kv: -kv[1]), jako=jako, kat_vertailu=kat_vertailu,
                tavoite=pb["tavoite"], tulot=pb["tulot"], kiinteat=pb["kiinteat"], ed_pv=pb["ed_pv"],
                viimeisin=viimeisin, varoitukset=varoitukset, viimeiset=viimeiset,
                kategoriat=kirjauskategoriat(data), ennuste=enn if enn and enn["kk"] == M else None,
                odottaa=sum(1 for k in pika if k["id"] not in tasm))


def viikot(tanaan=None, n=6):
    """Viikkoyhteenveto: muuttuvat menot viikoittain (pankki + täsmäämättömät pikakirjaukset)."""
    tanaan = tanaan or datetime.date.today()
    data = lataa()
    rivit, meta, aset = data["rivit"], data["meta"], data["aset"]
    pika = lue_pikakirjaukset()
    tasm = tasmayta(pika, rivit)
    tap = [dict(pvm=t["pvm"], summa=t["summa"], kat=t["kat"]) for t in muuttuvat_pankista(rivit, meta, aset, pika)]
    tap += [dict(pvm=k["pvm"], summa=k["summa"], kat=k["kategoria"]) for k in pika
            if k["id"] not in tasm and not k.get("kateinen")]       # käteisostot: nosto on jo mukana viikossaan
    ma = tanaan - datetime.timedelta(days=tanaan.weekday())
    out = []
    for i in range(n):
        alku = ma - datetime.timedelta(weeks=i)
        loppu = alku + datetime.timedelta(days=6)
        vt = [t for t in tap if alku <= t["pvm"] <= loppu]
        kat = defaultdict(float)
        for t in vt:
            kat[t["kat"]] += t["summa"]
        paivia = (min(loppu, tanaan) - alku).days + 1
        yht = sum(kat.values())
        out.append(dict(alku=alku, loppu=loppu, yht=yht, pv=yht / paivia, kesken=loppu >= tanaan,
                        kat=sorted(kat.items(), key=lambda kv: -kv[1])[:4]))
    return out


# ---------------------------------------------------------------- tilannekuva puhelimelle

def tilannekuva(tanaan=None):
    """Kaikki tiedot, joilla puhelin laskee budjetin itse myös ilman yhteyttä kotikoneeseen."""
    tanaan = tanaan or datetime.date.today()
    data = lataa()
    rivit, meta, aset, pb = data["rivit"], data["meta"], data["aset"], data["pb"]
    if pb is None:
        return dict(ok=False, viesti="Tiliotteita ei löytynyt. Lisää tiliote kotikoneen kansioon tiliotteet/.")
    M = pb["kohde"]
    pika = lue_pikakirjaukset()
    tasm = tasmayta(pika, rivit)
    pankki = [dict(pvm=t["pvm"].isoformat(), summa=round(t["summa"], 2), kat=t["kat"], nimi=t["nimi"], kateinen=t["kateinen"])
              for t in muuttuvat_pankista(rivit, meta, aset, pika, M)]
    pika_kk = [dict(id=k["id"], pvm=k["pvm"].isoformat(), summa=k["summa"], kat=k["kategoria"], nimi=k["selite"],
                    kateinen=bool(k.get("kateinen")), luotto=bool(k.get("luotto")))
               for k in pika if k["id"] not in tasm and k["pvm"].strftime("%Y-%m") == M]
    viimeiset = [dict(id=k["id"], pvm=k["pvm"].isoformat(), aika=k["aika"], summa=k["summa"], kat=k["kategoria"],
                      selite=k["selite"], tasmatty=k["id"] in tasm, kateinen=bool(k.get("kateinen")),
                      luotto=bool(k.get("luotto")))
                 for k in sorted(pika, key=lambda k: (k["pvm"], k["aika"]), reverse=True)[:20]]
    t = tilanne(tanaan)
    vk = [dict(alku=w["alku"].isoformat(), loppu=w["loppu"].isoformat(), yht=round(w["yht"], 2),
               kat=[[k, round(v, 2)] for k, v in w["kat"]]) for w in viikot(tanaan, 8)]
    enn = t.get("ennuste")
    viimeisin = max((r["kirj"] for r in rivit), default=None)
    # ennustepolku kaaviota varten: muuttuvien menojen odotettu kertymä loppukuulle (keskiarvo ja 80 %:n väli)
    polku = []
    if viimeisin:
        try:
            mm = ka.muuttuvien_malli(rivit, meta, aset, M, viimeisin, sims=2000)
            polku = [[p["pvm"].isoformat(), round(p["keski"], 2), round(p["p10"], 2), round(p["p90"], 2)] for p in mm["polku"]]
        except Exception:
            polku = []
    # sijoitusmittari: kaikki sijoituspalvelut, opintolainan nostot erikseen
    def _sij(ehto):
        return round(-sum(r["amt"] for r in rivit if r["type"] == "Sijoitus" and ehto(r)), 2)
    def _laina(ehto):
        return round(sum(r["amt"] for r in rivit if r["type"] == "Luotto" and ehto(r)), 2)
    sijoitukset = dict(
        kk=_sij(lambda r: r["kk"] == M), kk_laina=_laina(lambda r: r["kk"] == M),
        kk_palvelut=[[n, _sij(lambda r, n=n: r["kk"] == M and r["merch"] == n)]
                     for n in sorted({r["merch"] for r in rivit if r["type"] == "Sijoitus" and r["kk"] == M})],
        yht=_sij(lambda r: True), yht_laina=_laina(lambda r: True),
        tahti=round(ka.sijoitustahti(rivit, tanaan.strftime("%Y-%m")) or 0, 2), arvo=aset.get("sijoitusten_arvo"),
        alku=ka.kk_nimi(min(r["kk"] for r in rivit)) if rivit else "")
    # Lisäosat lasketaan yksi kerrallaan suojattuna: yhden osan virhe (esim. outo rivi jossakin csv-tiedostossa) ei saa
    # estää koko synkronointia – muuten puhelin ei saa päiväbudjettiakaan. Virheet menevät lokiin ja puhelimelle.
    virheet = []

    def osa(nimi, f, oletus=None):
        try:
            return f()
        except Exception as e:
            import traceback
            print(f"VIRHE tilannekuvan osassa {nimi}:\n{traceback.format_exc()}", file=sys.stderr, flush=True)
            virheet.append(f"{nimi}: {type(e).__name__}: {e}"[:160])
            return oletus

    kk_nyt = tanaan.strftime("%Y-%m")
    puskuri = osa("puskuri", lambda: puskuritiedot(rivit, pika, tasm, tanaan))
    varat = osa("varallisuus", lambda: varallisuus(rivit, aset, puskuri or {}, tanaan))
    vuosimenot = osa("vuosimenot", lambda: vuosimenotiedot(tanaan))
    # sijoitustavoitteet: kuluva kuukausi on puhelimen päivä (ei tiliotteen kuukausi)
    tavoitteet = osa("tavoitteet", lambda: ka.tavoitetiedot(rivit, ka.lue_tavoitteet(), kk_nyt, aset["saastotavoite"]))
    katsaus = osa("kuun päätös", lambda: ka.kuukausikatsaus(rivit, meta, aset, kk_nyt))
    viikkokatsaus = osa("viikkokatsaus", lambda: ka.viikkokatsaus(rivit, meta, aset, tanaan))

    def _vuosi():
        vuosi = ka.vuosikatsaus(rivit, meta, aset, kk_nyt, data["tilconf"])
        if vuosi:   # harkintalistalla ostamatta jätetyt tänä vuonna
            jatetyt = [x for x in lue_harkinta() if x["tila"] == "jatetty" and x["ratkaistu"][:4] == str(vuosi["vuosi"])]
            vuosi.update(harkinta_saastetty=round(sum(x["summa"] for x in jatetyt), 2), harkinta_lkm=len(jatetyt))
        return vuosi
    vuosi = osa("vuosikatsaus", _vuosi)
    vuodot = osa("rahavuodot", lambda: ka.vuototarkistus(rivit, meta, aset, data["tilconf"]))
    rajat = osa("rajat", lambda: dict(rajat=ka.lue_rajat(), ehdotukset=ka.rajaehdotukset(rivit, meta, aset, kk_nyt)))
    import asetusmuokkaus   # (täällä, koska asetusmuokkaus, tekoaly ja siirto tuovat budjetti-moduulin)
    import tekoaly
    import siirto
    asetukset = osa("asetukset", lambda: asetusmuokkaus.asetustiedot(rivit, meta, aset, data["tilconf"], tanaan))
    return dict(ok=True, virheet=virheet, tekoaly=osa("tekoäly", tekoaly.tilannekuvaan),
                varmuuskopio=osa("varmuuskopio", lambda: dict(viimeisin=siirto.viimeisin_varmuuskopio()), dict(viimeisin=None)), asetukset=asetukset, sijoitukset=sijoitukset, tavoitteet=tavoitteet, katsaus=katsaus, viikkokatsaus=viikkokatsaus, vuosi=vuosi, vuodot=vuodot, rajat=rajat,
                harkinta=osa("harkinta", harkintatiedot), sijoitustuotto=aset.get("sijoitustuotto", 6.0), puskuri=puskuri, vuosimenot=vuosimenot, luotu=datetime.datetime.now().isoformat(timespec="minutes"), kk=M, kk_nimi=ka.kk_nimi(M),
                lompakko_alku=t["lompakko_alku"], varallisuus=varat, versio=sovellusversio(),
                palkka=osa("palkkamuistutus", lambda: palkkamuistutus(rivit, aset, (tavoitteet or {}).get("kk_tarve"), kk_nyt)),
                budjettirivit=[[n, round(v, 2)] for n, v in budjettirivit(pb)],
                oikaisut_yht=pb["oikaisut"]["yht"], vuosimenot_budjetissa=bool(aset.get("vuosimenot_budjettiin", True)),
                dim=pb["dim"], koko=round(pb["koko"], 2), tavoite=pb["tavoite"], tulot=round(pb["tulot"], 2),
                kiinteat=round(pb["kiinteat"], 2), ed_pv=round(pb["ed_pv"], 2),
                jako={k: round(v, 2) for k, v in t["jako"].items()},
                kategoriat=[[k, lyhyt(k)] for k in kirjauskategoriat(data)],
                pankki=pankki, pika=pika_kk, viimeiset=viimeiset, viikot=vk, polku=polku,
                luotto=osa("luottokortti", lambda: dict(jaljella=luottotili(rivit, pika)["jaljella"],
                                                        lasku=aset["luottokortin_lasku"]) if aset.get("luottokortin_lasku") else None),
                tiliote_pvm=viimeisin.isoformat() if viimeisin else None,
                tiliote_rivit=len(rivit),   # kaikki tiliotteen rivit (tuplien tarkistus, e2e)
                ennuste=dict(tulos=round(enn["tulos_enn"]), ala=round(enn["tulos_ala"]), yla=round(enn["tulos_yla"]),
                             menot=round(enn["menot_enn"])) if enn else None)


def palkkamuistutus(rivit, aset, kk_tarve, M):
    """Maksa itsellesi ensin: kun kuun suurin säännöllinen tulo on tullut eikä kuun sijoitusta ole vielä tehty,
    puhelin muistuttaa siirtämään sijoituksen heti. Palauttaa dict(pvm, puuttuu) tai None."""
    tulot = [r for r in rivit if r["kk"] == M and r["type"] == "Tulo" and r["cat"] in aset["ennustetut_tulot"]]
    if not tulot:
        return None
    iso = max(tulot, key=lambda r: r["amt"])
    sijoitettu = -sum(r["amt"] for r in rivit if r["kk"] == M and r["type"] == "Sijoitus")
    puuttuu = round((kk_tarve or aset["saastotavoite"]) - sijoitettu, 2)
    return dict(pvm=iso["date"].isoformat(), puuttuu=puuttuu) if puuttuu >= 20 else None    # pikkusummista ei muistuteta


def sovellusversio():
    """Puhelinsovelluksen versio (static/sw.js: VERSIO = "saasto-vNN"). Puhelin lataa sivun uudelleen, jos tämä on
    uudempi kuin sen oma versio – muuten iPhonen muistissa pysyvä sovellus ei päivittyisi."""
    import re
    try:
        with open(os.path.join(SOVELLUS, "static", "sw.js"), encoding="utf-8") as f:
            m = re.search(r'VERSIO\s*=\s*"saasto-v(\d+)"', f.read())
        return int(m.group(1)) if m else None
    except OSError:
        return None


def budjettirivit(pb):
    """Budjettilaskelma riveinä puhelimelle ("Mistä budjetti tulee"): tulot → arkeen koko kuussa. Sama sisältö kuin
    Excelin laskelmassa, mutta arkikielellä ilman tiedosto- ja asetusnimiä; etumerkki on summassa."""
    rivit = [("Tulot", pb["tulot"])]
    if pb["palautukset"]:
        rivit.append(("Palautukset ja hyvitykset", pb["palautukset"]))
    rivit += [("Vuokra, puhelin ja tilaukset", -pb["kiinteat"]), ("Säästöön", -pb["tavoite"])]
    if pb["kerta"]:
        rivit.append(("Kertaluonteiset menot", -pb["kerta"]))
    if pb["varaus"]:
        rivit.append(("Varaus muihin menoihin", -pb["varaus"]))
    # oikaisujen nimet ovat Exceliä ja päätettä varten etumerkillisiä ja kertovat tiedoston ("− … (vuosimenot.csv)")
    return rivit + [(_arkikielella(n), v) for n, v in ka.budjettirivit_oikaisuista(pb["oikaisut"])]


def _arkikielella(nimi):
    """Excelin/päätteen oikaisurivin nimi puhelimeen: ei etumerkkiä eikä tiedostonimeä."""
    nimi = nimi.lstrip("−+ ")
    return "Varaus vuosilaskuihin" if nimi.startswith("Vuosimenojen varaus") else nimi


def synkronoi(lisattavat, poistettavat):
    """Puhelimelta tulleet kirjaukset ja poistot. Palauttaa käsiteltyjen id:t."""
    ok_lisatty, ok_poistettu = [], []
    for k in lisattavat or []:
        try:
            summa = abs(float(k["summa"]))
            pvm = datetime.date.fromisoformat(k["pvm"])
            kid = str(k["id"]).strip()   # ilman id:tä sama kirjaus tallentuisi joka synkronoinnissa uudelleen
            if not 0 < summa < 10000 or not kid:
                continue
        except (KeyError, ValueError, TypeError):
            continue
        lisaa_pikakirjaus(summa, str(k.get("kategoria") or "Muut"), str(k.get("selite") or ""), pvm,
                          kid=kid, aika=str(k.get("aika") or "")[:5], kateinen=bool(k.get("kateinen")),
                          luotto=bool(k.get("luotto")))
        ok_lisatty.append(k["id"])
    for kid in poistettavat or []:
        poista_pikakirjaus(str(kid))
        ok_poistettu.append(kid)
    return ok_lisatty, ok_poistettu

# ---------------------------------------------------------------- puskuri ja vuosimenot

SALDO = os.path.join(KANSIO, "saldo.csv")
VUOSIMENOT = os.path.join(KANSIO, "vuosimenot.csv")


def lue_saldo():
    """Viimeisin käyttäjän antama saldo: (pvm, summa) tai None."""
    if not os.path.exists(SALDO):
        return None
    paras = None
    with open(SALDO, encoding="utf-8-sig") as f:
        sis = [x for x in f if x.strip() and not x.lstrip().startswith("#")]
    for r in csv.DictReader(sis, delimiter=";"):
        try:
            d, v = datetime.date.fromisoformat(r["pvm"].strip()), float(r["summa"].strip().replace(",", "."))
        except (KeyError, ValueError, AttributeError):
            continue
        if paras is None or d >= paras[0]:
            paras = (d, v)
    return paras


def tallenna_saldo(summa, pvm):
    uusi = not os.path.exists(SALDO)
    with open(SALDO, "a", encoding="utf-8", newline="") as f:
        if uusi:
            f.write("pvm;summa\n")
        f.write(f"{pvm.isoformat()};{summa:.2f}\n")


def puskuritiedot(rivit, pika, tasm, tanaan):
    s = lue_saldo()
    # tavallinen kuukauden meno: täysien kuukausien menojen keskiarvo (enintään 6 viimeisintä)
    kk_nyt = tanaan.strftime("%Y-%m")
    kuut = sorted({r["kk"] for r in rivit if r["kk"] < kk_nyt})[-6:]
    menot = [sum(-r["amt"] for r in rivit if r["kk"] == m and r["type"] == "Meno") for m in kuut]
    kk_menot = sum(menot) / len(menot) if menot else None
    out = dict(saldo=None, saldo_pvm=None, annettu=None, kk_menot=round(kk_menot, 2) if kk_menot else None,
               kuukausia=len(kuut))
    if s:
        d, v = s
        # tilitapahtumat saldon jälkeen; siirrot omien tilien välillä eivät muuta yhteissaldoa
        muutos = sum(r["amt"] for r in rivit if r["kirj"] > d and r["type"] != "Oma siirto")
        # pikakirjaukset, jotka eivät vielä näy tiliotteella (käteisostot eivät koske tiliä: nosto näkyy jo)
        # (luottokorttiostot eivät koske tiliä ennen laskun maksua, joka näkyy tiliotteella)
        muutos -= sum(k["summa"] for k in pika if k["id"] not in tasm and k["pvm"] > d and not k.get("kateinen")
                      and not k.get("luotto"))
        out.update(saldo=round(v + muutos, 2), saldo_pvm=d.isoformat(), annettu=round(v, 2))
    return out


def varallisuus(rivit, aset, puskuri, tanaan, kuukausia=12):
    """Nettovarallisuus = tilit (käyttäjän antama saldo, päivitetty tiliotteista) + sijoitukset − opintolaina.
    Sijoitukset: asetus sijoitusten_arvo tai sijoitettu yhteensä. Laina: asetus opintolaina tai tiliotteiden nostot.
    Historia lasketaan taaksepäin tiliotteen tapahtumista (sijoitusten arvonmuutoksia ei tiedetä)."""
    sij_yht = -sum(r["amt"] for r in rivit if r["type"] == "Sijoitus")
    nostot = sum(r["amt"] for r in rivit if r["type"] == "Luotto")
    sij = aset.get("sijoitusten_arvo") if aset.get("sijoitusten_arvo") is not None else sij_yht
    laina = aset.get("opintolaina") if aset.get("opintolaina") is not None else nostot
    tilit = puskuri.get("saldo")
    korko = aset.get("opintolainan_korko")
    out = dict(tilit=tilit, sijoitukset=round(sij, 2), laina=round(laina, 2),
               netto=round((tilit or 0) + sij - laina, 2), laina_asetuksista=aset.get("opintolaina") is not None,
               korko_pros=korko, korko_vuodessa=round(laina * korko / 100, 2) if korko and laina > 0 else None,
               historia=[])
    kkt = sorted({r["kk"] for r in rivit if r["kk"] < tanaan.strftime("%Y-%m")})[-kuukausia:]
    for kk in kkt:
        y, m = map(int, kk.split("-"))
        loppu = datetime.date(y, m, calendar.monthrange(y, m)[1])
        jalkeen = [r for r in rivit if r["kirj"] > loppu]
        t = None if tilit is None else tilit - sum(r["amt"] for r in jalkeen if r["type"] != "Oma siirto")
        sj = sij + sum(r["amt"] for r in jalkeen if r["type"] == "Sijoitus")
        ln = laina - sum(r["amt"] for r in jalkeen if r["type"] == "Luotto")
        out["historia"].append(dict(kk=kk, netto=round((t or 0) + sj - ln, 2)))
    return out


def vuosimenotiedot(tanaan):
    if not os.path.exists(VUOSIMENOT):
        return dict(rivit=[], kk_varaus=0)
    rivit = []
    for r in ka.lue_asetus("vuosimenot.csv"):
        try:
            kk = int(r.get("kuukausi") or 0)
        except ValueError:
            kk = 0
        try:
            summa = float((r.get("summa") or "").replace(",", ".")) if r.get("summa") else None
        except ValueError:
            summa = None
        if not r.get("nimi"):
            continue
        # kuukausia seuraavaan erään (tämä kuu = 0, jos erä on tässä kuussa)
        kuukautta = ((kk - tanaan.month) % 12) if 1 <= kk <= 12 else None
        rivit.append(dict(nimi=r["nimi"], summa=summa, kk=kk, kuukautta=kuukautta,
                          per_kk=round(summa / 12, 2) if summa else None,
                          ehtiaksesi=round(summa / max(1, kuukautta), 2) if summa and kuukautta is not None else None))
    rivit.sort(key=lambda x: (x["kuukautta"] if x["kuukautta"] is not None else 99))
    return dict(rivit=rivit, kk_varaus=round(sum(x["summa"] or 0 for x in rivit) / 12, 2))



# ---------------------------------------------------------------- harkintalista

HARKINTA = os.path.join(DATA, "harkinta.csv")
HARKINTA_KENTAT = ["id", "nimi", "summa", "lisatty", "harkinta_pv", "tila", "ratkaistu", "muutettu"]
HARKINTA_TILAT = ("harkinnassa", "ostettu", "jatetty", "poistettu")


def lue_harkinta(polku=None):
    polku = polku or HARKINTA
    if not os.path.exists(polku):
        return []
    out = []
    with open(polku, encoding="utf-8") as f:
        for r in csv.DictReader(f, delimiter=";"):
            try:
                out.append(dict(id=r["id"], nimi=r["nimi"], summa=float(r["summa"]), lisatty=r["lisatty"],
                                harkinta_pv=int(r["harkinta_pv"]), tila=r["tila"], ratkaistu=r.get("ratkaistu") or "",
                                muutettu=r.get("muutettu") or ""))
            except (KeyError, ValueError):
                continue
    return out


def _tallenna_harkinta(lista):
    tmp = HARKINTA + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=HARKINTA_KENTAT, delimiter=";")
        w.writeheader()
        for x in lista:
            w.writerow({k: (f"{x[k]:.2f}" if k == "summa" else x[k]) for k in HARKINTA_KENTAT})
    os.replace(tmp, HARKINTA)


def _harkinta_kelpaa(x):
    """Puhelimelta tullut harkintalistan rivi tarkistettuna, tai None."""
    try:
        kid = str(x["id"]).strip()[:40]
        nimi = str(x.get("nimi") or "").replace(";", ",").replace("\n", " ").strip()[:60]
        summa = round(abs(float(x["summa"])), 2)
        lisatty = datetime.date.fromisoformat(str(x["lisatty"])).isoformat()
        pv = int(x["harkinta_pv"]) if x.get("harkinta_pv") not in (None, "") else 7
        tila = str(x.get("tila") or "harkinnassa")
        ratkaistu = str(x.get("ratkaistu") or "")
        if ratkaistu:
            ratkaistu = datetime.date.fromisoformat(ratkaistu).isoformat()
        muutettu = str(x.get("muutettu") or "")[:30]
    except (KeyError, ValueError, TypeError):
        return None
    if not kid or not nimi or not 0 < summa < 100000 or not 1 <= pv <= 365 or tila not in HARKINTA_TILAT:
        return None
    return dict(id=kid, nimi=nimi, summa=summa, lisatty=lisatty, harkinta_pv=pv, tila=tila, ratkaistu=ratkaistu,
                muutettu=muutettu)


def synkronoi_harkinta(rivit):
    """Lisää tai päivittää harkintalistan rivit. Samasta rivistä voittaa uusin muutos (muutettu-aikaleima).
    Palauttaa käsiteltyjen id:t (myös ne, joiden kotikoneella oleva versio oli jo uudempi)."""
    lista = {x["id"]: x for x in lue_harkinta()}
    kasitelty, muuttui = [], False
    for x in rivit or []:
        y = _harkinta_kelpaa(x)
        if not y:
            continue
        vanha = lista.get(y["id"])
        if vanha is None or y["muutettu"] > vanha["muutettu"]:
            lista[y["id"]] = y
            muuttui = True
        kasitelty.append(y["id"])
    if muuttui:
        _tallenna_harkinta(sorted(lista.values(), key=lambda x: (x["lisatty"], x["id"])))
    return kasitelty


def harkintatiedot():
    lista = [x for x in lue_harkinta() if x["tila"] != "poistettu"]
    return dict(rivit=sorted(lista, key=lambda x: x["lisatty"], reverse=True)[:60],
                saastetty=round(sum(x["summa"] for x in lista if x["tila"] == "jatetty"), 2),
                jatetty=sum(1 for x in lista if x["tila"] == "jatetty"),
                ostettu=sum(1 for x in lista if x["tila"] == "ostettu"))
