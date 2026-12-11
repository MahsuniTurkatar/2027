# -*- coding: utf-8 -*-
"""Kişi adı yazımlarını tek biçime birleştirir.
Biçim:  <Unvan> <Ad(lar) Baş Harf Büyük> <SOYADI TAMAMI BÜYÜK>
Aynı kişi = unvansız, büyük/küçük harf farkı olmayan aynı ad;
ya da (aynı ad + aynı birim) ve biri diğerinin ad-soyad kelimelerinin sırayla alt kümesi."""
import re
from collections import defaultdict, Counter

UNVANLAR = {"prof", "doç", "dr", "öğr", "öğretim", "üyesi", "gör", "arş", "uzm", "dt", "fzt", "ecz", "dyt",
            "vet", "hek", "psk", "yrd", "doc"}
_UNVAN_STD = {"prof": "Prof.", "doç": "Doç.", "doc": "Doç.", "dr": "Dr.", "öğr": "Öğr.", "öğretim": "Öğr.",
              "üyesi": "Üyesi", "gör": "Gör.", "arş": "Arş.", "uzm": "Uzm.", "dt": "Dt.", "fzt": "Fzt.",
              "ecz": "Ecz.", "dyt": "Dyt.", "vet": "Vet.", "hek": "Hek.", "psk": "Psk.", "yrd": "Yrd."}
_TR_UP = str.maketrans({"i": "İ", "ı": "I"})
_TR_LO = str.maketrans({"İ": "i", "I": "ı"})


def tr_up(s):
    return s.translate(_TR_UP).upper()


def tr_lo(s):
    return s.translate(_TR_LO).lower()


def tr_baslik(t):
    return (tr_up(t[:1]) + tr_lo(t[1:])) if t else t


def ayir(metin):
    """-> (unvan, [ad tokenları]) ; birden çok kişi içeren hücreler için None."""
    s = " ".join(str(metin).replace("\xa0", " ").split())
    if (not s or "\n" in str(metin) or "," in s or ";" in s or " ve " in s or " / " in s
            or "?" in s or "---" in s or any(ch.isdigit() for ch in s)):
        return None
    s = re.sub(r"\b(Prof|Doç|Dr|Öğr|Gör|Arş|Uzm|Dt|Fzt|Ecz|Dyt|Vet|Hek|Psk)\.(?=\S)", r"\1. ", s)
    s = re.sub(r"\b([A-ZÇĞİÖŞÜ])\.(?=[A-Za-zÇĞİÖŞÜçğıöşü])", r"\1. ", s)
    tok = s.split()
    i = 0
    while i < len(tok) and tr_lo(tok[i].strip(".")) in UNVANLAR:
        i += 1
    unvan, ad = tok[:i], tok[i:]
    if len(ad) < 2:
        return None
    if not unvan and _desen_uygun(ad) is None:
        return None
    unvan = [_UNVAN_STD[tr_lo(t.strip("."))] for t in unvan]
    return " ".join(unvan), ad


def anahtar(ad):
    return " ".join(tr_up(t.strip(".")) for t in ad)


def _desen_uygun(ad):
    """Ad Ad ... SOYAD SOYAD (başta Baş-harf-büyük, sonda TAMAMI BÜYÜK)."""
    n = len(ad)
    k = n
    while k > 0 and ad[k - 1] == tr_up(ad[k - 1]) and len(ad[k - 1].strip(".")) > 1:
        k -= 1
    if k == n or k == 0:
        return None
    if all(t == tr_baslik(tr_lo(t)) or t.endswith(".") for t in ad[:k]):
        return n - k
    return None


def _guzel(ad, soyad_sayisi=None):
    n = len(ad)
    k = soyad_sayisi or 1
    out = [tr_baslik(tr_lo(t)) if not (t.endswith(".") and len(t) <= 3) else tr_up(t) for t in ad[:n - k]]
    out += [tr_up(t) for t in ad[n - k:]]
    return " ".join(out)


def _altkume(kisa, uzun):
    it = iter(uzun)
    return all(any(x == y for y in it) for x in kisa)


def birlestir(kayitlar, roster=()):
    """kayitlar: iterable of (ham_isim, birim, yil, sira). roster: tam yazımlı üye adları.
    -> (harita{ham:kanonik}, rapor{'birlesen':[...], 'kontrol':[...]})"""
    gruplar = defaultdict(list)           # anahtar -> [(ham, unvan, ad, birim, yil, sira)]
    for ham, birim, yil, sira in kayitlar:
        r = ayir(ham)
        if r is None:
            continue
        gruplar[anahtar(r[1])].append((ham, r[0], r[1], birim or "", yil or 0, sira))
    anahtarlar = list(gruplar)
    # ikinci düzey: aynı ilk ad + alt küme + ortak birim
    ust = {a: a for a in anahtarlar}

    def kok(a):
        while ust[a] != a:
            ust[a] = ust[ust[a]]
            a = ust[a]
        return a
    birimler = {a: {b for _, _, _, b, _, _ in gruplar[a] if b} for a in anahtarlar}
    rost_anah = {}
    for r in roster:
        p = ayir(r)
        if p:
            rost_anah[anahtar(p[1])] = r
    kontrol = []
    ilk = defaultdict(list)
    for a in anahtarlar:
        ilk[a.split()[0]].append(a)
    for ad1, liste in ilk.items():
        for a in liste:
            for b in liste:
                if a == b or len(a.split()) >= len(b.split()):
                    continue
                if _altkume(a.split(), b.split()):
                    ortak = birimler[a] & birimler[b]
                    rost = a in rost_anah or b in rost_anah
                    ust[kok(a)] = kok(b)
                    if not (ortak or rost):
                        kontrol.append((a, b))
    kume = defaultdict(list)
    for a in anahtarlar:
        kume[kok(a)].append(a)
    harita, birlesen = {}, []
    for k, uyeler in kume.items():
        kayit = [x for a in uyeler for x in gruplar[a]]
        # unvan: en güncel yılın en sık unvanı
        son = [x for x in sorted(kayit, key=lambda x: (x[4], x[5])) if x[1]]
        unvan = son[-1][1] if son else ""
        rs = next((rost_anah[a] for a in uyeler if a in rost_anah), None)
        if rs:
            kanon = rs
        else:
            # ad biçimi: en uzun yazımın kelime dizisi; soyad = sonda, çoğunlukla TAMAMI BÜYÜK yazılan kelimeler
            frek = Counter(" ".join(x[2]) for x in kayit)
            en = max(kayit, key=lambda x: (len(x[2]), frek[" ".join(x[2])], x[4], x[5]))[2]
            oy = defaultdict(lambda: [0, 0])
            for x in kayit:
                for t in x[2]:
                    if t.endswith(".") or len(t) < 2:
                        continue
                    oy[tr_up(t)][0 if t == tr_up(t) else 1] += 1
            ss = 0
            for t in reversed(en):
                v = oy.get(tr_up(t))
                if v and v[0] > v[1] and not t.endswith("."):
                    ss += 1
                else:
                    break
            ad = _guzel(en, max(ss, 1))
            kanon = (unvan + " " + ad).strip()
        for x in kayit:
            harita[x[0]] = kanon
        ham_set = sorted({x[0] for x in kayit})
        if len(ham_set) > 1 or ham_set[0] != kanon:
            birlesen.append((kanon, ham_set))
    return harita, {"birlesen": birlesen, "kontrol": kontrol}


# ------------------------------------------------------------------ KİŞİ KİMLİĞİ
_UNVAN_SIRA = {"Arş. Gör.": 1, "Arş. Gör. Dr.": 2, "Uzm. Dr.": 2, "Öğr. Gör.": 2, "Öğr. Gör. Dr.": 3,
               "Dr. Öğr. Üyesi": 4, "Doç. Dr.": 5, "Prof. Dr.": 6}


def _birim_norm(b):
    b = tr_lo(re.sub(r"[^A-Za-zÇĞİÖŞÜçğıöşü]", "", str(b or "")))
    for ek in ("anabilimdalı", "bilimdalı", "anabilimdal", "bölümü", "başkanlığı"):
        b = b.replace(ek, "")
    return b


def _benzer_birim(a, b):
    from difflib import SequenceMatcher
    x, y = _birim_norm(a), _birim_norm(b)
    return bool(x and y and (x == y or SequenceMatcher(None, x, y).ratio() >= 0.8))


def _ortak_birim(A, B):
    return any(_benzer_birim(a, b) for a in A for b in B)


def _goster(kayit, rost=None):
    """Kümedeki kayıtlardan görünen ad: en güncel unvan + ad + SOYADI."""
    son = [x for x in sorted(kayit, key=lambda x: (x[4], x[5])) if x[1]]
    unvan = son[-1][1] if son else ""
    if rost:
        return rost
    frek = Counter(" ".join(x[2]) for x in kayit)
    en = max(kayit, key=lambda x: (len(x[2]), frek[" ".join(x[2])], x[4], x[5]))[2]
    oy = defaultdict(lambda: [0, 0])
    for x in kayit:
        for t in x[2]:
            if t.endswith(".") or len(t) < 2:
                continue
            oy[tr_up(t)][0 if t == tr_up(t) else 1] += 1
    ss = 0
    for t in reversed(en):
        v = oy.get(tr_up(t))
        if v and v[0] > v[1]:
            ss += 1
        else:
            break
    return (unvan + " " + _guzel(en, max(ss, 1))).strip()


def kisi_haritasi(kayitlar, eslestirme=(), roster=()):
    """Sorumlu adları için kişi kimliği.
    kayitlar: (ham_isim, birim, yil, sira). eslestirme: (ad_a, ad_b, karar) karar: BİRLEŞTİR / AYRI.
    -> (harita{ham: görünen ad}, rapor{'kontrol': [(ad1, ad2, neden)]})"""
    gruplar = defaultdict(list)
    for ham, birim, yil, sira in kayitlar:
        r = ayir(ham)
        if r is None:
            continue
        gruplar[anahtar(r[1])].append((ham, r[0], r[1], birim or "", yil or 0, sira))

    def ank(ad):
        p = ayir(ad)
        return anahtar(p[1]) if p else None
    karar = {}
    for a, b, k in eslestirme:
        ka, kb = ank(a), ank(b)
        if ka and kb:
            kk = " ".join(str(k or "").upper().replace("İ", "I").split())
            karar[frozenset((ka, kb))] = "AYRI" if kk.startswith("AYRI") else ("BIRLESTIR" if kk.startswith("B") else None)
    kontrol = []
    # düğümler: (anahtar, unvan|None). Unvan çakışması olan anahtarlar unvana göre bölünür.
    dugum_kayit = defaultdict(list)
    for a, kay in gruplar.items():
        yil_unvan = defaultdict(lambda: defaultdict(set))
        for x in kay:
            yil_unvan[x[4]][x[1]].add(x[3]) if x[1] else None
        cakisma = False
        for y, d in yil_unvan.items():
            ks = [(u, b - {""}) for u, b in d.items()]
            for i in range(len(ks)):
                for j in range(i + 1, len(ks)):
                    if ks[i][1] and ks[j][1] and not _ortak_birim(ks[i][1], ks[j][1]):
                        cakisma = True
        k = karar.get(frozenset((a, a)))
        if cakisma and k != "BIRLESTIR":
            if k != "AYRI":
                ad = _goster(kay)
                kontrol.append((ad, ad, "Aynı yıl iki farklı unvan, farklı birim → ayrı kişi sayıldı"))
            for x in kay:
                dugum_kayit[(a, x[1])].append(x)
        else:
            for x in kay:
                dugum_kayit[(a, None)].append(x)
    dugumler = list(dugum_kayit)
    ust = {d: d for d in dugumler}

    def kok(d):
        while ust[d] != d:
            ust[d] = ust[ust[d]]
            d = ust[d]
        return d
    birim = {d: {x[3] for x in dugum_kayit[d] if x[3]} for d in dugumler}
    # elle BİRLEŞTİR kararları
    for f, k in karar.items():
        if k == "BIRLESTIR" and len(f) == 2:
            a, b = tuple(f)
            da = [d for d in dugumler if d[0] == a]
            db = [d for d in dugumler if d[0] == b]
            for x in da:
                for y in db:
                    ust[kok(x)] = kok(y)
    # soyadı/ad eklenmiş yazımlar: aynı ilk ad + kelime alt kümesi
    ilk = defaultdict(list)
    for d in dugumler:
        ilk[d[0].split()[0]].append(d)
    rost = {}
    for r in roster:
        p = ayir(r)
        if p:
            rost[anahtar(p[1])] = r
    for liste in ilk.values():
        for a in liste:
            for b in liste:
                if a[0] == b[0] or len(a[0].split()) >= len(b[0].split()):
                    continue
                if not _altkume(a[0].split(), b[0].split()):
                    continue
                k = karar.get(frozenset((a[0], b[0])))
                if k == "AYRI":
                    continue
                if k == "BIRLESTIR" or _ortak_birim(birim[a], birim[b]) or a[0] in rost or b[0] in rost:
                    ust[kok(a)] = kok(b)
                elif k is None:
                    kontrol.append((_goster(dugum_kayit[a]), _goster(dugum_kayit[b]),
                                    "Biri diğerinin soyadı eklenmiş hali olabilir, ortak birim yok"))
    kume = defaultdict(list)
    for d in dugumler:
        kume[kok(d)].append(d)
    harita = {}
    for uyeler in kume.values():
        kay = [x for d in uyeler for x in dugum_kayit[d]]
        ad = _goster(kay, next((rost[d[0]] for d in uyeler if d[0] in rost), None))
        for x in kay:
            harita[x[0]] = ad
    # aynı ham yazım iki farklı kümede (ör. çakışan unvanlar aynı yazıdan) olamaz; unvanlı ham yazım benzersizdir
    gor = set()
    kontrol2 = []
    for k in kontrol:
        t = (k[0], k[1], k[2])
        if t not in gor:
            gor.add(t)
            kontrol2.append(k)
    return harita, {"kontrol": kontrol2}
