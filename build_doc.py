#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""ODD dokuman doldurucu - docxtpl tabanli CLI.

Alt komutlar
------------
prepare    Kaynak .docx icindeki sari alanlari {{ }} tag'lerine cevirir ve
           templates/odd_template.docx uretir (sablon duzenlenebilir kalir).
shot       Pano veya son ekran goruntusunu shots/inbox/ altina alir,
           opsiyonel olarak kirpar/olceklendirir ve shots/manifest.json'a yazar.
build      Profil YAML + sablonu birlestirip builds/<talep>_ODD_<versiyon>.docx
           uretir. RDP/ag bagimliligi yoktur.
validate   Profil ve sablon tag'lerini karsilastirir, eksik tag uyarisi verir.
from-json  Tek HTML formunun urettigi JSON'u YAML profile cevirir.

Web sunucusu, RDP otomasyonu veya kilitli belge kullanilmaz.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import unicodedata
import zipfile
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from typing import Any, Literal
from xml.sax.saxutils import escape as xml_escape

import yaml
from docx import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docxtpl import DocxTemplate, InlineImage
from PIL import Image
from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

try:  # Turkce karakterlerin konsolda bozulmamasi icin
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # pragma: no cover - eski ortamlar
    pass

# --------------------------------------------------------------------------- #
# Yollar
# --------------------------------------------------------------------------- #
ROOT = Path(__file__).resolve().parent
TEMPLATE_PATH = ROOT / "templates" / "odd_template.docx"
DEFAULT_SOURCE = ROOT / "945596 - Talep - ODD Dokümanı.docx"
PROFILES_DIR = ROOT / "profiles"
SHOTS_INBOX = ROOT / "shots" / "inbox"
SHOTS_PROCESSED = ROOT / "shots" / "processed"
MANIFEST_PATH = ROOT / "shots" / "manifest.json"
BUILDS_DIR = ROOT / "builds"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TAG_RE = re.compile(r"\{\{|\{%")

# Sablonda karsiligi olan tum alanlar (build/validate ortak anahtar listesi)
PROFILE_KEYS = {
    "talep_no",
    "odd_versiyonu",
    "gelistirme_sorumlusu",
    "devreye_alim_kategorisi",
    "kisa_aciklama",
    "gereksinim",
    "fonksiyonel_tanim",
    "yeni_nesneler_aciklama",
    "yeni_nesneler_gorsel",
    "yeni_nesneler_ekran_aciklama",
    "yeni_nesneler_ekran_gorsel",
    "performans_etkisi",
    "onkosul_bagimli",
    "onkosul_detay",
    "canli_adimlar",
    "calistirma_adimlari",
    "kontrol_sql",
    "kontrol_oncesi_not",
    "kontrol_oncesi_gorsel",
    "kontrol_sonrasi_not",
    "kontrol_sonrasi_gorsel",
    "hata_yonetimi",
    "rollback",
}

IMAGE_KEYS = {
    "yeni_nesneler_gorsel",
    "yeni_nesneler_ekran_gorsel",
    "kontrol_oncesi_gorsel",
    "kontrol_sonrasi_gorsel",
}

KATEGORILER = ("Talep", "Hata", "Proje", "Çözüm")

# Belgede bos gorunmesi istenmeyen kritik alanlar (validate/build uyarisi icin)
ZORUNLU_DOLU = {
    "talep_no",
    "odd_versiyonu",
    "gelistirme_sorumlusu",
    "kisa_aciklama",
    "gereksinim",
    "fonksiyonel_tanim",
    "kontrol_sql",
    "hata_yonetimi",
    "canli_adimlar",
    "rollback_aciklama",
}

# --------------------------------------------------------------------------- #
# Pydantic semasi
# --------------------------------------------------------------------------- #
class Gorsel(BaseModel):
    """Sablon icine gomulecek gorsel (proje kokune gore goreli yol)."""

    model_config = ConfigDict(extra="forbid")

    dosya: str | None = None
    genislik_cm: float | None = Field(default=None, gt=0)


class Adim(BaseModel):
    """Devreye alim / calistirma tablolarindaki tek satir."""

    model_config = ConfigDict(extra="forbid")

    sira: int | None = Field(default=None, ge=1)
    paket_sql_plsql: str = ""
    ortam: str = ""


class YeniNesneler(BaseModel):
    model_config = ConfigDict(extra="forbid")

    aciklama: str
    gorsel: Gorsel = Field(default_factory=Gorsel)
    ekran_aciklama: str = ""
    ekran_gorsel: Gorsel = Field(default_factory=Gorsel)


class Onkosullar(BaseModel):
    model_config = ConfigDict(extra="forbid")

    bagimli: Literal["Evet", "Hayır", ""] = "Hayır"
    detay: str = ""


class Kontrol(BaseModel):
    model_config = ConfigDict(extra="forbid")

    oncesi_gorsel: Gorsel = Field(default_factory=Gorsel)
    sql: str = ""
    oncesi_not: str = ""
    sonrasi_not: str = ""
    sonrasi_gorsel: Gorsel = Field(default_factory=Gorsel)


class Rollback(BaseModel):
    model_config = ConfigDict(extra="forbid")

    sira: int = Field(default=1, ge=1)
    aciklama: str = ""
    ortam: str = "oracleDB"


class Icerik(BaseModel):
    model_config = ConfigDict(extra="forbid")

    gereksinim: str
    fonksiyonel_tanim: str = ""
    yeni_nesneler: YeniNesneler
    performans_etkisi: str = "--"
    onkosullar: Onkosullar = Field(default_factory=Onkosullar)
    canli_adimlar: list[Adim] = Field(default_factory=list)
    calistirma_adimlari: list[Adim] = Field(default_factory=list)
    kontrol: Kontrol
    hata_yonetimi: str = ""
    rollback: Rollback = Field(default_factory=Rollback)


class Belge(BaseModel):
    model_config = ConfigDict(extra="forbid")

    talep_no: str = Field(min_length=1)
    odd_versiyonu: str = Field(default="V1", min_length=1)
    gelistirme_sorumlusu: str = ""
    devreye_alim_kategorisi: Literal["Talep", "Hata", "Proje", "Çözüm"] = "Talep"
    kisa_aciklama: str = ""
    cikti_adi: str | None = None


class Profil(BaseModel):
    model_config = ConfigDict(extra="forbid")

    belge: Belge
    icerik: Icerik

    @model_validator(mode="after")
    def _adim_numaralari(self) -> "Profil":
        for liste in (self.icerik.canli_adimlar, self.icerik.calistirma_adimlari):
            for sira, adim in enumerate(liste, start=1):
                if adim.sira is None:
                    adim.sira = sira
        return self

    # ------------------------------------------------------------------ #
    def cikti_dosya_adi(self) -> str:
        """Cikti adi kurali: <talep_no>_ODD_<versiyon>.docx."""
        if self.belge.cikti_adi:
            ad = self.belge.cikti_adi
            return ad if ad.lower().endswith(".docx") else f"{ad}.docx"
        return f"{slug(self.belge.talep_no)}_ODD_{slug(self.belge.odd_versiyonu)}.docx"


# --------------------------------------------------------------------------- #
# Kucuk yardimcilar
# --------------------------------------------------------------------------- #
def slug(deger: str) -> str:
    """Dosya adi icin guvenli hale getirir (Turkce karakterler korunur)."""
    metin = unicodedata.normalize("NFKC", str(deger)).strip()
    metin = re.sub(r"[^\w\-.]+", "_", metin, flags=re.UNICODE)
    return metin.strip("_") or "belge"


def xml_metin(deger: Any) -> Any:
    """Jinja ciktisinda XML'i bozmayacak sekilde & < > karakterlerini kacirir.

    Satir sonlari (\\n) docxtpl tarafindan <w:br/> etiketine cevrilir; bu yuzden
    dokunulmaz. InlineImage gibi nesneler oldugu gibi birakilir.
    """
    if isinstance(deger, str):
        return xml_escape(deger)
    return deger


def yaml_oku(yol: Path) -> dict:
    with yol.open("r", encoding="utf-8") as fh:
        veri = yaml.safe_load(fh)
    if not isinstance(veri, dict):
        raise ValueError(f"{yol} bir YAML sozlugu degil.")
    return veri


def yaml_yaz(veri: dict, yol: Path) -> None:
    yol.parent.mkdir(parents=True, exist_ok=True)
    with yol.open("w", encoding="utf-8", newline="\n") as fh:
        yaml.safe_dump(
            veri,
            fh,
            allow_unicode=True,
            sort_keys=False,
            default_flow_style=False,
            width=100,
        )


def profil_yukle(yol: Path) -> Profil:
    try:
        return Profil.model_validate(yaml_oku(yol))
    except ValidationError as exc:
        print(f"[HATA] Profil dogrulanamadi: {yol}", file=sys.stderr)
        for hata in exc.errors():
            konum = ".".join(str(p) for p in hata["loc"])
            print(f"  - {konum}: {hata['msg']}", file=sys.stderr)
        raise SystemExit(1) from exc


def gorsel_yolu(gorsel: Gorsel) -> Path | None:
    if not gorsel.dosya:
        return None
    aday = Path(gorsel.dosya)
    return aday if aday.is_absolute() else (ROOT / aday)


def inline_gorsel(tpl: DocxTemplate, gorsel: Gorsel, uyarilar: list[str]) -> Any:
    """Gorsel varsa InlineImage, yoksa bos metin dondurur."""
    if not gorsel.dosya:
        return ""
    yol = gorsel_yolu(gorsel)
    if yol is None or not yol.is_file():
        uyarilar.append(f"Gorsel bulunamadi, alan bos birakildi: {gorsel.dosya}")
        return ""
    kwargs: dict[str, Any] = {}
    if gorsel.genislik_cm:
        kwargs["width"] = Cm(gorsel.genislik_cm)
    return InlineImage(tpl, str(yol), **kwargs)


def adim_listesi(adimlar: list[Adim]) -> list[dict[str, Any]]:
    return [
        {
            "sira": adim.sira,
            "paket_sql_plsql": xml_metin(adim.paket_sql_plsql),
            "ortam": xml_metin(adim.ortam),
        }
        for adim in adimlar
    ]


# --------------------------------------------------------------------------- #
# OOXML yardimcilari (prepare icin)
# --------------------------------------------------------------------------- #
# w:rPr icinde w:highlight, bu etiketlerden ONCE gelmelidir (sema sirasi).
_RPR_SONRAKI_ETIKETLER = {
    qn(f"w:{ad}")
    for ad in (
        "u",
        "effect",
        "bdr",
        "shd",
        "fitText",
        "vertAlign",
        "rtl",
        "cs",
        "em",
        "lang",
        "eastAsianLayout",
        "specVanish",
        "oMath",
    )
}


def p_metni(p_el) -> str:
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def vurgu_var(p_el) -> bool:
    return p_el.find(".//" + qn("w:highlight")) is not None


def vurgu_kaldir(rpr) -> None:
    for etiket in rpr.findall(qn("w:highlight")):
        rpr.remove(etiket)


def paragraf_isareti_vurgusunu_kaldir(p_el) -> None:
    """Paragraf isaretinin (pPr/rPr) sari vurgusunu kaldirir."""
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        return
    rpr = ppr.find(qn("w:rPr"))
    if rpr is not None:
        vurgu_kaldir(rpr)


def vurgu_ekle(run_el, renk: str = "yellow") -> None:
    rpr = run_el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        run_el.insert(0, rpr)
    vurgu_kaldir(rpr)
    etiket = OxmlElement("w:highlight")
    etiket.set(qn("w:val"), renk)
    for cocuk in rpr:
        if cocuk.tag in _RPR_SONRAKI_ETIKETLER:
            cocuk.addprevious(etiket)
            return
    rpr.append(etiket)


def _ilk_rpr(p_el):
    for run in p_el.findall(qn("w:r")):
        rpr = run.find(qn("w:rPr"))
        if rpr is not None:
            return deepcopy(rpr)
    return None


def paragraf_icerik_ayarla(p_el, metin: str, vurgu: bool) -> None:
    """Paragrafin tum run'larini silip tek run'lik yeni icerik yazar.

    pPr (stil, numaralandirma, hizalama) korunur; ilk run'in rPr'si kopyalanir.
    Boylece font/boyut bozulmaz.
    """
    rpr = _ilk_rpr(p_el)
    for cocuk in list(p_el):
        if cocuk.tag in (qn("w:r"), qn("w:hyperlink")):
            p_el.remove(cocuk)
    run = OxmlElement("w:r")
    if rpr is not None:
        vurgu_kaldir(rpr)
        run.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = metin
    run.append(t)
    p_el.append(run)
    if vurgu:
        vurgu_ekle(run)
    else:
        paragraf_isareti_vurgusunu_kaldir(p_el)


def hucre_metni(tc_el) -> str:
    return "".join(t.text or "" for t in tc_el.iter(qn("w:t"))).strip()


def hucre_icerik_ayarla(tc_el, metin: str, vurgu: bool = True) -> None:
    paragraflar = tc_el.findall(qn("w:p"))
    if not paragraflar:
        p_el = OxmlElement("w:p")
        tc_el.append(p_el)
        paragraflar = [p_el]
    paragraf_icerik_ayarla(paragraflar[0], metin, vurgu)
    for fazla in paragraflar[1:]:
        tc_el.remove(fazla)


def satir_kopyala_ve_doldur(kaynak_tr, metinler: list[str], vurgu: bool = False):
    """Bir tablo satirini klonlar ve hucrelerine sirayla metin yazar."""
    yeni = deepcopy(kaynak_tr)
    for konum, tc_el in enumerate(yeni.findall(qn("w:tc"))):
        metin = metinler[konum] if konum < len(metinler) else ""
        hucre_icerik_ayarla(tc_el, metin, vurgu=vurgu)
    return yeni


def paragraf_ekle_sonra(referans_el, metin: str, vurgu: bool = True):
    """Referans elementten sonra yeni bir paragraf ekler (gorsel yer tutuculari)."""
    p_el = OxmlElement("w:p")
    paragraf_icerik_ayarla(p_el, metin, vurgu=vurgu)
    referans_el.addnext(p_el)
    return p_el


def tbl_satirlari(tbl_el) -> list:
    return tbl_el.findall(qn("w:tr"))


def tbl_satir_metinleri(tr_el) -> list[str]:
    return [hucre_metni(tc) for tc in tr_el.findall(qn("w:tc"))]


def tbl_basligi(tbl_el) -> list[str]:
    satirlar = tbl_satirlari(tbl_el)
    return tbl_satir_metinleri(satirlar[0]) if satirlar else []


def govde_cocuklari(doc: DocxDocument):
    return [
        el
        for el in doc.element.body.iterchildren()
        if el.tag in (qn("w:p"), qn("w:tbl"))
    ]


# --------------------------------------------------------------------------- #
# prepare: kaynak docx -> tag'li sablon
# --------------------------------------------------------------------------- #
META_ETIKETLER = {
    "Geliştirme Sorumlusu": "{{ gelistirme_sorumlusu }}",
    "Talep No / Hata No/ Proje İsmi/No": "{{ talep_no }}",
    "ODD Versiyonu": "{{ odd_versiyonu }}",
    "Kısa Açıklama": "{{ kisa_aciklama }}",
    "Devreye Alım Kategorisi": "{{ devreye_alim_kategorisi }}",
}

BEKLENEN_TAGLER = {
    "gelistirme_sorumlusu",
    "talep_no",
    "odd_versiyonu",
    "kisa_aciklama",
    "devreye_alim_kategorisi",
    "gereksinim",
    "fonksiyonel_tanim",
    "yeni_nesneler_aciklama",
    "yeni_nesneler_gorsel",
    "yeni_nesneler_ekran_aciklama",
    "yeni_nesneler_ekran_gorsel",
    "performans_etkisi",
    "onkosul_bagimli",
    "onkosul_detay",
    "canli_adimlar",
    "calistirma_adimlari",
    "kontrol_sql",
    "kontrol_oncesi_not",
    "kontrol_oncesi_gorsel",
    "kontrol_sonrasi_not",
    "kontrol_sonrasi_gorsel",
    "hata_yonetimi",
    "rollback.sira",
    "rollback.aciklama",
    "rollback.ortam",
}


def _bosluk_sadelestir(metin: str) -> str:
    return re.sub(r"\s+", " ", metin).strip()


def _meta_tablo_isle(tbl_el, uygulanan: list[str]) -> None:
    for tr_el in tbl_satirlari(tbl_el):
        hucreler = tr_el.findall(qn("w:tc"))
        if len(hucreler) < 2:
            continue
        etiket = _bosluk_sadelestir(hucre_metni(hucreler[0]))
        for anahtar, tag in META_ETIKETLER.items():
            if etiket.startswith(anahtar):
                hucre_icerik_ayarla(hucreler[1], tag)
                uygulanan.append(tag)
                break


def _onkosul_tablo_isle(tbl_el, uygulanan: list[str]) -> None:
    satirlar = tbl_satirlari(tbl_el)
    if len(satirlar) < 2:
        return
    hucreler = satirlar[1].findall(qn("w:tc"))
    if len(hucreler) >= 3:
        hucre_icerik_ayarla(hucreler[1], "{{ onkosul_bagimli }}")
        hucre_icerik_ayarla(hucreler[2], "{{ onkosul_detay }}")
        uygulanan.extend(["{{ onkosul_bagimli }}", "{{ onkosul_detay }}"])


def _adim_tablo_isle(tbl_el, rol: str, uygulanan: list[str]) -> None:
    satirlar = tbl_satirlari(tbl_el)
    if len(satirlar) < 2:
        return
    veri_tr = satirlar[1]
    hucreler = veri_tr.findall(qn("w:tc"))
    if len(hucreler) < 3:
        return

    if rol == "rollback":
        for tc_el, tag in zip(
            hucreler,
            (
                "{{ rollback.sira }}",
                "{{ rollback.aciklama }}",
                "{{ rollback.ortam }}",
            ),
        ):
            hucre_icerik_ayarla(tc_el, tag)
            uygulanan.append(tag)
        return

    liste = "canli_adimlar" if rol == "canli" else "calistirma_adimlari"
    # docxtpl {%tr %} etiketi satirin tamamini tuketir: for/endfor ayri satirlarda.
    for_satir = satir_kopyala_ve_doldur(
        veri_tr, [f"{{%tr for s in {liste} %}}"], vurgu=False
    )
    end_satir = satir_kopyala_ve_doldur(veri_tr, ["{%tr endfor %}"], vurgu=False)
    veri_tr.addprevious(for_satir)
    veri_tr.addnext(end_satir)

    for tc_el, tag in zip(
        hucreler, ("{{ s.sira }}", "{{ s.paket_sql_plsql }}", "{{ s.ortam }}")
    ):
        hucre_icerik_ayarla(tc_el, tag)
        uygulanan.append(tag)
    uygulanan.append(f"{{%tr for s in {liste} %}}")


def cmd_prepare(args: argparse.Namespace) -> int:
    kaynak = Path(args.source).expanduser()
    cikti = Path(args.out).expanduser()
    if not kaynak.is_file():
        print(f"[HATA] Kaynak docx bulunamadi: {kaynak}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(kaynak) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
    if "{{" in xml or "{%" in xml:
        print(
            "[HATA] Kaynak dosya zaten Jinja tag'leri iceriyor. Orijinal docx kullanin.",
            file=sys.stderr,
        )
        return 1

    doc = DocxDocument(str(kaynak))
    cocuklar = govde_cocuklari(doc)
    uygulanan: list[str] = []
    uyarilar: list[str] = []

    orp_sayaci = 0
    aciklama_sayaci = 0
    sql_faz = False
    sql_paragraflari = []
    son_adim_basligi: str | None = None
    son_aciklama = None

    for el in cocuklar:
        if el.tag == qn("w:p"):
            # Gorsel paragraflari metinsizdir; bos metin kontrolunden once yakala.
            if son_aciklama is not None and el.find(".//" + qn("w:drawing")) is not None:
                tag = (
                    "{{ yeni_nesneler_gorsel }}"
                    if aciklama_sayaci == 1
                    else "{{ yeni_nesneler_ekran_gorsel }}"
                )
                paragraf_icerik_ayarla(el, tag, vurgu=True)
                uygulanan.append(tag)
                son_aciklama = None
                continue

            metin = p_metni(el).strip()
            if not metin:
                continue

            if metin.startswith("ORP_V2") and vurgu_var(el):
                orp_sayaci += 1
                tag = (
                    "{{ gereksinim }}"
                    if orp_sayaci == 1
                    else "{{ fonksiyonel_tanim }}"
                )
                paragraf_icerik_ayarla(el, tag, vurgu=True)
                uygulanan.append(tag)
                continue

            if metin.startswith("Aşağıda görüldüğü üzere"):
                aciklama_sayaci += 1
                tag = (
                    "{{ yeni_nesneler_aciklama }}"
                    if aciklama_sayaci == 1
                    else "{{ yeni_nesneler_ekran_aciklama }}"
                )
                paragraf_icerik_ayarla(el, tag, vurgu=True)
                uygulanan.append(tag)
                son_aciklama = el
                continue

            if metin == "--" and vurgu_var(el):
                paragraf_icerik_ayarla(el, "{{ performans_etkisi }}", vurgu=True)
                uygulanan.append("{{ performans_etkisi }}")
                continue

            if metin.startswith("Devreye Alım Öncesi Kontrol"):
                paragraf_icerik_ayarla(el, "Devreye Alım Öncesi Kontrol", vurgu=False)
                sql_faz = True
                continue

            if sql_faz:
                if metin.startswith("İlgili"):
                    sql_faz = False
                    paragraf_icerik_ayarla(el, "{{ kontrol_oncesi_not }}", vurgu=True)
                    uygulanan.append("{{ kontrol_oncesi_not }}")
                    paragraf_ekle_sonra(el, "{{ kontrol_oncesi_gorsel }}")
                    uygulanan.append("{{ kontrol_oncesi_gorsel }}")
                    continue
                if vurgu_var(el):
                    sql_paragraflari.append(el)
                    continue

            if metin.startswith("Hatanın detayı"):
                paragraf_icerik_ayarla(el, "{{ hata_yonetimi }}", vurgu=True)
                uygulanan.append("{{ hata_yonetimi }}")
                continue

            if metin.startswith("Devreye alım sonrası ilgili"):
                paragraf_icerik_ayarla(el, "{{ kontrol_sonrasi_not }}", vurgu=True)
                uygulanan.append("{{ kontrol_sonrasi_not }}")
                paragraf_ekle_sonra(el, "{{ kontrol_sonrasi_gorsel }}")
                uygulanan.append("{{ kontrol_sonrasi_gorsel }}")
                continue

            if metin.startswith("Canlı Devreye Alım"):
                son_adim_basligi = "canli"
            elif metin.startswith("Çalıştırma Şekli"):
                son_adim_basligi = "calistirma"
            elif "Rollback" in metin:
                son_adim_basligi = "rollback"
            continue

        # --- tablolar ---
        baslik = [_bosluk_sadelestir(x) for x in tbl_basligi(el)]
        tum_hucreler = [
            _bosluk_sadelestir(hucre_metni(tc))
            for tr_el in tbl_satirlari(el)
            for tc in tr_el.findall(qn("w:tc"))
        ]
        if any(x.startswith("Geliştirme Sorumlusu") for x in tum_hucreler):
            _meta_tablo_isle(el, uygulanan)
        elif any(x == "Evet/Hayır" for x in baslik):
            _onkosul_tablo_isle(el, uygulanan)
        elif baslik[:3] == ["Steps", "Paket & SQL & PLSQL", "Ortam Adı"]:
            _adim_tablo_isle(el, son_adim_basligi or "canli", uygulanan)

    # SQL blogu: 13 sari paragraf -> tek {{ kontrol_sql }} etiketi
    if sql_paragraflari:
        paragraf_icerik_ayarla(sql_paragraflari[0], "{{ kontrol_sql }}", vurgu=True)
        uygulanan.append("{{ kontrol_sql }}")
        for fazla in sql_paragraflari[1:]:
            fazla.getparent().remove(fazla)

    cikti.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(cikti))

    # Kalan sari alanlari raporla
    for el in govde_cocuklari(doc):
        if el.tag == qn("w:p") and vurgu_var(el):
            metin = p_metni(el).strip()
            if metin and "{{" not in metin:
                uyarilar.append(f"Donusturulmeyen sari alan: {metin[:60]!r}")

    with zipfile.ZipFile(cikti) as zf:
        uretilen_xml = zf.read("word/document.xml").decode("utf-8")
    bulunan = set(re.findall(r"\{\{\s*([A-Za-z0-9_.]+)\s*\}\}", uretilen_xml))
    bulunan |= set(
        re.findall(r"\{%\s*tr\s+for\s+\w+\s+in\s+(\w+)\s*%\}", uretilen_xml)
    )
    eksik = BEKLENEN_TAGLER - bulunan

    print(f"[OK] Sablon yazildi: {cikti}")
    print(f"     Uygulanan donusum : {len(uygulanan)}")
    print(f"     Bulunan tag       : {len(bulunan)}")
    for uyari in uyarilar:
        print(f"[UYARI] {uyari}")
    if eksik:
        print(f"[UYARI] Beklenen ama bulunamayan tag'ler: {', '.join(sorted(eksik))}")
    print("     Sablon Word'de acilip duzenlenebilir; {{ }} alanlari saridir.")
    return 0


# --------------------------------------------------------------------------- #
# Baglam / validate
# --------------------------------------------------------------------------- #
def baglam_olustur(
    profil: Profil, tpl: DocxTemplate, uyarilar: list[str]
) -> dict[str, Any]:
    belge = profil.belge
    icerik = profil.icerik
    return {
        "talep_no": xml_metin(belge.talep_no),
        "odd_versiyonu": xml_metin(belge.odd_versiyonu),
        "gelistirme_sorumlusu": xml_metin(belge.gelistirme_sorumlusu),
        "devreye_alim_kategorisi": xml_metin(belge.devreye_alim_kategorisi),
        "kisa_aciklama": xml_metin(belge.kisa_aciklama),
        "gereksinim": xml_metin(icerik.gereksinim),
        "fonksiyonel_tanim": xml_metin(icerik.fonksiyonel_tanim),
        "yeni_nesneler_aciklama": xml_metin(icerik.yeni_nesneler.aciklama),
        "yeni_nesneler_gorsel": inline_gorsel(
            tpl, icerik.yeni_nesneler.gorsel, uyarilar
        ),
        "yeni_nesneler_ekran_aciklama": xml_metin(
            icerik.yeni_nesneler.ekran_aciklama
        ),
        "yeni_nesneler_ekran_gorsel": inline_gorsel(
            tpl, icerik.yeni_nesneler.ekran_gorsel, uyarilar
        ),
        "performans_etkisi": xml_metin(icerik.performans_etkisi),
        "onkosul_bagimli": xml_metin(icerik.onkosullar.bagimli),
        "onkosul_detay": xml_metin(icerik.onkosullar.detay),
        "canli_adimlar": adim_listesi(icerik.canli_adimlar),
        "calistirma_adimlari": adim_listesi(icerik.calistirma_adimlari),
        "kontrol_sql": xml_metin(icerik.kontrol.sql),
        "kontrol_oncesi_not": xml_metin(icerik.kontrol.oncesi_not),
        "kontrol_oncesi_gorsel": inline_gorsel(
            tpl, icerik.kontrol.oncesi_gorsel, uyarilar
        ),
        "kontrol_sonrasi_not": xml_metin(icerik.kontrol.sonrasi_not),
        "kontrol_sonrasi_gorsel": inline_gorsel(
            tpl, icerik.kontrol.sonrasi_gorsel, uyarilar
        ),
        "hata_yonetimi": xml_metin(icerik.hata_yonetimi),
        "rollback": {
            "sira": icerik.rollback.sira,
            "aciklama": xml_metin(icerik.rollback.aciklama),
            "ortam": xml_metin(icerik.rollback.ortam),
        },
    }


def sablon_tagleri(tpl: DocxTemplate) -> set[str]:
    try:
        return set(tpl.get_undeclared_template_variables())
    except Exception as exc:  # pragma: no cover
        print(f"[HATA] Sablon tag'leri okunamadi: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc


def bos_alan_uyarilari(profil: Profil) -> list[str]:
    """ZORUNLU_DOLU icindeki alanlar bos ise uyari uretir."""
    degerler: dict[str, Any] = {
        "talep_no": profil.belge.talep_no,
        "odd_versiyonu": profil.belge.odd_versiyonu,
        "gelistirme_sorumlusu": profil.belge.gelistirme_sorumlusu,
        "kisa_aciklama": profil.belge.kisa_aciklama,
        "gereksinim": profil.icerik.gereksinim,
        "fonksiyonel_tanim": profil.icerik.fonksiyonel_tanim,
        "kontrol_sql": profil.icerik.kontrol.sql,
        "hata_yonetimi": profil.icerik.hata_yonetimi,
        "canli_adimlar": profil.icerik.canli_adimlar,
        "rollback_aciklama": profil.icerik.rollback.aciklama,
    }
    uyarilar: list[str] = []
    for ad in sorted(ZORUNLU_DOLU):
        deger = degerler[ad]
        if isinstance(deger, str):
            if not deger.strip():
                uyarilar.append(f"'{ad}' bos; belgede bu alan bos gorunecek.")
        elif not deger:
            uyarilar.append(f"'{ad}' bos liste; tabloda satir uretilmeyecek.")
    return uyarilar


def gorsel_uyarilari(profil: Profil) -> list[str]:
    uyarilar: list[str] = []
    gorseller = {
        "yeni_nesneler.gorsel": profil.icerik.yeni_nesneler.gorsel,
        "yeni_nesneler.ekran_gorsel": profil.icerik.yeni_nesneler.ekran_gorsel,
        "kontrol.oncesi_gorsel": profil.icerik.kontrol.oncesi_gorsel,
        "kontrol.sonrasi_gorsel": profil.icerik.kontrol.sonrasi_gorsel,
    }
    for ad, gorsel in gorseller.items():
        if not gorsel.dosya:
            continue
        yol = gorsel_yolu(gorsel)
        if yol is None or not yol.is_file():
            uyarilar.append(f"{ad} icin gorsel bulunamadi: {gorsel.dosya}")
    return uyarilar


def cmd_validate(args: argparse.Namespace) -> int:
    sablon = Path(args.template).expanduser()
    profil_yolu_arg = Path(args.profile).expanduser()
    if not sablon.is_file():
        print(
            f"[HATA] Sablon bulunamadi: {sablon}\n"
            "       Once 'python build_doc.py prepare' calistirin.",
            file=sys.stderr,
        )
        return 1
    if not profil_yolu_arg.is_file():
        print(f"[HATA] Profil bulunamadi: {profil_yolu_arg}", file=sys.stderr)
        return 1

    profil = profil_yukle(profil_yolu_arg)
    tpl = DocxTemplate(str(sablon))
    taglar = sablon_tagleri(tpl)

    profilden_eksik = sorted(taglar - PROFILE_KEYS)
    sablonda_eksik = sorted(PROFILE_KEYS - taglar)
    uyarilar = gorsel_uyarilari(profil) + bos_alan_uyarilari(profil)

    print(f"Sablon : {sablon}")
    print(f"Profil : {profil_yolu_arg}")
    print(f"Tag    : {len(taglar)} adet")
    print(f"Cikti  : builds/{profil.cikti_dosya_adi()}")

    if sablonda_eksik:
        print("[UYARI] Sablonda karsiligi olmayan profil alanlari:")
        for ad in sablonda_eksik:
            print(f"  - {ad}")
    if profilden_eksik:
        print("[UYARI] Profilde degeri olmayan sablon tag'leri (bos render edilir):")
        for ad in profilden_eksik:
            print(f"  - {ad}")
    for uyari in uyarilar:
        print(f"[UYARI] {uyari}")

    if sablonda_eksik or profilden_eksik or uyarilar:
        print("[SONUC] Uyarilarla tamamlandi.")
        return 1 if args.strict else 0
    print("[SONUC] Tum alanlar eslesiyor.")
    return 0





# --------------------------------------------------------------------------- #
# build
# --------------------------------------------------------------------------- #
HEADER_CT = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
)
FOOTER_CT = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
)


def vurgulari_temizle(dosya: Path) -> int:
    """Render edilen belgeden tum sari vurgulari kaldirir (sablon degismez)."""
    doc = DocxDocument(str(dosya))
    parcalar = [doc.element]
    for parca in doc.part.package.parts:
        if parca.content_type in (HEADER_CT, FOOTER_CT) and hasattr(parca, "element"):
            parcalar.append(parca.element)
    sayi = 0
    for el in parcalar:
        for etiket in list(el.iter(qn("w:highlight"))):
            etiket.getparent().remove(etiket)
            sayi += 1
    doc.save(str(dosya))
    return sayi


def kalan_taglar(dosya: Path) -> list[str]:
    """Ciktida cozulmemis Jinja tag'i kaldi mi? (dosya adi, adet) listesi."""
    sonuc: list[str] = []
    with zipfile.ZipFile(dosya) as zf:
        for ad in zf.namelist():
            if re.match(r"word/(document|header\d*|footer\d*)\.xml$", ad):
                xml = zf.read(ad).decode("utf-8")
                adet = len(TAG_RE.findall(xml))
                if adet:
                    sonuc.append(f"{ad}: {adet} tag")
    return sonuc


def cmd_build(args: argparse.Namespace) -> int:
    sablon = Path(args.template).expanduser()
    profil_yolu_arg = Path(args.profile).expanduser()
    if not sablon.is_file():
        print(
            f"[HATA] Sablon bulunamadi: {sablon}\n"
            "       Once 'python build_doc.py prepare' calistirin.",
            file=sys.stderr,
        )
        return 1

    profil = profil_yukle(profil_yolu_arg)
    tpl = DocxTemplate(str(sablon))
    taglar = sablon_tagleri(tpl)
    uyarilar: list[str] = []
    baglam = baglam_olustur(profil, tpl, uyarilar)
    uyarilar.extend(bos_alan_uyarilari(profil))

    eksik = sorted(taglar - set(baglam))
    if eksik:
        uyarilar.append(
            "Sablonda olup profilde karsiligi olmayan tag'ler: " + ", ".join(eksik)
        )

    tpl.render(baglam)

    cikti = Path(args.out).expanduser() if args.out else (
        BUILDS_DIR / profil.cikti_dosya_adi()
    )
    cikti.parent.mkdir(parents=True, exist_ok=True)
    gecici = cikti.with_name(cikti.stem + ".tmp.docx")
    tpl.save(str(gecici))

    silinen = 0
    if not args.keep_highlight:
        silinen = vurgulari_temizle(gecici)

    kalanlar = kalan_taglar(gecici)
    gecici.replace(cikti)

    print(f"[OK] Belge uretildi: {cikti}")
    print(f"     Render edilen tag : {len(taglar)}")
    if not args.keep_highlight:
        print(f"     Kaldirilan vurgu  : {silinen}")
    for uyari in uyarilar:
        print(f"[UYARI] {uyari}")
    for kalan in kalanlar:
        print(f"[UYARI] Cozulmemis tag kaldi -> {kalan}")

    if args.strict and (uyarilar or kalanlar):
        return 1
    return 0


# --------------------------------------------------------------------------- #
# shot: pano / son ekran goruntusu -> shots/inbox
# --------------------------------------------------------------------------- #
RESIM_UZANTILARI = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"}


def manifest_oku() -> dict:
    if MANIFEST_PATH.is_file():
        try:
            veri = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            veri = {}
    else:
        veri = {}
    veri.setdefault("version", 1)
    veri.setdefault("shots", [])
    return veri


def manifest_yaz(veri: dict) -> None:
    MANIFEST_PATH.parent.mkdir(parents=True, exist_ok=True)
    gecici = MANIFEST_PATH.with_name("manifest.json.tmp")
    gecici.write_text(
        json.dumps(veri, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    gecici.replace(MANIFEST_PATH)


def _crop_ayristir(deger: str) -> tuple[int, int, int, int]:
    try:
        parcalar = [int(x.strip()) for x in deger.split(",")]
    except ValueError as exc:
        raise ValueError("--crop 'sol,ust,sag,alt' seklinde tam sayi olmali.") from exc
    if len(parcalar) != 4:
        raise ValueError("--crop 4 deger istemeli: sol,ust,sag,alt")
    sol, ust, sag, alt = parcalar
    if not (0 <= sol < sag and 0 <= ust < alt):
        raise ValueError("--crop degerleri gecersiz (sol<sag, ust<alt olmali).")
    return sol, ust, sag, alt


def _goruntu_al(kaynak: str, dosya: str | None, from_dir: str | None):
    """(PIL.Image, kaynak aciklamasi) dondurur. RDP/ag erisimi yoktur."""
    if kaynak == "clipboard":
        try:
            from PIL import ImageGrab
        except Exception as exc:  # pragma: no cover
            raise RuntimeError("Pano erisimi bu ortamda desteklenmiyor.") from exc
        veri = None
        if hasattr(ImageGrab, "grabclipboard"):
            veri = ImageGrab.grabclipboard()
        if veri is None:
            raise RuntimeError(
                "Pano bos: once ekran goruntusunu kopyalayin (PrintScreen/Win+Shift+S)."
            )
        if isinstance(veri, list):
            for ad in veri:
                if Path(ad).suffix.lower() in RESIM_UZANTILARI:
                    return Image.open(ad).convert("RGB"), f"clipboard:{Path(ad).name}"
            raise RuntimeError("Panoda resim dosyasi bulunamadi.")
        return veri.convert("RGB"), "clipboard"

    if kaynak == "file":
        if not dosya:
            raise RuntimeError("--source file icin --file verilmelidir.")
        yol = Path(dosya).expanduser()
        if not yol.is_file():
            raise RuntimeError(f"Dosya bulunamadi: {yol}")
        return Image.open(yol), str(yol)

    if kaynak != "latest":
        raise RuntimeError(f"Bilinmeyen kaynak: {kaynak}")

    dizin = (
        Path(from_dir).expanduser()
        if from_dir
        else Path.home() / "Pictures" / "Screenshots"
    )
    if not dizin.is_dir():
        raise RuntimeError(f"Ekran goruntusu klasoru bulunamadi: {dizin}")
    adaylar = [
        yol
        for yol in dizin.iterdir()
        if yol.is_file() and yol.suffix.lower() in RESIM_UZANTILARI
    ]
    if not adaylar:
        raise RuntimeError(f"Klasorde ekran goruntusu yok: {dizin}")
    son = max(adaylar, key=lambda yol: yol.stat().st_mtime)
    return Image.open(son), str(son)




def goreli_yol(yol: Path) -> str:
    """Proje koku altindaki yollari tasinabilir bicimde dondurur."""
    try:
        return yol.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        return yol.as_posix()


def _benzersiz_yol(dizin: Path, govde: str) -> Path:
    aday = dizin / f"{govde}.png"
    sayac = 1
    while aday.exists():
        aday = dizin / f"{govde}_{sayac}.png"
        sayac += 1
    return aday


def cmd_shot(args: argparse.Namespace) -> int:
    hedef_dizin = Path(args.out).expanduser()
    hedef_dizin.mkdir(parents=True, exist_ok=True)
    try:
        goruntu, kaynak_aciklama = _goruntu_al(args.source, args.file, args.from_dir)
    except RuntimeError as exc:
        print(f"[HATA] {exc}", file=sys.stderr)
        return 1

    kirpma = None
    if args.crop:
        try:
            kirpma = _crop_ayristir(args.crop)
        except ValueError as exc:
            print(f"[HATA] {exc}", file=sys.stderr)
            return 1
        sol, ust, sag, alt = kirpma
        if sag > goruntu.width or alt > goruntu.height:
            print(
                f"[HATA] Kirpma alani goruntu disinda "
                f"(goruntu {goruntu.width}x{goruntu.height}).",
                file=sys.stderr,
            )
            return 1
        goruntu = goruntu.crop(kirpma)

    if args.scale is not None:
        if not (0 < args.scale <= 1):
            print("[HATA] --scale 0 ile 1 arasinda olmali.", file=sys.stderr)
            return 1
        yeni = (
            max(1, round(goruntu.width * args.scale)),
            max(1, round(goruntu.height * args.scale)),
        )
        goruntu = goruntu.resize(yeni, Image.LANCZOS)

    zaman = datetime.now().strftime("%Y%m%d_%H%M%S")
    kanal = slug(args.talep_no) if args.talep_no else "shot"
    ek = f"_{slug(args.name)}" if args.name else ""
    hedef = _benzersiz_yol(hedef_dizin, f"{kanal}_{zaman}{ek}")
    goruntu.save(hedef, format="PNG")

    veri = hedef.read_bytes()
    kayit = {
        "file": goreli_yol(hedef),
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "source": args.source,
        "kaynak": kaynak_aciklama,
        "crop": args.crop,
        "scale": args.scale,
        "width": goruntu.width,
        "height": goruntu.height,
        "bytes": len(veri),
        "sha256": hashlib.sha256(veri).hexdigest(),
        "talep_no": args.talep_no,
        "note": args.note,
    }
    manifest = manifest_oku()
    manifest["shots"].append(kayit)
    manifest["updated_at"] = kayit["created_at"]
    manifest_yaz(manifest)

    print(f"[OK] Ekran goruntusu alindi: {hedef}")
    print(f"     Kaynak  : {kaynak_aciklama}")
    print(f"     Boyut   : {goruntu.width}x{goruntu.height} px")
    if kirpma:
        print(f"     Kirpma  : {kirpma}")
    print(f"     Manifest: {MANIFEST_PATH} ({len(manifest['shots'])} kayit)")
    return 0


# --------------------------------------------------------------------------- #
# from-json
# --------------------------------------------------------------------------- #
def cmd_from_json(args: argparse.Namespace) -> int:
    kaynak = Path(args.json).expanduser()
    if not kaynak.is_file():
        print(f"[HATA] JSON bulunamadi: {kaynak}", file=sys.stderr)
        return 1
    try:
        veri = json.loads(kaynak.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as exc:
        print(f"[HATA] Gecersiz JSON: satir {exc.lineno}, kolon {exc.colno}: {exc.msg}", file=sys.stderr)
        return 1

    try:
        profil = Profil.model_validate(veri)
    except ValidationError as exc:
        print("[HATA] JSON semaya uymuyor:", file=sys.stderr)
        for hata in exc.errors():
            konum = ".".join(str(p) for p in hata["loc"])
            print(f"  - {konum}: {hata['msg']}", file=sys.stderr)
        return 1

    hedef = (
        Path(args.out).expanduser()
        if args.out
        else PROFILES_DIR / f"{slug(profil.belge.talep_no)}.yaml"
    )
    yaml_yaz(profil.model_dump(exclude_none=True, mode="json"), hedef)
    print(f"[OK] Profil yazildi: {hedef}")
    return 0


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        prog="build_doc.py",
        description="ODD dokuman doldurucu (docxtpl). Web sunucusu/RDP gerektirmez.",
        epilog=(
            "Ornekler:\n"
            "  python build_doc.py prepare\n"
            "  python build_doc.py shot --source clipboard --crop 0,0,900,600\n"
            "  python build_doc.py validate --profile profiles/945596.yaml\n"
            "  python build_doc.py build --profile profiles/945596.yaml\n"
            "  python build_doc.py from-json --json profil.json"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    alt = ap.add_subparsers(dest="komut", required=True)

    p_prep = alt.add_parser(
        "prepare", help="Kaynak docx'teki sari alanlari {{ }} tag'lerine cevirir"
    )
    p_prep.add_argument(
        "--source",
        default=str(DEFAULT_SOURCE),
        help="Kaynak .docx (varsayilan: proje kokundeki ODD dokumani)",
    )
    p_prep.add_argument(
        "--out",
        default=str(TEMPLATE_PATH),
        help="Uretilecek sablon yolu (varsayilan: templates/odd_template.docx)",
    )
    p_prep.set_defaults(func=cmd_prepare)

    p_shot = alt.add_parser(
        "shot", help="Pano / son ekran goruntusunu shots/inbox'a alir"
    )
    p_shot.add_argument(
        "--source",
        choices=["clipboard", "latest", "file"],
        default="clipboard",
        help="clipboard: pano, latest: ekran goruntusu klasorundeki en yeni, file: --file",
    )
    p_shot.add_argument("--file", help="--source file icin gorsel yolu")
    p_shot.add_argument(
        "--from-dir", help="--source latest icin klasor (varsayilan: Pictures/Screenshots)"
    )
    p_shot.add_argument("--crop", help="Kirpma: 'sol,ust,sag,alt' (px)")
    p_shot.add_argument("--scale", type=float, help="Olceklendirme (0-1 arasi)")
    p_shot.add_argument("--name", help="Dosya adina eklenecek etiket")
    p_shot.add_argument("--talep-no", help="Dosya adi oneki (or. 945596)")
    p_shot.add_argument("--note", default="", help="Manifest notu")
    p_shot.add_argument(
        "--out", default=str(SHOTS_INBOX), help="Hedef klasor (varsayilan: shots/inbox)"
    )
    p_shot.set_defaults(func=cmd_shot)

    p_val = alt.add_parser(
        "validate", help="Profil + sablon tag'lerini dogrular, eksik tag uyarisi verir"
    )
    p_val.add_argument("--profile", required=True, help="Profil YAML yolu")
    p_val.add_argument(
        "--template", default=str(TEMPLATE_PATH), help="Sablon .docx yolu"
    )
    p_val.add_argument(
        "--strict", action="store_true", help="Uyari varsa 1 ile cik"
    )
    p_val.set_defaults(func=cmd_validate)

    p_build = alt.add_parser(
        "build", help="Profil + sablon -> builds/<talep>_ODD_<versiyon>.docx"
    )
    p_build.add_argument("--profile", required=True, help="Profil YAML yolu")
    p_build.add_argument(
        "--template", default=str(TEMPLATE_PATH), help="Sablon .docx yolu"
    )
    p_build.add_argument("--out", help="Cikti docx yolu (varsayilan: builds/...)")
    p_build.add_argument(
        "--keep-highlight",
        action="store_true",
        help="Ciktida sari vurgulari koru (varsayilan: temizle)",
    )
    p_build.add_argument(
        "--strict", action="store_true", help="Uyari varsa 1 ile cik"
    )
    p_build.set_defaults(func=cmd_build)

    p_json = alt.add_parser(
        "from-json", help="HTML formunun urettigi JSON'u YAML profile cevirir"
    )
    p_json.add_argument("--json", required=True, help="Girdi JSON yolu")
    p_json.add_argument(
        "--out", help="Cikti YAML yolu (varsayilan: profiles/<talep_no>.yaml)"
    )
    p_json.set_defaults(func=cmd_from_json)

    args = ap.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())


