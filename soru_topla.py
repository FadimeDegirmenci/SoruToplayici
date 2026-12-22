import re
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from protego import Protego

# ------------------------------------------------------------
# AYARLAR
# ------------------------------------------------------------

# Script'in sitelere kendini tanıttığı isim
KULLANICI_ADI = "SoruToplayici/1.0"

# Aynı siteyi yormamak için iki istek arasındaki bekleme (saniye)
BEKLEME = 3

# Elle kopyaladığın sosyal medya soruları (her satıra bir soru)
SOSYAL_MEDYA_DOSYASI = "sosyal_medya.txt"

# Kamu malı kişilik maddeleri (İngilizce)
IPIP_ADRESI = "https://ipip.ori.org/AlphabeticalItemList.htm"

KULLANILABILIR = "Kullanılabilir"
SADECE_ILHAM = "Sadece ilham"
BELIRSIZ = "Belirsiz"

# ------------------------------------------------------------
# KAYNAK SİTELER
# Yeni site eklemek için ilgili dilin listesine link ekle
# ------------------------------------------------------------

SITELER = {
    "tr": [
        "https://www.milliyet.com.tr/pembenar/kisisel-gelisim-ve-enerji-egitmeni-sevgi-keles/kendinizi-tanimak-icin-50-guclu-soru-6759797",
        "https://www.ntv.com.tr/n-life/lifestyle/hayati-anlamak-icin-kendinize-sormaniz-gereken-sorular,r1zNHwuMLECZ4aCwMg8IVw",
        "https://www.habergazetesi.com.tr/kendini-tanimak-icin-sorabilecegin-3-derin-soru",
        "https://www.habergazetesi.com.tr/hayat-amacini-bulmak-icin-sormaniz-gereken-3-soru",
        "https://ahaslides.com/tr/blog/quiz-for-myself/",
        "https://ahaslides.com/tr/blog/we-are-not-really-strangers-questions/",
        "https://ahaslides.com/tr/blog/couples-quiz-questions/",
        "https://ahaslides.com/tr/blog/best-friend-quiz/",
        "https://www.diken.com.tr/?p=1405136",
        "https://listelist.com/sevgililere-sorulacak-sorular/",
        "https://listelist.com/iliskinizi-guclendirmek-icin-sorular/",
        "https://www.jotform.com/tr/blog/kisilik-testi-sorulari/",
        # Felsefi sorular
        "https://tr.gottamentor.com/225-philosophical-thought-provoking-questions-thatll-get-your-wheels-turning",
        "https://www.p4cakademisi.com/yetiskinler-icin-beyin-yakan-felsefi-sorular/",
        "https://dusuncelab.com/p4c/p4c-nasil-uygulanir/",
        "https://philotopia.com/cocugunuza-nasil-felsefi-sorular-sorarsiniz/",
        "https://evrimagaci.org/belki-de-hicbir-zaman-cozemeyecegimiz-8-buyuk-felsefi-soru-4275",
        "https://leadingwithquestions.com/tr/conversation/50-questions-to-spark-deep-conversation__trashed-2/",
    ],
    # İngilizce: açmak için aşağıdaki satırların başındaki # işaretini sil
    # "en": [
    #     "https://psychcentral.com/blog/ready-set-journal-64-journaling-prompts-for-self-discovery",
    #     "https://blog.mylifenote.ai/daily-journal-prompts/",
    #     "https://theliven.com/blog/wellbeing/dopamine-management/journal-prompts-for-self-discovery",
    # ],
    # Arapça: açmak için # işaretlerini sil ve listeye site linki ekle
    # "ar": [
    # ],
}

# ------------------------------------------------------------
# PANELLER
# Soruda geçen kelimelere bakarak paneli tahmin eder.
# Kelimeler kök halindedir: "korku" -> korkum, korkular, korkutan
# ------------------------------------------------------------

PANELLER = {
    "tr": {
        "Değerler": ["değerler", "ilke", "önem ver", "vazgeçilmez", "dürüst", "adalet"],
        "Kişilik": ["kişilik", "karakter", "içe dönük", "dışa dönük", "tanımla", "nasıl biri", "mizaç"],
        "Güçlü yönler": ["güçlü yön", "yetenek", "iyi olduğun", "becer", "başarı", "üstün"],
        "Gölge yönler": ["zayıf", "kusur", "kıskan", "öfke", "pişman", "yalan", "hata", "utan"],
        "İnançlar ve anlam": ["inanç", "inan", "anlamı", "hayatın amac", "ölüm", "manevi", "dua", "kader"],
        "Duygular": ["duygu", "hisset", "hissed", "ağla", "üzgün", "üzüntü", "üzen"],
        "Korkular": ["kork", "kaygı", "endişe", "fobi"],
        "Özgüven": ["özgüven", "kendine güven", "özsaygı", "kendini sev", "yetersiz"],
        "Stresle baş etme": ["stres", "baş et", "başa çık", "sakinleş", "rahatla", "zor zaman", "bunal"],
        "Mutluluk ve şükür": ["mutlu", "şükür", "şükret", "minnet", "keyif", "neşe", "gülümse"],
        "Aile": ["aile", "anne", "baba", "kardeş", "ebeveyn", "çocuk iste"],
        "Arkadaşlık": ["arkadaş", "dost"],
        "Aşk": ["aşk", "aşık", "sevgili", "partner", "evlilik", "evlen", "romantik", "flört"],
        "İletişim ve sınırlar": ["iletişim", "sınır", "hayır de", "tartış", "dinle", "anlaşmazlık", "özür"],
        "Çocukluk ve anılar": ["çocukluk", "çocukken", "anı", "anın", "hatırla", "geçmiş", "küçükken"],
        "Hedefler ve hayaller": ["hedef", "hayalin", "hayaller", "gelecek", "yıl sonra", "başarmak"],
        "Alışkanlıklar": ["alışkanlık", "rutin", "her gün", "her sabah", "uyku", "uyan"],
        "Kariyer ve para": ["kariyer", "meslek", "iş yer", "işin", "para", "maaş", "patron", "zengin"],
        "Karar verme": ["karar", "seçim", "tercih", "risk", "ikilem"],
        "Hangisini seçerdin? ve hayal gücü": ["hangisini seç", "yoksa", "olsaydı", "süper güç", "ıssız ada", "zaman makinesi", "imkanın olsa"],
        "Felsefe": ["felsef", "özgür irade", "özgürlük", "gerçeklik", "hakikat", "bilinç", "evren", "varoluş", "ahlak", "etik", "mutlak", "mümkün mü"],
    },
    # İngilizce: açmak için aşağıdaki satırların başındaki # işaretini sil
    # "en": {
    #     "Değerler": ["value", "principle", "matters most", "honest", "integrity"],
    #     "Kişilik": ["personality", "introvert", "extrovert", "describe yourself", "character"],
    #     "Güçlü yönler": ["strength", "talent", "skill", "good at", "proud"],
    #     "Gölge yönler": ["weakness", "flaw", "jealous", "anger", "angry", "regret", "shame", "mistake"],
    #     "İnançlar ve anlam": ["belief", "believe", "meaning", "purpose", "death", "spiritual", "faith"],
    #     "Duygular": ["emotion", "feel", "cry", "sad"],
    #     "Korkular": ["fear", "afraid", "scare", "anxious", "worry"],
    #     "Özgüven": ["confiden", "self-esteem", "self-worth", "love yourself"],
    #     "Stresle baş etme": ["stress", "cope", "calm", "overwhelm", "relax"],
    #     "Mutluluk ve şükür": ["happy", "happiness", "grateful", "gratitude", "joy", "smile"],
    #     "Aile": ["family", "mother", "father", "parent", "sibling", "brother", "sister"],
    #     "Arkadaşlık": ["friend"],
    #     "Aşk": ["romantic", "partner", "marriage", "dating", "in love"],
    #     "İletişim ve sınırlar": ["communicat", "boundar", "say no", "argue", "conflict", "apolog"],
    #     "Çocukluk ve anılar": ["childhood", "as a child", "memory", "memories", "past"],
    #     "Hedefler ve hayaller": ["goal", "dream", "future", "years from now", "achieve"],
    #     "Alışkanlıklar": ["habit", "routine", "every day", "morning", "sleep"],
    #     "Kariyer ve para": ["career", "job", "money", "salary", "boss", "work"],
    #     "Karar verme": ["decision", "decide", "choice", "risk"],
    #     "Hangisini seçerdin? ve hayal gücü": ["would you rather", "if you could", "superpower", "imagine"],
    # },
    # Arapça: açmak için aşağıdaki satırların başındaki # işaretini sil
    # "ar": {
    #     "Değerler": ["قيم", "مبدأ", "مبادئ", "صدق"],
    #     "Kişilik": ["شخصيت", "شخصية", "انطوائي", "تصف نفسك"],
    #     "Güçlü yönler": ["نقاط القوة", "نقاط قوتك", "موهبة", "مهارة", "مهارات"],
    #     "Gölge yönler": ["ضعف", "عيوب", "غيرة", "غضب", "ندم", "خجل"],
    #     "İnançlar ve anlam": ["إيمان", "تؤمن", "معنى", "الموت", "روحي"],
    #     "Duygular": ["مشاعر", "تشعر", "شعور", "تبكي", "حزن"],
    #     "Korkular": ["خوف", "تخاف", "مخاوف", "قلق"],
    #     "Özgüven": ["الثقة بالنفس", "ثقتك بنفسك", "تحب نفسك"],
    #     "Stresle baş etme": ["ضغوط", "توتر", "تهدأ", "استرخاء"],
    #     "Mutluluk ve şükür": ["سعادة", "سعيد", "ممتن", "امتنان", "شكر"],
    #     "Aile": ["عائلة", "عائلتك", "أسرة", "والديك", "أمك", "أبيك"],
    #     "Arkadaşlık": ["صديق", "أصدقاء", "صداقة"],
    #     "Aşk": ["زواج", "شريك", "رومانسي"],
    #     "İletişim ve sınırlar": ["تواصل", "حدود", "اعتذار", "خلاف"],
    #     "Çocukluk ve anılar": ["طفولة", "طفولتك", "ذكرى", "ذكريات", "الماضي"],
    #     "Hedefler ve hayaller": ["هدف", "أهداف", "حلم", "أحلام", "مستقبل"],
    #     "Alışkanlıklar": ["عادة", "عادات", "روتين", "كل يوم", "نوم"],
    #     "Kariyer ve para": ["وظيفة", "مهنة", "المال", "راتب", "عملك"],
    #     "Karar verme": ["قرار", "قرارات", "مخاطرة"],
    #     "Hangisini seçerdin? ve hayal gücü": ["لو كنت", "لو كان", "تخيل", "أيهما"],
    # },
}


# ------------------------------------------------------------
# METİN İŞLEMLERİ
# ------------------------------------------------------------

def kucult(metin, dil):
    # Python "I" harfini "i" yapar; Türkçede "ı" olmalı
    if dil == "tr":
        metin = metin.replace("İ", "i").replace("I", "ı")
    return metin.lower()


def temizle(metin):
    # Fazla boşlukları tek boşluğa indir
    metin = re.sub(r"\s+", " ", metin).strip()
    # Baştaki "1.", "12-", "3)" gibi numaraları ve madde işaretlerini sil
    metin = re.sub(r"^[\s•·▪●*=–—-]*(?:\d{1,3}\s*[.)\-–:]+\s*)?", "", metin)
    # Baştaki ve sondaki tırnakları sil
    return metin.strip(" \"“”'‘’«»")


def uygun_mu(soru):
    # Çok kısa ("Neden?") ve çok uzun metinleri ele
    return len(soru.split()) >= 3 and len(soru) <= 200


def sorulari_ayikla(html):
    sayfa = BeautifulSoup(html, "html.parser")

    # Menü, alt bilgi, form gibi içerik dışı bölümleri at
    for etiket in sayfa(["script", "style", "nav", "footer", "aside", "form", "noscript", "button"]):
        etiket.decompose()

    # Her madde, paragraf ve satır sonu ayrı satır olsun
    for etiket in sayfa.find_all(["br", "p", "li", "div", "td", "h1", "h2", "h3", "h4", "h5", "h6"]):
        etiket.insert_before("\n")
        etiket.insert_after("\n")

    sorular = []
    for satir in sayfa.get_text().split("\n"):
        satir = temizle(satir)
        if "?" not in satir and "؟" not in satir:
            continue

        # Satırın tamamı kısa bir soruysa olduğu gibi al
        if satir.endswith(("?", "؟")) and len(satir) <= 200:
            adaylar = [satir]
        # Uzun paragrafsa içinden sadece soru cümlelerini al
        else:
            adaylar = re.findall(r"[^.!?؟…]+[?؟]", satir)

        for aday in adaylar:
            aday = temizle(aday)
            if uygun_mu(aday):
                sorular.append(aday)
    return sorular


def panel_bul(soru, dil):
    metin = kucult(soru, dil)
    puanlar = {}
    for panel, kelimeler in PANELLER.get(dil, {}).items():
        puan = 0
        for kelime in kelimeler:
            # Arapçada kelime önüne ek geldiği için kelimenin içinde ara
            if dil == "ar":
                bulundu = kelime in metin
            # Diğer dillerde sadece kelime başında ara
            else:
                bulundu = re.search(r"\b" + re.escape(kelime), metin)
            if bulundu:
                puan += 1
        if puan:
            puanlar[panel] = puan

    if not puanlar:
        return BELIRSIZ

    # İki panel eşit puan aldıysa karar verme, sana bırak
    en_yuksek = max(puanlar.values())
    kazananlar = [p for p, puan in puanlar.items() if puan == en_yuksek]
    return kazananlar[0] if len(kazananlar) == 1 else BELIRSIZ


# ------------------------------------------------------------
# İNTERNET İŞLEMLERİ
# ------------------------------------------------------------

oturum = requests.Session()
oturum.headers["User-Agent"] = KULLANICI_ADI

# Her sitenin robots.txt dosyası bir kez okunur, burada saklanır
robots_kayitlari = {}


def izin_var_mi(adres):
    parca = urlsplit(adres)
    site = f"{parca.scheme}://{parca.netloc}"

    if site not in robots_kayitlari:
        try:
            cevap = oturum.get(site + "/robots.txt", timeout=20)
            if cevap.status_code == 200:
                robots_kayitlari[site] = Protego.parse(cevap.text)
            # 404 gibi durumlarda kural dosyası yoktur, izin var sayılır
            elif 400 <= cevap.status_code < 500:
                robots_kayitlari[site] = Protego.parse("")
            # Sunucu hatasında emin olamayız, siteyi atla
            else:
                robots_kayitlari[site] = None
        except requests.RequestException:
            robots_kayitlari[site] = None

    kurallar = robots_kayitlari[site]
    return kurallar is not None and kurallar.can_fetch(adres, KULLANICI_ADI)


def sayfa_indir(adres):
    if not izin_var_mi(adres):
        print("   ATLANDI: site izin vermiyor veya robots.txt okunamadı")
        return None
    time.sleep(BEKLEME)
    try:
        cevap = oturum.get(adres, timeout=30)
        cevap.raise_for_status()
        return cevap.content
    except requests.RequestException as hata:
        print(f"   ATLANDI: {hata}")
        return None


# ------------------------------------------------------------
# KAYNAKLARDAN TOPLAMA
# ------------------------------------------------------------

def kayit_olustur(soru, panel, dil, kaynak, link, lisans):
    return {"soru": soru, "panel": panel, "dil": dil,
            "kaynak": kaynak, "link": link, "lisans": lisans}


def ipip_topla():
    print(f"IPIP: {IPIP_ADRESI}")
    html = sayfa_indir(IPIP_ADRESI)
    if html is None:
        return []

    kayitlar = []
    for satir in BeautifulSoup(html, "html.parser").find_all("tr"):
        hucreler = [temizle(h.get_text(" ")) for h in satir.find_all(["th", "td"])]
        # Madde satırları: 1. sütun kod (H1131), 2. sütun metin
        if len(hucreler) >= 2 and re.match(r"[A-Za-z]+\d+", hucreler[0]) and hucreler[1]:
            kayitlar.append(kayit_olustur(
                hucreler[1], "Kişilik", "en", "IPIP", IPIP_ADRESI, KULLANILABILIR))
    print(f"   {len(kayitlar)} madde bulundu")
    return kayitlar


def siteleri_topla():
    kayitlar = []
    for dil, adresler in SITELER.items():
        for adres in adresler:
            print(f"[{dil}] {adres}")
            html = sayfa_indir(adres)
            if html is None:
                continue
            sorular = sorulari_ayikla(html)
            print(f"   {len(sorular)} soru bulundu")
            kaynak = urlsplit(adres).netloc.removeprefix("www.")
            for soru in sorular:
                kayitlar.append(kayit_olustur(
                    soru, panel_bul(soru, dil), dil, kaynak, adres, SADECE_ILHAM))
    return kayitlar


def sosyal_medya_topla():
    dosya = Path(SOSYAL_MEDYA_DOSYASI)
    if not dosya.exists():
        print(f"{SOSYAL_MEDYA_DOSYASI} yok, sosyal medya soruları atlandı")
        return []

    kayitlar = []
    for satir in dosya.read_text(encoding="utf-8-sig").splitlines():
        soru = temizle(satir)
        if soru:
            kayitlar.append(kayit_olustur(
                soru, panel_bul(soru, "tr"), "tr", "Sosyal medya", "", SADECE_ILHAM))
    print(f"{SOSYAL_MEDYA_DOSYASI}: {len(kayitlar)} soru")
    return kayitlar


def tekrarlari_sil(kayitlar):
    gorulenler = set()
    sonuc = []
    for kayit in kayitlar:
        # Büyük/küçük harf ve noktalama farkını yok say
        anahtar = re.sub(r"[^\w]+", " ", kucult(kayit["soru"], kayit["dil"])).strip()
        if anahtar not in gorulenler:
            gorulenler.add(anahtar)
            sonuc.append(kayit)
    return sonuc


# ------------------------------------------------------------
# EXCEL
# ------------------------------------------------------------

def excel_yaz(kayitlar):
    kitap = Workbook()
    sayfa = kitap.active
    sayfa.title = "Sorular"

    sayfa.append(["Soru", "Panel", "Dil", "Kaynak", "Link",
                  "Lisans durumu", "Düzeltilmiş hali", "Onay"])
    for k in kayitlar:
        sayfa.append([k["soru"], k["panel"], k["dil"], k["kaynak"],
                      k["link"], k["lisans"], "", ""])

    # Başlık satırının görünümü
    for hucre in sayfa[1]:
        hucre.font = Font(bold=True, color="FFFFFF")
        hucre.fill = PatternFill("solid", fgColor="4F6D7A")

    # Sütun genişlikleri
    for sutun, genislik in zip("ABCDEFGH", [60, 28, 6, 20, 30, 16, 60, 10]):
        sayfa.column_dimensions[sutun].width = genislik

    # Uzun sorular hücre içinde alt satıra geçsin
    for satir in sayfa.iter_rows(min_row=2):
        for hucre in satir:
            hucre.alignment = Alignment(vertical="top", wrap_text=hucre.column in (1, 7))

    # Başlık sabit kalsın, sütunlarda filtre olsun
    sayfa.freeze_panes = "A2"
    sayfa.auto_filter.ref = sayfa.dimensions

    # Onay sütununda Evet/Hayır listesi
    if kayitlar:
        liste = DataValidation(type="list", formula1='"Evet,Hayır"', allow_blank=True)
        sayfa.add_data_validation(liste)
        liste.add(f"H2:H{len(kayitlar) + 1}")

    # Dosya adında tarih var, böylece düzelttiğin eski dosyanın üzerine yazmaz
    ad = f"sorular_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx"
    kitap.save(ad)
    return ad


# ------------------------------------------------------------
# ÇALIŞTIRMA
# ------------------------------------------------------------

def main():
    # Türkçe sorular Excel'de önce gelsin, IPIP sona
    kayitlar = siteleri_topla() + sosyal_medya_topla() + ipip_topla()
    kayitlar = tekrarlari_sil(kayitlar)

    if not kayitlar:
        print("\nHiç soru toplanamadı, Excel oluşturulmadı.")
        return

    ad = excel_yaz(kayitlar)
    belirsiz = sum(k["panel"] == BELIRSIZ for k in kayitlar)
    print(f"\nBitti: {len(kayitlar)} soru -> {ad}")
    print(f"Paneli belirsiz olan: {belirsiz}")


if __name__ == "__main__":
    main()