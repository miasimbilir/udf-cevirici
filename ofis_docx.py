#!/usr/bin/env python3
"""ofis_docx.py — .doc / .rtf / .odt / .pages belgesini, bilgisayardaki ofis programına .docx yaptırır.

Bu biçimleri kendimiz düzgün okuyamayız (macOS'un yerleşik dönüştürücüsü tabloları, üst/altbilgiyi ve
sayfa boyutunu kaybediyor; 03.10.2026'da denendi). Bu yüzden belge, kullanıcının bilgisayarında kurulu
programa açtırılıp .docx olarak kaydettirilir; ardından docx_udf.py ile UDF'ye çevrilir.

Sıra:
  Windows : Microsoft Word (COM, görünmez) -> LibreOffice
  macOS   : .pages için Pages; diğerleri için Microsoft Word (yoksa Pages, o da yoksa LibreOffice)
Kullanıcının dosyasına dokunulmaz: kopyası geçici bir klasörde açılır, .docx de orada üretilir. Kopya,
açılmadan önce ağa/internete uzanan bağlantılardan (uzak şablon vb.) temizlenir (19.12.2026).

Kullanım:
    python3 araclar/ofis_docx.py belge.doc -o belge.docx
"""
import argparse
import html
import os
import posixpath
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import uuid
import xml.etree.ElementTree as ET
import zipfile
import zlib

UZANTILAR = ('.doc', '.dot', '.docm', '.dotx', '.dotm', '.rtf', '.odt', '.pages')
ZAMAN = 180                                       # saniye; büyük belgede Word yavaş açılabilir
_NO_WINDOW = 0x08000000 if os.name == 'nt' else 0

WORD_MAC = 'com.microsoft.Word'
PAGES_MAC = 'com.apple.Pages'


class OfisHatasi(Exception):
    """Kullanıcıya gösterilecek, anlaşılır hata."""


def destekli(yol):
    return os.path.splitext(yol)[1].lower() in UZANTILAR


def _mac_uygulama_var(bundle):
    r = subprocess.run(['mdfind', f'kMDItemCFBundleIdentifier == "{bundle}"'],
                       capture_output=True, text=True, timeout=20)
    return any(p.endswith('.app') for p in r.stdout.splitlines())


def _libreoffice():
    for p in (shutil.which('soffice'), shutil.which('libreoffice'),
              '/Applications/LibreOffice.app/Contents/MacOS/soffice',
              r'C:\Program Files\LibreOffice\program\soffice.exe',
              r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if p and os.path.exists(p):
            return p
    return None


def _calistir(cmd, env=None, kodlama=None):
    r = subprocess.run(cmd, capture_output=True, text=True, encoding=kodlama, errors='replace', timeout=ZAMAN,
                       env=env, creationflags=_NO_WINDOW)
    return r.returncode, (r.stderr or r.stdout or '').strip()


# ---------------------------------------------------------------- macOS
# Word ve Pages korumalı alanda (sandbox) çalışır. AppleScript'in "open" komutuyla verilen dosya Word'de
# "Dosyaya Erişim İzni Ver" penceresi açıyor; Finder'daki çift tıklamanın yaptığı gibi `open -b` ile
# açılan dosya ise izin sormadan açılıyor (03.10.2026'da sınandı). Word'ün kaydedebildiği yerler:
#   - kendi klasörü (Containers/com.microsoft.Word): macOS artık bize okutmuyor (18.10.2026, macOS 27:
#     "Operation not permitted"; 1.2.1 ve 1.2.2 bu yüzden Mac'te .doc çeviremiyordu);
#   - başka bir yol: "Dosyaya Erişim İzni Ver" penceresi açıyor;
#   - `open -b` ile açtığı dosyanın yolu (kapattıktan sonra da). Bu yüzden önce boş bir .docx'i açıp
#     kapattırıyor, sonra belgeyi o yola kaydettiriyoruz. Belgenin kendi yoluna kaydetmek .doc'ta oluyor
#     ama .rtf'de Word yine Kaydet paneli açıyor (18.10.2026 sınandı).
# Pages ise /tmp'ye yazabiliyor.
_AS_BEKLE = '''
        repeat 240 times
            if (exists document ad) then exit repeat
            delay 0.5
        end repeat
        set d to document ad'''

_AS_WORD = '''on run argv
    set ad to item 1 of argv
    set hedef to item 2 of argv
    set kapat to item 3 of argv
    set bos to item 4 of argv
    tell application id "com.microsoft.Word"
        -- Boş .docx yalnız Word'e o yola yazma izni kazandırmak için açılır; hemen kapatılır.
        repeat 240 times
            if (exists document bos) then exit repeat
            delay 0.5
        end repeat
        close document bos saving no''' + _AS_BEKLE + '''
        save as d file name hedef file format format document
        -- Yalnız bizim (benzersiz adlı) belgemiz kapatılır; "active document" kullanıcının belgesi olabilir.
        -- Farklı kaydedince belgenin adı değişir: önce yeni adla, olmazsa eski başvuruyla denenir.
        -- "count of documents" Word'de hata verir (-1708); "count documents" çalışır (18.10.2026 sınandı).
        try
            close document bos saving no
        on error
            try
                close d saving no
            end try
        end try
        if kapat is "1" and (count documents) is 0 then quit saving no
    end tell
end run'''

_AS_PAGES = '''on run argv
    set ad to item 1 of argv
    set hedef to item 2 of argv
    set kapat to item 3 of argv
    tell application id "com.apple.Pages"''' + _AS_BEKLE + '''
        export d to (POSIX file hedef) as Microsoft Word
        close d saving no
        if kapat is "1" and (count documents) is 0 then quit
    end tell
end run'''


def _mac_calisiyor(bundle):
    r = subprocess.run(['osascript', '-e', f'application id "{bundle}" is running'],
                       capture_output=True, text=True, timeout=20)
    return r.stdout.strip() == 'true'


def _mac(kaynak, bundle, betik):
    d = tempfile.mkdtemp(prefix='udf_ofis_', dir='/tmp' if os.path.isdir('/tmp') else None)
    kok = 'udf-cevirici-' + uuid.uuid4().hex[:8]          # kullanıcının açık belgeleriyle karışmasın
    ad = kok + os.path.splitext(kaynak)[1].lower()
    kopya = os.path.join(d, ad)
    # Çıktının adı kaynaktan ayrı: kaynak da .docx olunca (gömülü parçalı belge) ikisi aynı yola düşüp
    # biri ötekinin üzerine yazılıyordu (19.11.2026)
    hedef = os.path.join(d, kok + '-cikti.docx' if bundle == WORD_MAC else 'cikti.docx')
    try:
        if os.path.isdir(kaynak):                            # eski .pages klasör olabilir
            shutil.copytree(kaynak, kopya)
        else:
            shutil.copyfile(kaynak, kopya)
        kapat = '0' if _mac_calisiyor(bundle) else '1'       # kullanıcı zaten açmışsa programı kapatma
        acilacak, bos = [kopya], None
        if bundle == WORD_MAC:
            bos = _bos_docx(hedef)
            acilacak.insert(0, hedef)
        kod, msg = _calistir(['open', '-g', '-b', bundle] + acilacak)
        if kod != 0:
            return None, msg or 'program açılamadı'
        kod, msg = _calistir(['osascript', '-e', betik, ad, hedef, kapat, os.path.basename(hedef)])
        if _docx_mi(hedef):
            with open(hedef, 'rb') as f:
                veri = f.read()
            if veri != bos:                                  # Word kaydetmediyse boş belge yerinde durur
                return veri, None
        if '-1743' in msg or 'not allowed' in msg.lower():
            return None, ('macOS izin vermedi. Sistem Ayarları → Gizlilik ve Güvenlik → Otomasyon bölümünde '
                          'UDF Çevirici için ' + ('Word' if bundle == WORD_MAC else 'Pages') + ' kutusunu açın')
        if '-1712' in msg:
            prog = 'Word' if bundle == WORD_MAC else 'Pages'
            return None, f'{prog} yanıt vermedi. {prog} içinde açık bir pencere varsa kapatıp yeniden deneyin'
        return None, msg or f'çıkış kodu {kod}'
    finally:
        shutil.rmtree(d, ignore_errors=True)


def _bos_docx(yol):
    """Boş bir .docx yazar; içeriğini döndürür."""
    w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    with zipfile.ZipFile(yol, 'w') as z:
        z.writestr('[Content_Types].xml',
                   '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/'
                   '2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-'
                   'package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-'
                   'officedocument.wordprocessingml.document.main+xml"/></Types>')
        z.writestr('_rels/.rels',
                   '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/'
                   'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
                   'officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/document.xml',
                   f'<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="{w}"><w:body><w:p/></w:body>'
                   '</w:document>')
    with open(yol, 'rb') as f:
        return f.read()


def _docx_mi(yol):
    try:
        with zipfile.ZipFile(yol) as z:
            return 'word/document.xml' in z.namelist()
    except (OSError, zipfile.BadZipFile):
        return False


# ---------------------------------------------------------------- Dış bağlantı temizliği (19.12.2026)
# Belge, ağdaki ya da internetteki bir dosyaya bağlanabilir: OOXML'de settings.xml.rels içindeki uzak
# şablon (attachedTemplate), çerçeve/alt belge/bağlı resim/OLE bağlantıları, adres mektup veri kaynağı; RTF'de
# {\*\template ...}, INCLUDEPICTURE/INCLUDETEXT alanları, bağlı resmin pibName özelliği, {\*\mailmerge ...};
# ODT'de meta:template ve dışarıdan çekilen resim/nesne. Word belgeyi açarken bunlara uzanır; Windows'ta
# \\sunucu\paylaşım yolu kullanıcının NTLM özetini o sunucuya gönderir (dış geliştirici bildirimi).
# İlke (kullanıcı kararı): sıradan belgeler için ücretsiz bir araç; REDDETMEK yerine TEMİZLENİR.
#   - Temizlik her iki işletim sisteminde yapılır; program her zaman temizlenmiş KOPYAYI açar.
#   - Reddetme yalnız Windows'ta ve yalnız Word'ün açılışta yükleyeceği yerde somut bir ağ hedefi
#     (\\sunucu, sunuculu file:, şablonda http/https) varken ve bu temizlenemiyorsa olur (NTLM sızıntısı
#     Windows sorunudur). Mac'te temizlenemeyen parça olduğu gibi bırakılır.
#   - Tür uzantıdan değil İÇERİKTEN anlaşılır: Word de öyle yapar (.doc adlı RTF ya da HTML çok yaygın).
#   - Yerel hedefler (C:\..., file:///C:/..., göreli yol) bırakılır: ağa çıkmazlar; yerel şablon da kalır.
#   - Köprüler (hyperlink) açılışta çekilmez; yalnız \\sunucu ya da sunuculu file: köprüsü nötrlenir, çünkü
#     köprü türündeki ilişki resim bağlantısı gibi de kullanılabilir.
#   - Kaldırılan bağlantının yerine NOTR_HEDEF yazılır: göreli yol olduğundan Word onu geçici klasörde
#     arar, bulamaz; ağa çıkmaz. İlişki kimliği yerinde kaldığı için belge "bozuk" sayılmaz.
#   - .doc (ikili OLE): ağdaki ekli şablon ve adres mektup yolu SttbfAssoc'ta yerinde nötrlenir
#     (_doc_iliskili_temizle, 19.12.2026). Bağlı resimler (Data akışı) ve alan kodları (parça tablosu)
#     dağınık durduğu için onlara dokunulmaz; Windows'ta UpdateLinksAtOpen kapatılarak önlem alınır.
NOTR_HEDEF = 'udf-cevirici-dis-baglanti-kaldirildi'
_AZAMI_PARCA = 200 * 1024 * 1024                  # incelenecek tek XML parçası için üst sınır
son_temizlik = []                                 # son docx_yap çağrısında yapılan temizlik (uyarı olarak gösterilir)

# Notların baş kısmı sabittir: uygulama.py bunları SADE_UYARI ile sade cümleye çevirir
NOT_SABLON = 'dış şablon bağlantısı kaldırıldı'
NOT_BAGLANTI = 'dış resim/dosya bağlantısı kaldırıldı'
NOT_BIRLESTIRME = 'adres mektup veri kaynağı bağlantısı kaldırıldı'
NOT_DDE = 'DDE bağlantısı kaldırıldı'


class _Temizlenemez(Exception):
    """Temizleyici bir parçayı güvenle işleyemedi."""


class _Riskli(Exception):
    """Temizlenemeyen biçimde (HTML/XML) somut bir ağ hedefi var."""


class _Parolali(Exception):
    """Belge parolayla şifrelenmiş."""


def _windows():
    return os.name == 'nt'


def _yol_temiz(s):
    return (s or '').lstrip(''.join(chr(i) for i in range(33))).strip('"\'').strip()


def _ag_yolu(s):
    """Windows'ta SMB'ye (dolayısıyla NTLM'e) giden yol: \\sunucu\\…, //sunucu/…, \\\\?\\UNC\\…,
    file://sunucu/…, file:////sunucu/…, file:\\\\sunucu. Yerel: C:\\…, file:///C:/…, \\\\?\\C:\\…, göreli yol."""
    s = _yol_temiz(s)
    m = re.match(r'(?i)file:([/\\]*)(.*)', s, re.S)
    if m:
        n, geri = len(m.group(1)), m.group(2)
        if n == 2:
            sunucu = re.split(r'[/\\]', geri, 1)[0]
            return bool(sunucu) and sunucu.lower() != 'localhost'
        return n >= 4
    if len(s) > 2 and s[0] in '/\\' and s[1] in '/\\':
        r = s[2:]
        if r[:1] == '?':
            return r[2:5].lower() == 'unc'
        if r[:1] == '.':
            return False
        return bool(r.lstrip('/\\'))
    return False


def _uzak(s):
    """Açılışta ağa/internete çıkabilecek hedef: ağ yolu ya da file: dışında iki harften uzun bir şema
    (http:, https:, ftp:, mhtml:…). data: belgenin içindedir; tek harf sürücüdür (C:)."""
    s = _yol_temiz(s)
    if _ag_yolu(s):
        return True
    m = re.match(r'([A-Za-z][A-Za-z0-9+.\-]*):', s)
    return bool(m and len(m.group(1)) > 1 and m.group(1).lower() not in ('data', 'file'))


def _icinde_uzak(s, yalniz_ag=False):
    """Bağlantı dizesi / alan kodu içinde uzak hedef var mı (Data Source=\\\\sunucu\\…, "\\\\sunucu\\a.png")."""
    s = (s or '').replace('\\\\', '\\') if '\\\\\\\\' in (s or '') else (s or '')
    for t in re.split(r'[;="\'`\s<>()\[\]]+', s):
        if t and (_ag_yolu(t) if yalniz_ag else _uzak(t)):
            return True
    return False


def _icerik_turu_bayt(bas):
    if bas[:4] in (b'PK\x03\x04', b'PK\x05\x06', b'PK\x07\x08'):
        return 'zip'
    if bas[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        return 'ole'
    if bas[:64].lstrip(b'\xef\xbb\xbf \t\r\n').startswith(b'{\\rt'):
        return 'rtf'
    return 'diger'


def _icerik_turu(yol):
    with open(yol, 'rb') as f:
        return _icerik_turu_bayt(f.read(4096))


# ---- XML yardımcıları. Düzenli ifadeler geri izlemesizdir (A, 19.12.2026 incelemesi): öznitelik adı ve
# değeri '<' içeremez, kapanış etiketi aranmaz; açılış/kapanış etiketleri tek geçişte bulunup yığınla
# eşlenir. Böylece binlerce kapanmamış etiket de doğrusal sürede işlenir.
_ATR = r'(?:\s+[^\s=/<>"\']+\s*=\s*(?:"[^"<]*"|\'[^\'<]*\'))*'
_ATR_BUL = re.compile(r'([^\s=/<>"\']+)\s*=\s*("([^"<]*)"|\'([^\'<]*)\')')
_XML_BILDIRIM = re.compile(r'^\s*<\?xml[^>]*\?>')
_EXPAT_KORUMALI = tuple(int(x) for x in re.findall(r'\d+', __import__('pyexpat').EXPAT_VERSION)[:3]) >= (2, 4, 1)


def _atrler(metin):
    """Etiketin öznitelikleri: {yerel ad (küçük harf): (değer, değer metnindeki başlangıç, bitiş)}."""
    sonuc = {}
    for m in _ATR_BUL.finditer(metin):
        g = 3 if m.group(3) is not None else 4
        sonuc[m.group(1).split(':')[-1].lower()] = (html.unescape(m.group(g)), m.start(g), m.end(g))
    return sonuc


def _xml_coz(ham):
    """Parça baytlarını metne çevirir; (metin, geri_kodla) döner. OPC UTF-8 ya da UTF-16 izin verir."""
    for bom, kod in ((b'\xef\xbb\xbf', 'utf-8'), (b'\xff\xfe', 'utf-16-le'), (b'\xfe\xff', 'utf-16-be')):
        if ham.startswith(bom):
            return ham[len(bom):].decode(kod), lambda s, b=bom, k=kod: b + s.encode(k)
    for bas, kod in ((b'<\x00', 'utf-16-le'), (b'\x00<', 'utf-16-be')):
        if ham.startswith(bas):
            return ham.decode(kod), lambda s, k=kod: s.encode(k)
    try:
        return ham.decode('utf-8'), lambda s: s.encode('utf-8')
    except UnicodeDecodeError:
        raise _Temizlenemez('XML parçası çözülemedi')


def _et_oku(metin):
    """ElementTree ile okur; okunamayan parçada None. DOCTYPE tek başına sorun değildir (OOo 2/3'ün
    manifest.xml'i taşır, ElementTree dış DTD'yi çekmez). İç varlık tanımı (<!ENTITY) değer ya da öğe
    gizleyebilir: eski expat'te (2.4.1 öncesi) varlık bombası riski olduğundan okunmaz -> _Temizlenemez."""
    varlik = '<!ENTITY' in metin
    if varlik and not _EXPAT_KORUMALI:
        raise _Temizlenemez('XML parçasında varlık tanımı var')
    try:
        return ET.fromstring(_XML_BILDIRIM.sub('', metin, count=1))
    except ET.ParseError:
        if varlik:
            raise _Temizlenemez('varlık tanımlı XML parçası okunamadı')
        return None                                   # bozuk parça: Word de okuyamaz, dokunulmaz


def _yerel(ad):
    return ad.rsplit('}', 1)[-1].split(':')[-1]


# ---- OOXML (.docx/.docm/.dotx/.dotm; Word'ün .doc adıyla açtığı zip de)
def _iliski_karari(tur, kip, hedef, makro_sil=False):
    """'sil' | 'notr' | None."""
    tur = tur.strip().lower()
    if hedef == NOTR_HEDEF:
        return None
    if makro_sil and (tur.endswith('/vbaproject') or tur.endswith('/attachedtoolbars')):
        return 'sil'                                  # şablon belgeye çevrilirken makro bölümü bırakılır
    if tur.endswith('/attachedtemplate'):
        if _yol_temiz(hedef).startswith('udf-cevirici-'):
            return 'sil'                              # bizim nötrlediğimiz şablon adı (.doc yolu)
        return 'sil' if _uzak(hedef) else None        # yerel şablon (C:\…) ağa çıkmaz, kalır
    if tur.endswith('/hyperlink'):
        return 'notr' if _ag_yolu(hedef) else None
    return 'notr' if _uzak(hedef) else None


def _rels_temizle(metin, makro_sil=False):
    """İlişki dosyasını ElementTree ile okur; değişiklik gerekirse dosyayı baştan yazar (varlıkla ya da
    tek tırnakla gizlenmiş değerler de böylece çözülmüş olur).
    Döner: (yeni metin ya da None, silinen şablon kimlikleri, notlar, [(tür, hedef)] iç ilişkiler)."""
    kok = _et_oku(metin)
    if kok is None:
        return None, set(), [], []
    silinen, notlar, ic, degisti = set(), [], [], False
    yeni = []
    for e in list(kok):
        if _yerel(e.tag) != 'Relationship':
            continue
        a = {_yerel(k).lower(): v for k, v in e.attrib.items()}
        tur, kip, hedef = a.get('type', ''), a.get('targetmode', ''), a.get('target', '')
        if kip.strip().lower() != 'external':
            ic.append((tur.strip().lower(), hedef))
        karar = _iliski_karari(tur, kip, hedef, makro_sil)
        oz = [(k, v) for k, v in e.attrib.items() if not k.startswith('{')]
        if karar == 'sil':
            degisti = True
            if tur.strip().lower().endswith('/attachedtemplate'):
                silinen.add(a.get('id', ''))
                notlar.append(f'{NOT_SABLON}: {hedef}')
            continue
        if karar == 'notr':
            degisti = True
            oz = [(k, NOTR_HEDEF if k.lower() == 'target' else v) for k, v in oz]
            notlar.append(f'{NOT_BIRLESTIRME if "mailmerge" in tur.lower() else NOT_BAGLANTI}: {hedef}')
        yeni.append(oz)
    if not degisti:
        return None, silinen, notlar, ic
    ns = kok.tag[1:].split('}')[0] if kok.tag.startswith('{') else \
        'http://schemas.openxmlformats.org/package/2006/relationships'
    q = lambda v: html.escape(v, quote=True)
    parca = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', f'<Relationships xmlns="{q(ns)}">']
    for oz in yeni:
        parca.append('<Relationship' + ''.join(f' {k}="{q(v)}"' for k, v in oz) + '/>')
    parca.append('</Relationships>')
    return ''.join(parca), silinen, notlar, ic


def _etiket_araliklari(metin, desen):
    """desen: grup 1 = '/' (kapanış), 2 = ad, 3 = öznitelikler, 4 = '/' (boş öğe). Tek geçişte açılış ve
    kapanışları yığınla eşler; [(baş, son, ad, öznitelik metni)] döner (yalnız en dıştakiler).
    Kapanmamış açılış etiketi kaldırılmaz (sonrasında ElementTree denetimi yakalar)."""
    araliklar, yigin = [], []
    for m in desen.finditer(metin):
        kapanis, ad, atr, bos = m.group(1), m.group(2), m.group(3), m.group(4)
        if kapanis:
            if yigin and yigin[-1][0] == ad:
                _, bas, a = yigin.pop()
                if not yigin:
                    araliklar.append((bas, m.end(), ad, a))
        elif bos:
            if not yigin:
                araliklar.append((m.start(), m.end(), ad, atr))
        else:
            yigin.append((ad, m.start(), atr))
    return araliklar


def _araliklari_sil(metin, araliklar):
    parca, i = [], 0
    for bas, son in sorted(araliklar):
        if bas >= i:
            parca.append(metin[i:bas])
            i = son
    parca.append(metin[i:])
    return ''.join(parca)


_AYAR_ETIKET = re.compile(r'<(/?)(?:[\w.\-]+:)?(attachedTemplate|updateFields|mailMerge)(?=[\s/>])(' + _ATR +
                          r')\s*(/?)>')


def _ayar_temizle(metin, silinen):
    """settings.xml: kaldırılan uzak şablonun w:attachedTemplate öğesi, açılışta alanları güncelleten
    w:updateFields (güncelleme INCLUDEPICTURE/INCLUDETEXT alanlarını ağa çıkarır) ve adres mektup ayarı
    w:mailMerge (veri kaynağı bağlantısı; bize yalnız belgenin içeriği gerekir) kaldırılır."""
    sil, notlar = [], []
    for bas, son, ad, atr in _etiket_araliklari(metin, _AYAR_ETIKET):
        if ad == 'attachedTemplate' and _atrler(atr).get('id', ('',))[0] not in silinen:
            continue
        sil.append((bas, son))
        if ad == 'mailMerge':
            notlar.append(NOT_BIRLESTIRME)
    yeni = _araliklari_sil(metin, sil) if sil else metin
    kok = _et_oku(yeni)
    if kok is not None:
        for e in kok.iter():
            ad = _yerel(e.tag)
            if ad in ('updateFields', 'mailMerge') or (ad == 'attachedTemplate' and any(
                    v in silinen for k, v in e.attrib.items() if _yerel(k) == 'id')):
                raise _Temizlenemez('settings.xml temizlenemedi')
    return yeni, notlar


def _parca_yolu(rels_adi, hedef):
    """'word/_rels/document.xml.rels' + 'settings.xml' -> 'word/settings.xml'."""
    klasor = posixpath.dirname(posixpath.dirname(rels_adi))
    if hedef.startswith('/'):
        return posixpath.normpath(hedef.lstrip('/')).lower()
    return posixpath.normpath(posixpath.join(klasor, hedef)).lower()


_TUR_SABLON = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml'
_TUR_MAKRO_SABLON = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml'
_TUR_BELGE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
_MAKRO_TUR = re.compile(r'<(?:Override|Default)\b[^<>]*(?:vbaProject|vbaData|ms-word\.attachedToolbars)[^<>]*/>', re.I)
_MAKRO_PARCA = re.compile(r'(?:^|/)(?:_rels/)?(?:vbaproject|vbadata|attachedtoolbars)[^/]*$')


# ---- ODF (.odt): dışarıdan çekilen kaynağın xlink:href'i boşaltılır. text:a/draw:a köprüleri listede yok.
_ODF_OGELER = ('template', 'image', 'object', 'object-ole', 'plugin', 'applet', 'section-source',
               'floating-frame', 'fill-image', 'background-image', 'list-level-style-image', 'font-face-uri',
               'event-listener', 'table-source', 'cell-range-source')
_ODF_ETIKET = re.compile(r'<(?:[\w.\-]+:)?(' + '|'.join(re.escape(o) for o in _ODF_OGELER) + r')(?=[\s/>])(' +
                         _ATR + r')\s*/?>')


def _odf_temizle(metin):
    notlar, sil = [], []
    for m in _ODF_ETIKET.finditer(metin):
        a = _atrler(m.group(2))
        if 'href' in a and _uzak(a['href'][0]):
            _, b, s = a['href']
            sil.append((m.start(2) + b, m.start(2) + s))   # boş href: program hiçbir yere gitmez
            notlar.append(f'{NOT_SABLON if m.group(1) == "template" else NOT_BAGLANTI}: {a["href"][0]}')
    yeni = _araliklari_sil(metin, sil) if sil else metin
    kok = _et_oku(yeni)
    if kok is not None:
        for e in kok.iter():
            if _yerel(e.tag) in _ODF_OGELER:
                for k, v in e.attrib.items():
                    if _yerel(k).lower() == 'href' and _uzak(v):
                        raise _Temizlenemez('ODF bağlantısı temizlenemedi')
    return yeni, notlar


def _zip_oku(z, info):
    if info.file_size > _AZAMI_PARCA:
        raise _Temizlenemez('XML parçası çok büyük')
    return z.read(info)


def _zip_temizle(yol):
    """OOXML ve ODF paketini temizler; değişiklik varsa zip'i yeniden yazar (diğer girdilerin içeriği
    ve sıkıştırma yöntemi aynı kalır, ODF'nin ilk ve sıkıştırılmamış 'mimetype' girdisi dahil).
    Word şablonu (.dotx/.dotm) belgeye çevrilir: içerik türü belge yapılır, .dotm'nin makro bölümü
    bırakılır. Mac'te Word şablonu adsız yeni belge olarak açıyor, betik onu bulamıyordu (L, 19.12.2026).
    Döner: (notlar, yeni uzantı ya da None)."""
    notlar, yeni_uz = [], None
    with zipfile.ZipFile(yol) as z:
        bilgiler = z.infolist()
        adlar = [i.filename.replace('\\', '/') for i in bilgiler]
        kucuk = [a.lower() for a in adlar]
        odf = ('mimetype' in kucuk and z.read(bilgiler[kucuk.index('mimetype')])[:35]
               .startswith(b'application/vnd.oasis.opendocument')) or \
            ('meta-inf/manifest.xml' in kucuk and '[content_types].xml' not in kucuk)
        if odf and (('meta-inf/manifest.xml' in kucuk and
                     b'encryption-data' in _zip_oku(z, bilgiler[kucuk.index('meta-inf/manifest.xml')])) or
                    ('content.xml' in kucuk and not z.open(bilgiler[kucuk.index('content.xml')]).read(64).lstrip(b'\xef\xbb\xbf \t\r\n').startswith(b'<'))):
            raise _Parolali()                         # şifreli içerik XML değildir
        yeni = {}                                     # girdi sırası -> yeni bayt
        makro_sil = False
        if '[content_types].xml' in kucuk:
            i = kucuk.index('[content_types].xml')
            metin, kodla = _xml_coz(_zip_oku(z, bilgiler[i]))
            if _TUR_SABLON in metin or _TUR_MAKRO_SABLON in metin:
                makro_sil = _TUR_MAKRO_SABLON in metin
                metin = metin.replace(_TUR_SABLON, _TUR_BELGE).replace(_TUR_MAKRO_SABLON, _TUR_BELGE)
                if makro_sil:                         # .docx makro bölümü taşıyamaz: tür kayıtları da çıkar
                    metin = _MAKRO_TUR.sub('', metin)
                yeni[i] = kodla(metin)
                yeni_uz = '.docx'
        ayar_parcalari, silinen_hepsi, parcalar = set(), set(), {}
        for i, info in enumerate(bilgiler):
            if not kucuk[i].endswith('.rels'):
                continue
            try:
                metin, kodla = _xml_coz(_zip_oku(z, info))
            except _Temizlenemez:
                continue                              # metne çevrilemeyen parça: Word de okuyamaz
            temiz, silinen, n, ic = _rels_temizle(metin, makro_sil)
            for tur, h in ic:
                if tur.endswith('/settings'):
                    ayar_parcalari.add(_parca_yolu(adlar[i], h))
                elif tur.endswith('/afchunk'):
                    parcalar[_parca_yolu(adlar[i], h)] = 'parca'
            if silinen:                               # şablonu taşıyan parça (çoğu zaman word/settings.xml)
                ayar_parcalari.add(posixpath.join(posixpath.dirname(posixpath.dirname(adlar[i])),
                                                  posixpath.basename(adlar[i])[:-5]).lower())
                silinen_hepsi |= silinen
            if temiz is not None:
                yeni[i] = temiz.encode('utf-8')
                notlar += n
        for i, info in enumerate(bilgiler):
            if kucuk[i] in parcalar:                  # gömülü parça (altChunk): Word bunu da içe alır
                ham = _zip_oku(z, info)
                tur = _icerik_turu_bayt(ham[:4096])
                if tur == 'rtf':
                    temiz, n = _rtf_bayt_temizle(ham)
                    if n:
                        yeni[i] = temiz
                        notlar += n
                elif tur == 'diger' and _windows():
                    neden = _diger_riskli(ham)
                    if neden:
                        raise _Riskli(neden)
                continue
            if kucuk[i] in ayar_parcalari or (odf and kucuk[i].endswith('.xml')):
                try:
                    metin, kodla = _xml_coz(yeni.get(i) or _zip_oku(z, info))
                except _Temizlenemez:
                    continue
                temiz = metin
                if kucuk[i] in ayar_parcalari:
                    temiz, n = _ayar_temizle(temiz, silinen_hepsi)
                    notlar += n
                if odf and kucuk[i].endswith('.xml'):
                    temiz, n = _odf_temizle(temiz)
                    notlar += n
                if temiz != metin:
                    yeni[i] = kodla(temiz)
        atla = {i for i, a in enumerate(kucuk) if makro_sil and _MAKRO_PARCA.search(a)}
        if not yeni:
            return notlar, None
        gecici = yol + '.temiz'
        with zipfile.ZipFile(gecici, 'w') as zo:
            for i, info in enumerate(bilgiler):
                if i in atla:
                    continue
                zi = zipfile.ZipInfo(info.filename, max(info.date_time, (1980, 1, 1, 0, 0, 0)))
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                zi.create_system = info.create_system
                zi.comment = info.comment
                if i in yeni:
                    zo.writestr(zi, yeni[i])
                    continue
                zi.file_size = info.file_size
                with z.open(info) as k, zo.open(zi, 'w', force_zip64=info.file_size > 0x7fffffff) as h:
                    shutil.copyfileobj(k, h, 1024 * 1024)
    os.replace(gecici, yol)
    return notlar, yeni_uz


# ---- RTF: küçük bir tarayıcı grupları ve denetim sözcüklerini bulur. Kaçışlı ayraç (\{ \}), iç içe grup,
# \'hh, \uN ve \binN (ham bayt; içindeki ayraçlar sayılmaz) gözetilir. Kapanmamış grup dosya sonunda biter.
# Bellek (I, 19.12.2026): yalnız iş göreceğimiz gruplar ve sözcükler kaydedilir; açık gruplar yığınında
# grup başına tek bir tamsayı durur. Yalnız en üstteki grubun "ilk sözcüğü" belirsiz olabilir: alt grup
# ya da metin geldiği anda üstteki grubun türü belli olur.
_RTF_OZEL = re.compile(rb'[{}\\]')
_RTF_SOZ = re.compile(rb'\\([a-zA-Z]{1,32})(-?\d{1,10})? ?')
_RTF_METIN = re.compile(rb'[^\r\n]')
_RTF_ILGI = {'template', 'fldinst', 'sp', 'sn', 'sv', 'mailmerge'}
_RTF_ALANLAR = {'INCLUDEPICTURE', 'INCLUDETEXT', 'INCLUDE', 'IMPORT', 'LINK', 'DATABASE', 'RD'}
_RTF_DDE = {'DDE', 'DDEAUTO'}
_RTF_RESIM_OZ = {'pibname', 'fillblipname', 'linefillblipname'}   # bağlı resmin dosya yolu
_RTF_KOPRU_OZ = {'pihlclick', 'pihlshape'}                         # şekil köprüsü: açılışta çekilmez


def _rtf_tara(v):
    """Döner: (gruplar, sözcükler). grup = [baş, son, tür, üst kaydın sırası (-1: kayıtlı üst yok)];
    sözcük = (baş, ad bitişi, ayraçla bitiş, ad) yalnız objautlink/objupdate için."""
    n, i = len(v), 0
    gruplar, sozler = [], []
    yigin = []                                     # açık gruplar: kayıt sırası ya da -1
    belirsiz, ust_bas = False, 0                  # en üstteki grubun ilk sözcüğü henüz gelmedi mi
    while i < n:
        m = _RTF_OZEL.search(v, i)
        j = m.start() if m else n
        if belirsiz and _RTF_METIN.search(v, i, j):
            belirsiz = False
        if not m:
            break
        i = j
        c = v[i]
        if c == 0x7b:                                                  # {
            yigin.append(-1)
            belirsiz, ust_bas = True, i
            i += 1
        elif c == 0x7d:                                                # }
            if yigin:
                r = yigin.pop()
                if r >= 0:
                    gruplar[r][1] = i + 1
            belirsiz = False
            i += 1
        else:                                                          # \
            s = _RTF_SOZ.match(v, i)
            if s:
                ad = s.group(1).decode('ascii')
                if belirsiz:
                    belirsiz = False
                    if ad in _RTF_ILGI:
                        yigin[-1] = len(gruplar)
                        gruplar.append([ust_bas, n, ad, yigin[-2] if len(yigin) > 1 else -1])
                if ad in ('objautlink', 'objupdate'):
                    sozler.append((i, i + 1 + len(s.group(1)), s.end(), ad))
                i = s.end()
                if ad == 'bin' and s.group(2):
                    i += max(0, int(s.group(2)))
                continue
            sembol = v[i + 1:i + 2]
            if belirsiz and sembol not in (b'*', b'\r', b'\n'):
                belirsiz = False
            i += 4 if sembol == b"'" else 2
    return gruplar, sozler


def _rtf_metin(v, bas, son):
    """Grubun düz metni; \\* ile başlayan alt hedefler (veri alanı, yer imi…) atlanır; Word de onları
    alan kodu saymaz."""
    parcalar, i, atla = [], bas + 1, 0
    uc = [1]
    derinlik = 0
    while i < son:
        c = v[i]
        if c == 0x7b:
            derinlik += 1
            uc.append(uc[-1])
            if not atla and re.match(rb'\{[\r\n]*\\\*', v[i:i + 8]):
                atla = derinlik
            i += 1
        elif c == 0x7d:
            if atla == derinlik:
                atla = 0
            derinlik -= 1
            if len(uc) > 1:
                uc.pop()
            i += 1
        elif c == 0x5c:
            s = _RTF_SOZ.match(v, i)
            if s:
                ad, prm = s.group(1), s.group(2)
                i = s.end()
                if ad == b'bin' and prm:
                    i += max(0, int(prm))
                elif ad == b'uc' and prm:
                    uc[-1] = max(0, int(prm))
                elif ad == b'u' and prm:
                    if not atla:
                        parcalar.append(chr(int(prm) % 65536))
                    for _ in range(uc[-1]):                            # yedek karakter(ler)i atla
                        if i >= son or v[i] in (0x7b, 0x7d):
                            break
                        if v[i:i + 2] == b"\\'":
                            i += 4
                        elif v[i] == 0x5c:
                            t = _RTF_SOZ.match(v, i)
                            i = t.end() if t else i + 2
                        else:
                            i += 1
                elif ad in (b'tab', b'par', b'line', b'cell') and not atla:
                    parcalar.append(' ')
                continue
            sembol = v[i + 1:i + 2]
            if sembol == b"'":
                if not atla:
                    try:
                        parcalar.append(chr(int(v[i + 2:i + 4], 16)))
                    except ValueError:
                        pass
                i += 4
                continue
            if sembol in (b'\\', b'{', b'}') and not atla:
                parcalar.append(sembol.decode())
            i += 2
        else:
            j = i
            while j < son and v[j] not in (0x7b, 0x7d, 0x5c):
                j += 1
            if not atla:
                parcalar.append(v[i:j].replace(b'\r', b'').replace(b'\n', b'').decode('latin-1'))
            i = j
    return ''.join(parcalar)


def _alan_uzak(komut, yalniz_ag=False):
    """Alan kodunun bağımsız değişkenlerinden biri uzak mı? Alan kodunda \\\\ tek ters bölüdür."""
    govde = komut.split(None, 1)[1] if len(komut.split(None, 1)) > 1 else ''
    # Word alan kodunda yolu çoğu zaman çift ters bölüyle yazar; tekli yazılmışı da denenir
    for g in {govde, govde.replace('\\\\', '\\')}:
        for tirnakli, yalin in re.findall(r'"([^"]*)"|(\S+)', g):
            t = tirnakli or yalin
            if (_ag_yolu(t) if yalniz_ag else _uzak(t)) or _icinde_uzak(t, yalniz_ag):
                return True
    return False


def _rtf_duzeltmeler(v):
    gruplar, sozler = _rtf_tara(v)
    duz, notlar = [], []
    sp_ad, sp_deger = {}, {}
    for k, g in enumerate(gruplar):
        bas, son, tur, ust = g
        if tur == 'template':
            hedef = _rtf_metin(v, bas, son).strip()
            if _uzak(hedef):                       # yerel şablon (C:\…) ağa çıkmaz, kalır
                duz.append((bas, son, b''))
                notlar.append(f'{NOT_SABLON}: {hedef}')
        elif tur == 'mailmerge':
            duz.append((bas, son, b''))
            notlar.append(NOT_BIRLESTIRME)
        elif tur == 'fldinst':
            komut = _rtf_metin(v, bas, son).strip().lstrip('"')
            ad = komut.split()[0].upper() if komut.split() else ''
            if ad in _RTF_DDE:
                duz.append((bas, son, b'{\\*\\fldinst }'))
                notlar.append(f'{NOT_DDE}: {komut[:120]}')
            elif ad in _RTF_ALANLAR and _alan_uzak(komut):
                duz.append((bas, son, b'{\\*\\fldinst }'))             # alanın son sonucu (fldrslt) kalır
                notlar.append(f'{NOT_BAGLANTI}: {komut[:120]}')
        elif tur in ('sn', 'sv') and ust >= 0 and gruplar[ust][2] == 'sp':
            (sp_ad if tur == 'sn' else sp_deger)[ust] = _rtf_metin(v, bas, son).strip()
    for k, g in enumerate(gruplar):
        if g[2] != 'sp':
            continue
        ad, deger = sp_ad.get(k, '').lower(), sp_deger.get(k, '')
        if _uzak(deger) and ad not in _RTF_KOPRU_OZ and not ad.startswith('wz'):
            duz.append((g[0], g[1], b''))
            notlar.append(f'{NOT_BAGLANTI}: {deger}')
    for bas, ad_son, son, ad in sozler:
        if ad == 'objautlink':                     # otomatik güncellenen OLE bağlantısı -> elle güncellenen
            duz.append((bas, ad_son, b'\\objlink'))
        elif ad == 'objupdate':                    # açılışta güncellemeye zorlayan sözcük silinir
            duz.append((bas, son, b''))
    duz.sort(key=lambda d: (d[0], -d[1]))
    sec, sinir = [], -1
    for d in duz:
        if d[0] >= sinir:                          # büyük grubun içindeki düzeltme zaten onunla gider
            sec.append(d)
            sinir = d[1]
    return sec, notlar


def _rtf_uygula(v, duz):
    parca, i = [], 0
    for bas, son, yeni in duz:
        parca += [v[i:bas], yeni]
        i = son
    parca.append(v[i:])
    return b''.join(parca)


# Tarayıcı beklenmedik biçimde düşerse (bellek vb.) kullanılan ham denetim: yalnız gerçek denetim sözcüğü
# (önünde kaçışsız tek ters bölü) ve dosyada somut bir ağ izi birlikte varsa riskli sayılır.
_RTF_HAM_SOZ = re.compile(rb'(?:^|[^\\])(?:\\\\)*\\(?:template|mmconnectstr|mmdatasource|mmquery|fldinst\s*(?:\{[^}]{0,80})?'
                          rb'(?:INCLUDEPICTURE|INCLUDETEXT|IMPORT|INCLUDE|LINK|DATABASE))(?![a-zA-Z])', re.I)
_RTF_HAM_AG = re.compile(rb'\\\\\\\\[A-Za-z0-9]|\\\'5c\\\'5c|(?i:file:/{2,}[^/])|(?i:https?://)')


def _rtf_bayt_temizle(v):
    try:
        duz, notlar = _rtf_duzeltmeler(v)
        return (_rtf_uygula(v, duz) if duz else v), notlar
    except Exception as ex:                          # tarayıcı düştü (bellek vb.): ham denetime düş
        if _windows() and _RTF_HAM_SOZ.search(v) and _RTF_HAM_AG.search(v):
            raise _Temizlenemez(f'RTF taranamadı ({type(ex).__name__})')
        return v, []


def _rtf_temizle(yol):
    with open(yol, 'rb') as f:
        v = f.read()
    yeni, notlar = _rtf_bayt_temizle(v)
    if yeni is not v:
        with open(yol, 'wb') as f:
            f.write(yeni)
    return notlar


# ---- Word'ün .doc adıyla da açtığı HTML / MHT / Word 2003 XML / düz XML paket: temizlenmez, yalnız
# Windows'ta denetlenir. Riskli sayılan: yükleyen özniteliklerde (src, background, <link href>, url(…)…)
# ağ yolu; INCLUDEPICTURE/INCLUDETEXT/IMPORT hedefi ağ yolu; şablon ya da adres mektup bağlantısında
# uzak hedef (http/https dahil); düz XML paketteki dış ilişkinin ağ yolu. Düz metindeki \\sunucu,
# yerel file:///C: ve MIME üst bilgisi (MHT'nin Content-Location'ı) riskli değildir (B, 19.12.2026).
_DIGER_YUKLE = re.compile(r'(?i)(?:\b(?:src|background|data|poster|codebase|archive|lowsrc|dynsrc)\s*=\s*'
                          r'["\']?|url\(\s*["\']?|@import\s+["\']?)\s*([^"\'\s)>]+)')
_DIGER_LINK = re.compile(r'(?i)<(?:link|base)\b[^<>]*?\bhref\s*=\s*["\']?\s*([^"\'\s>]+)')
_DIGER_ALAN = re.compile(r'(?i)\b(INCLUDEPICTURE|INCLUDETEXT|INCLUDE|IMPORT|LINK|DATABASE)\b([^<\]\r\n]{0,400})')
_DIGER_SABLON = re.compile(r'(?i)attachedTemplate\b[^<>]*?\b(?:val|href)\s*=\s*["\']([^"\'<]*)')
_DIGER_BIRLESTIRME = re.compile(r'(?i)(?:\b(?:connectString|dataSource|mmconnectstr|query)\b[^<>]*?\bval\s*=\s*'
                                r'["\']([^"\'<]*)|<(?:[\w.\-]+:)?(?:ConnectString|DataSource|Query)\b[^<>]*>([^<]*))')
_DIGER_ILISKI = re.compile(r'<(?:[\w.\-]+:)?Relationship(?=[\s/>])(' + _ATR + r')\s*/?>')
_MIME_BASLIK = re.compile(r'(?im)^(?:content-[\w-]+|mime-version|x-[\w-]+|subject|from|date)\s*:.*$')


def _diger_riskli(ham):
    """Riskli hedef bulunursa kısa açıklama, yoksa None."""
    ham = ham[:64 * 1024 * 1024]
    if ham[:2] in (b'\xff\xfe', b'\xfe\xff'):
        metin = ham.decode('utf-16', 'replace')
    elif ham[1:2] == b'\x00' or ham[:1] == b'\x00':
        metin = ham.decode('utf-16-le' if ham[1:2] == b'\x00' else 'utf-16-be', 'replace')
    else:
        metin = ham.decode('utf-8', 'replace')
    metin = _MIME_BASLIK.sub('', metin)
    if 'quoted-printable' in metin.lower() or '=3D' in metin:
        metin = re.sub(r'=\r?\n', '', metin)
        metin = re.sub(r'=([0-9A-Fa-f]{2})', lambda m: chr(int(m.group(1), 16)), metin)
    metin = html.unescape(metin)
    for m in _DIGER_YUKLE.finditer(metin):
        if _ag_yolu(m.group(1)):
            return 'yüklenen öğe ağdaki bir dosyayı gösteriyor'
    for m in _DIGER_LINK.finditer(metin):
        if _ag_yolu(m.group(1)):
            return 'bağlı dosya ağda'
    for m in _DIGER_ALAN.finditer(metin):
        if _alan_uzak(m.group(1) + m.group(2), yalniz_ag=True):
            return 'alan ağdaki bir dosyayı içe alıyor'
    for m in _DIGER_SABLON.finditer(metin):
        if _uzak(m.group(1)):
            return 'şablon ağda ya da internette'
    for m in _DIGER_BIRLESTIRME.finditer(metin):
        if _icinde_uzak(m.group(1) or m.group(2) or ''):
            return 'adres mektup veri kaynağı ağda'
    for m in _DIGER_ILISKI.finditer(metin):
        a = _atrler(m.group(1))
        tur, kip, hedef = (a.get(k, ('',))[0].strip().lower() for k in ('type', 'targetmode', 'target'))
        hedef = a.get('target', ('',))[0]
        if (tur.endswith('/attachedtemplate') and _uzak(hedef)) or \
                (kip == 'external' and not tur.endswith('/hyperlink') and _ag_yolu(hedef)):
            return 'dış ilişki ağdaki bir dosyayı gösteriyor'
    return None


# ---- İkili Word belgesi (.doc/.dot): bileşik dosya (CFB) kendimiz okunur: başlık -> FAT -> dizin -> akış.
# Yamalar yalnız var olan baytların üzerine yazılır; FAT, dizin ve boyutlar değişmez.
# (L) Mac'te .dot: Word şablonu adsız yeni belge olarak açıyor, betik belgeyi bulamıyordu. Kopyada FIB'in
#     fDot bayrağı (WordDocument akışı, 0x0A'daki bayrakların 0. biti) silinir; Word onu .doc gibi açar.
# (19.12.2026, Windows sızıntı denemesi) Ekli şablonu \\sunucu olan .doc, Word'e SMB 445 ve WebDAV 80
#     bağlantısı açtırıyordu (46,6 sn bekleme). Şablon yolu tablo akışındaki SttbfAssoc'ta durur
#     (MS-DOC: FibRgFcLcb97.fcSttbfAssoc/lcbSttbfAssoc; tablo akışı FibBase.fWhichTblStm'e göre 0Table/1Table;
#     dizgiler genişletilmiş (UTF-16) Sttb). Kopyada yol, aynı uzunlukta yerel göreli bir adla değiştirilir:
#     uzunluk değişmediği için hiçbir sayı/konum kaymaz.
_CFB_IMZA = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
_CFB_SON = 0xFFFFFFFA


class _Cfb:
    """Salt okunur CFB görünümü + akış içi konumu dosya konumuna çeviren yama yardımcısı."""

    def __init__(self, f):
        self.f = f
        h = f.read(512)
        if len(h) < 512 or h[:8] != _CFB_IMZA:
            raise ValueError('CFB değil')
        kaydir = struct.unpack_from('<H', h, 0x1E)[0]
        if kaydir not in (9, 12):
            raise ValueError('sektör boyu tanınmadı')
        self.ss = ss = 1 << kaydir
        self.boyut = os.fstat(f.fileno()).st_size
        nfat = struct.unpack_from('<I', h, 0x2C)[0]
        difat = list(struct.unpack_from('<109I', h, 0x4C))
        s, sayac = struct.unpack_from('<I', h, 0x44)[0], 0
        while s < _CFB_SON and sayac < 100000:
            d = struct.unpack('<%dI' % (ss // 4), self.sektor(s))
            difat += d[:-1]
            s, sayac = d[-1], sayac + 1
        self.fat = []
        for s in [x for x in difat[:nfat] if x < _CFB_SON]:
            self.fat += struct.unpack('<%dI' % (ss // 4), self.sektor(s))
        self.kesme = struct.unpack_from('<I', h, 0x38)[0]
        self.minifat = []
        for s in self.zincir(struct.unpack_from('<I', h, 0x3C)[0]):
            self.minifat += struct.unpack('<%dI' % (ss // 4), self.sektor(s))
        self.girdiler = {}
        kok = None
        for s in self.zincir(struct.unpack_from('<I', h, 0x30)[0]):
            blok = self.sektor(s)
            for k in range(0, ss - 127, 128):
                e = blok[k:k + 128]
                uz = struct.unpack_from('<H', e, 0x40)[0]
                ad = e[:max(0, min(uz, 64) - 2)].decode('utf-16-le', 'replace')
                kayit = (e[0x42], struct.unpack_from('<I', e, 0x74)[0], struct.unpack_from('<I', e, 0x78)[0])
                if e[0x42] == 5 and kok is None:
                    kok = kayit
                elif e[0x42] == 2:
                    self.girdiler.setdefault(ad, kayit)
        self.kok_sektorler = self.zincir(kok[1]) if kok else []

    def sektor(self, s):
        if (s + 2) * self.ss > self.boyut + self.ss:
            raise ValueError('sektör dosya dışında')
        self.f.seek((s + 1) * self.ss)
        return self.f.read(self.ss)

    def zincir(self, s, tablo=None):
        tablo = self.fat if tablo is None else tablo
        sonuc, gorulen = [], set()
        while s < _CFB_SON and s not in gorulen:
            gorulen.add(s)
            sonuc.append(s)
            s = tablo[s] if s < len(tablo) else _CFB_SON
        return sonuc

    def birimler(self, ad):
        """Akışın birimlerinin dosya konumları ve birim boyu. Küçük akış (kesme sınırının altı, ör. 4096
        bayttan kısa tablo akışı) mini akıştadır: 64 baytlık birimler kök girdinin zincirinde durur."""
        if ad not in self.girdiler:
            return None
        _, bas, boy = self.girdiler[ad]
        if boy >= self.kesme:
            return [(s + 1) * self.ss for s in self.zincir(bas)], self.ss, boy
        konumlar = []
        for m in self.zincir(bas, self.minifat):
            o = m * 64
            if o // self.ss >= len(self.kok_sektorler):
                raise ValueError('mini sektör kök zincirinin dışında')
            konumlar.append((self.kok_sektorler[o // self.ss] + 1) * self.ss + o % self.ss)
        return konumlar, 64, boy

    def oku(self, ad, sinir=None):
        b = self.birimler(ad)
        if b is None:
            return None
        konumlar, birim, boy = b
        boy = min(boy, len(konumlar) * birim, sinir or boy)
        parca = []
        for k in konumlar[:(boy + birim - 1) // birim]:
            self.f.seek(k)
            parca.append(self.f.read(birim))
        return b''.join(parca)[:boy]

    def yaz(self, ad, ofs, veri):
        konumlar, birim, boy = self.birimler(ad)
        if ofs + len(veri) > min(boy, len(konumlar) * birim):
            raise ValueError('yama akışın dışında')
        for i, bayt in enumerate(veri):
            k = ofs + i
            self.f.seek(konumlar[k // birim] + k % birim)
            self.f.write(bytes([bayt]))


def _dot_bayragini_kaldir(yol):
    """True: bayrak silindi; None: şablon değil; False: dosya okunamadı."""
    try:
        with open(yol, 'r+b') as f:
            c = _Cfb(f)
            fib = c.oku('WordDocument', 64)
            if not fib or len(fib) < 12 or fib[:2] != b'\xec\xa5':
                return False
            bayrak = struct.unpack_from('<H', fib, 0x0A)[0]
            if not bayrak & 1:
                return None
            c.yaz('WordDocument', 0x0A, struct.pack('<H', bayrak & ~1))
            return True
    except (OSError, ValueError, struct.error, IndexError, TypeError):
        return False


# SttbfAssoc dizinleri (MS-DOC 2.9.299): 1 ekli şablon, 8 adres mektup veri kaynağı, 9 adres mektup başlık
# belgesi. 2-7 başlık/konu/yazar gibi metinlerdir, 10-15 adres mektup ölçütleri; Word bunları açılışta
# yüklemez. Yerel yollar (C:\…) bırakılır.
_ASSOC_SABLON, _ASSOC_VERI, _ASSOC_BASLIK = 1, 8, 9
_FC_STTBFASSOC = 32                                # FibRgFcLcb97 içindeki (fc, lcb) çiftinin sırası


def _notr_ad(n):
    return ('udf-cevirici-kaldirildi' + '_' * n)[:n]


def _doc_iliskili_temizle(yol):
    """Kopyadaki .doc'un ağdaki şablon / adres mektup yolunu aynı uzunlukta yerel bir adla değiştirir.
    Döner: notlar. Okunamayan dosyada [] (olduğu gibi geçer); SttbfAssoc bozuk ama ham UTF-16 taramasında
    \\sunucu\\ görünüyorsa _Temizlenemez (Windows'ta reddedilir)."""
    try:
        with open(yol, 'r+b') as f:
            c = _Cfb(f)
            fib = c.oku('WordDocument', 4096)
            if not fib or len(fib) < 64 or fib[:2] != b'\xec\xa5':
                return []
            bayrak = struct.unpack_from('<H', fib, 0x0A)[0]
            if bayrak & 0x0100:                    # fEncrypted: tablo akışı şifreli, parola zaten istenecek
                return []
            tablo_ad = '1Table' if bayrak & 0x0200 else '0Table'
            csw = struct.unpack_from('<H', fib, 32)[0]
            o = 34 + csw * 2
            cslw = struct.unpack_from('<H', fib, o)[0]
            o += 2 + cslw * 4
            cb = struct.unpack_from('<H', fib, o)[0]
            if cb <= _FC_STTBFASSOC:
                return []
            fc, lcb = struct.unpack_from('<II', fib, o + 2 + _FC_STTBFASSOC * 8)
            if lcb == 0:
                return []
            tablo = c.oku(tablo_ad)
            if tablo is None or fc + lcb > len(tablo):
                return []
            sttb = tablo[fc:fc + lcb]
            try:
                girdiler = _sttb_genis(sttb)
            except (ValueError, struct.error):
                if re.search(r'\\\\[^\\\s\x00]+\\', sttb.decode('utf-16-le', 'replace')):
                    raise _Temizlenemez('SttbfAssoc okunamadı')
                return []
            notlar = []
            for sira, (ofs, metin) in enumerate(girdiler):
                if sira == _ASSOC_SABLON and _uzak(metin):
                    notlar.append(f'{NOT_SABLON}: {metin}')
                elif sira in (_ASSOC_VERI, _ASSOC_BASLIK) and (_ag_yolu(metin) or _icinde_uzak(metin, True)):
                    notlar.append(NOT_BIRLESTIRME)
                else:
                    continue
                c.yaz(tablo_ad, fc + ofs, _notr_ad(len(metin)).encode('utf-16-le'))
            return notlar
    except (OSError, ValueError, struct.error, IndexError, TypeError):
        return []


def _sttb_genis(sttb):
    """Genişletilmiş Sttb: fExtend=0xFFFF, cData, cbExtra, sonra her dizgi için cchData (2 bayt) +
    UTF-16 karakterler (+ cbExtra). Döner: [(karakterlerin Sttb içindeki konumu, metin)]."""
    if len(sttb) < 6 or sttb[:2] != b'\xff\xff':
        raise ValueError('genişletilmiş Sttb değil')
    sayi, ek = struct.unpack_from('<HH', sttb, 2)
    i, sonuc = 6, []
    for _ in range(sayi):
        cch = struct.unpack_from('<H', sttb, i)[0]
        if i + 2 + cch * 2 + ek > len(sttb):
            raise ValueError('Sttb taşıyor')
        sonuc.append((i + 2, sttb[i + 2:i + 2 + cch * 2].decode('utf-16-le', 'replace')))
        i += 2 + cch * 2 + ek
    return sonuc


def _kopyala_temizle(kaynak, klasor):
    """Kaynağın kopyasını klasöre koyar ve temizler; kopyanın yolunu döndürür (uzantısı değişebilir:
    şablon belgeye çevrilince). Kullanıcının dosyasına hiçbir zaman dokunulmaz.
    Karar (19.12.2026): bozuk zip "okunamıyor" diye bildirilir (Word de onarım penceresi açacaktı;
    DisplayAlerts=0 ile açamıyordu). Temizleyici bir parçayı işleyemezse kopya, temizlenemeyen kısmıyla
    birlikte açılır; yalnız Windows'ta ve somut ağ hedefi varken belge açılmaz."""
    global son_temizlik
    son_temizlik = []
    uz = os.path.splitext(kaynak)[1].lower()
    kok = os.path.join(klasor, 'udf-cevirici-' + uuid.uuid4().hex[:8])
    kopya = kok + uz
    if os.path.isdir(kaynak):                                  # eski .pages klasör olabilir
        shutil.copytree(kaynak, kopya)
        return kopya
    shutil.copyfile(kaynak, kopya)
    if _windows():
        # İnternetten gelen dosyanın işareti (Zone.Identifier) kopyaya da taşınır: Office'in bu işarete
        # bağlı korumaları (internetten gelen makroyu engelleme) eskisi gibi çalışsın.
        try:
            with open(kaynak + ':Zone.Identifier', 'rb') as f:
                isaret = f.read()
            with open(kopya + ':Zone.Identifier', 'wb') as f:
                f.write(isaret)
        except OSError:
            pass
    if uz == '.pages':
        return kopya                                           # Pages belgesi Word'e gitmez
    tur = _icerik_turu(kopya)
    notlar, yeni_uz = [], None
    try:
        if tur == 'zip':
            notlar, yeni_uz = _zip_temizle(kopya)
        elif tur == 'rtf':
            notlar = _rtf_temizle(kopya)
        elif tur == 'diger' and _windows():
            with open(kopya, 'rb') as f:
                neden = _diger_riskli(f.read())
            if neden:
                raise _Riskli(neden)
        elif tur == 'ole':
            notlar = _doc_iliskili_temizle(kopya)              # ağdaki şablon / adres mektup yolu (her iki OS)
            sonuc = _dot_bayragini_kaldir(kopya) if sys.platform == 'darwin' else None
            if sonuc:
                yeni_uz = '.doc'
            elif sonuc is False and uz == '.dot':
                raise OfisHatasi('Word şablonu (.dot) bu Mac\'te doğrudan çevrilemedi. Word\'de açıp "Farklı '
                                 'Kaydet → Word Belgesi (.docx)" ile kaydedin ve .docx dosyasını çevirin.')
    except _Parolali:
        raise OfisHatasi('belge parolayla korunuyor; LibreOffice ya da Word\'de açıp parolasını kaldırın')
    except _Riskli:
        raise OfisHatasi('Belge, ağdaki ya da internetteki bir dosyaya bağlantı içeriyor ve bu bağlantı '
                         'kaldırılamıyor. Güvenlik için belge açılmadı. Kaynağına güveniyorsanız Word\'de açıp '
                         '"Farklı Kaydet → Word Belgesi (.docx)" ile kaydedin ve .docx dosyasını çevirin.')
    except _Temizlenemez:
        if _windows():
            raise OfisHatasi('Belgedeki dış bağlantılar (ör. ağdaki bir şablon) güvenle kaldırılamadı. Güvenlik '
                             'için belge açılmadı. Kaynağına güveniyorsanız Word\'de açıp "Farklı Kaydet → Word '
                             'Belgesi (.docx)" ile kaydedin ve .docx dosyasını çevirin.')
        notlar = []                                            # Mac: kopya olduğu gibi açılır
    except (zipfile.BadZipFile, zipfile.LargeZipFile, zlib.error, struct.error, EOFError, RuntimeError,
            NotImplementedError, UnicodeDecodeError):
        if tur != 'zip':
            raise
        raise OfisHatasi('belge bozuk ya da okunamıyor. Word\'de açılabiliyorsa '
                         '"Farklı Kaydet → Word Belgesi (.docx)" ile kaydedip .docx dosyasını çevirin.')
    if yeni_uz and yeni_uz != uz:
        os.replace(kopya, kok + yeni_uz)
        kopya = kok + yeni_uz
    son_temizlik = list(dict.fromkeys(notlar))
    return kopya


# ---------------------------------------------------------------- Windows
# Quit([ref]0): PowerShell 5.1'de Quit(0) "Use [ref]" hatası veriyor, görünmez Word açık kalıyordu ve bu
# hata asıl hatayı ("Parola yanlış") örtüyordu (18.10.2026 Windows denemesi). Kapatma hatası artık yutulur.
# Betiğin içine çift tırnak konmaz: -Command argümanı olarak geçerken kaçış sorunu çıkarabilir.
# 19.12.2026: Word artık kullanıcının dosyasını değil, geçici klasördeki temizlenmiş KOPYAYI açar
# (_kopyala_temizle). Açılışta ağa çıkmayı azaltmak için ek önlemler:
#   - Options.UpdateLinksAtOpen ("Açılışta otomatik bağlantıları güncelleştir") bu oturumda kapatılır.
#     Ayar kullanıcının Word'ünde kalıcıdır; bu yüzden eski değer saklanır ve finally'de geri yazılır.
#     Önceden bu yüzden dokunulmamıştı; kalan risk: PowerShell zaman aşımında öldürülürse geri yazılamaz.
#   - Documents.Open: Visible=$false, OpenAndRepair=$false (bozuk belgeyi onarmaya kalkmasın),
#     NoEncodingDialog=$true, şablon parolası için de sahte parola (şablon parolası penceresinde asılmasın).
#     Uzun çağrı bağımsız değişken bağlama hatası verirse (yalnız o zaman) eski beş bağımsız değişkenli
#     çağrıya düşülür ve stderr'e UDF_ACMA_YEDEK yazılır (Windows denemesi bunu arar).
#   - Kalan risk: .doc (ikili) belgenin uzak şablonu temizlenemiyor; Word onu açılışta yine çekebilir.
_PS_WORD = r"""
$ErrorActionPreference = 'Stop'
# Hata metni UTF-8 gelsin: yoksa OEM kod sayfasiyla (cp857) yaziliyor, Python bozuk okuyordu (19.12.2026)
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
$w = $null
$eskiBag = $null
try {
    $w = New-Object -ComObject Word.Application
    $w.Visible = $false
    $w.DisplayAlerts = 0
    # Makro calismasin: COM ile acilan belgede Word'un varsayilani makrolari ETKIN saymaktir
    # (msoAutomationSecurityLow). 3 = msoAutomationSecurityForceDisable; ozellik yoksa yok sayilir.
    try { $w.AutomationSecurity = 3 } catch { }
    # Acilista otomatik baglantilari guncelleme; eski deger finally icinde geri yazilir
    try { if ($w.Options.UpdateLinksAtOpen) { $w.Options.UpdateLinksAtOpen = $false; $eskiBag = $true } } catch { }
    # Parolali belgede Word gorunmez bir parola penceresinde asili kalmasin: yanlis parola verilir, hemen hata doner
    $m = [Type]::Missing
    $p = '__udf_parola_yok__'
    try {
        # PowerShell yontem cagrisinda ortadaki [Type]::Missing Word'e iletilmiyor (0x800A239E); bu yuzden Revert,
        # WritePassword*, Format ve DocumentDirection acik degerle verilir, yalniz Encoding Missing kalir
        # (19.12.2026 Windows denemesi): Revert=false, Format=0 wdOpenFormatAuto, DocumentDirection=0 soldan saga
        $d = $w.Documents.Open($env:UDF_KAYNAK, $false, $true, $false, $p, $p, $false, '', '', 0, $m, $false, $false, 0, $true)
    } catch {
        # Yalniz bagimsiz degisken baglama hatasinda eski cagriya dus (bozuk belge iki kez acilmasin):
        # MethodException (asiri yukleme bulunamadi), DISP_E_BADPARAMCOUNT, DISP_E_TYPEMISMATCH, 0x800A239E (aralik disi)
        $e = $_.Exception
        $hr = $e.HResult
        if ($e.InnerException) { $hr = $e.InnerException.HResult }
        $bag = ($e.GetType().FullName -eq 'System.Management.Automation.MethodException') -or ($hr -eq -2147352562) -or ($hr -eq -2147352571) -or ($hr -eq -2146819170)
        if (-not $bag) { throw }
        [Console]::Error.WriteLine('UDF_ACMA_YEDEK')
        $d = $w.Documents.Open($env:UDF_KAYNAK, $false, $true, $false, $p)
    }
    $d.SaveAs2($env:UDF_HEDEF, 16)
    $d.Close(0)
} finally {
    if ($w) {
        if ($eskiBag) { try { $w.Options.UpdateLinksAtOpen = $true } catch { } }
        try { $w.Quit([ref]0) } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) } catch { }
    }
}
"""


def _powershell():
    """Windows PowerShell'in TAM yolu. Yalın 'powershell' adıyla çağrılınca Windows önce programın durduğu
    klasöre (çoğu zaman İndirilenler) ve geçerli klasöre bakar; oraya konmuş sahte bir powershell.exe çalışırdı."""
    p = os.path.join(os.environ.get('SystemRoot') or r'C:\Windows', 'System32', 'WindowsPowerShell', 'v1.0',
                     'powershell.exe')
    return p if os.path.exists(p) else 'powershell'


def _windows_word(kaynak, d):
    hedef = os.path.join(d, 'belge.docx')
    env = dict(os.environ, UDF_KAYNAK=kaynak, UDF_HEDEF=hedef)    # Türkçe adlar tırnak/kodlama sorunu çıkarmasın
    kod, msg = _calistir([_powershell(), '-NoProfile', '-NonInteractive', '-Command', _PS_WORD], env, 'utf-8')
    msg = '\n'.join(l for l in msg.splitlines() if l.strip() != 'UDF_ACMA_YEDEK').strip()
    if os.path.exists(hedef) and os.path.getsize(hedef) > 0:
        with open(hedef, 'rb') as f:
            return f.read(), None
    if 'ComObject' in msg or '80040154' in msg or 'Word.Application' in msg:
        return None, 'Microsoft Word kurulu değil'
    if 'parola' in msg.lower() or 'password' in msg.lower():
        return None, 'belge parolayla korunuyor; Word\'de açıp parolasını kaldırın'
    return None, (msg.splitlines() or [''])[0].strip() or f'çıkış kodu {kod}'      # PowerShell'in ilk satırı yeter


def _libre(kaynak, d):
    lo = _libreoffice()
    if not lo:
        return None, 'LibreOffice kurulu değil'
    kod, msg = _calistir([lo, '--headless', '--convert-to', 'docx', '--outdir', d, kaynak])
    hedef = os.path.join(d, os.path.splitext(os.path.basename(kaynak))[0] + '.docx')
    if os.path.exists(hedef):
        with open(hedef, 'rb') as f:
            return f.read(), None
    return None, msg or f'çıkış kodu {kod}'


def docx_yap(kaynak, hedef, docx_izin=False):
    """kaynak (.doc/.rtf/.odt/.pages) -> hedef .docx. Döner: kullanılan programın adı.
    docx_izin: .docx de kabul edilir; metni gömülü parçada (w:altChunk) duran belgeyi Word açıp kaydedince
    parça gerçek içeriğe dönüşür (19.11.2026, gece bulgusu 08).
    Başarısızsa OfisHatasi (kullanıcıya gösterilecek açıklamayla)."""
    if not os.path.exists(kaynak):
        raise OfisHatasi(f'dosya bulunamadı: {kaynak}')
    uz = os.path.splitext(kaynak)[1].lower()
    if uz not in UZANTILAR and not (docx_izin and uz == '.docx'):
        raise OfisHatasi(f'{uz} biçimi desteklenmiyor')
    denenen = []
    adaylar = []
    # Programlar kullanıcının dosyasını değil, temizlenmiş kopyayı açar (19.12.2026; aşağıda 'kopya')
    if sys.platform == 'darwin':
        if uz == '.pages':
            if not _mac_uygulama_var(PAGES_MAC):
                raise OfisHatasi('Pages belgesini çevirmek için bu Mac\'te Pages kurulu olmalı.')
            adaylar = [('Pages', lambda: _mac(kopya, PAGES_MAC, _AS_PAGES))]
        elif _mac_uygulama_var(WORD_MAC):            # Word varsa yalnız Word: sonuç onun dönüşümüdür
            adaylar = [('Microsoft Word', lambda: _mac(kopya, WORD_MAC, _AS_WORD))]
        elif _mac_uygulama_var(PAGES_MAC):
            adaylar = [('Pages', lambda: _mac(kopya, PAGES_MAC, _AS_PAGES))]
    elif uz == '.pages':
        raise OfisHatasi('Pages belgesi yalnız Mac\'te çevrilebilir. Pages\'te Dosya → Dışa Aktar → Word '
                         'ile .docx olarak kaydedip onu çevirin.')
    d = tempfile.mkdtemp(prefix='udf_ofis_')
    try:
        # Kopya kendi alt klasöründe: Word'ün çıktısı (belge.docx) ve LibreOffice'in çıktısı (lo/<ad>.docx)
        # kaynak .docx olduğunda onun üzerine düşmesin
        os.mkdir(os.path.join(d, 'kaynak'))
        os.mkdir(os.path.join(d, 'lo'))
        kopya = os.path.abspath(_kopyala_temizle(kaynak, os.path.join(d, 'kaynak')))
        if os.name == 'nt':
            adaylar = [('Microsoft Word', lambda: _windows_word(kopya, d))]
            if _libreoffice():                        # Windows'ta Word'ün kurulu olup olmadığı ancak denenince anlaşılır
                adaylar.append(('LibreOffice', lambda: _libre(kopya, os.path.join(d, 'lo'))))
        if not adaylar and uz != '.pages':             # Word/Pages yoksa son çare
            adaylar.append(('LibreOffice', lambda: _libre(kopya, os.path.join(d, 'lo'))))
        for ad, fn in adaylar:
            try:
                veri, neden = fn()
            except subprocess.TimeoutExpired:
                veri, neden = None, 'yanıt vermedi (zaman aşımı)'
            except Exception as ex:                   # beklenmeyen: sıradakine geç
                veri, neden = None, f'{type(ex).__name__}: {ex}'
            if veri and veri[:2] == b'PK':
                with open(hedef, 'wb') as f:
                    f.write(veri)
                if any(NOT_SABLON in n for n in son_temizlik):
                    # Word, .doc'ta nötrlediğimiz şablon adını (udf-cevirici-…) .docx'e göreli bir
                    # attachedTemplate olarak taşıyor (boşluk ya da NUL ile doldurmak da değiştirmedi);
                    # çıktıdan o kayıt da kaldırılır (19.12.2026)
                    try:
                        _zip_temizle(hedef)
                    except Exception:
                        pass
                return ad
            denenen.append(f'{ad}: {neden}')
    finally:
        shutil.rmtree(d, ignore_errors=True)
    ipucu = ('Pages\'te Dosya → Dışa Aktar → Word' if uz == '.pages'
             else 'Word\'de "Farklı Kaydet → Word Belgesi (.docx)"')
    raise OfisHatasi(f'{uz} belgesi Word biçimine çevrilemedi ({"; ".join(denenen) or "uygun program yok"}). '
                     f'{ipucu} ile kaydedip .docx dosyasını çevirin.')


def main():
    ap = argparse.ArgumentParser(description='.doc/.rtf/.odt/.pages belgesini kurulu ofis programıyla .docx yapar.')
    ap.add_argument('kaynak')
    ap.add_argument('-o', '--output', required=True)
    a = ap.parse_args()
    try:
        ad = docx_yap(a.kaynak, a.output)
    except OfisHatasi as ex:
        sys.exit(f'HATA: {ex}')
    for n in son_temizlik:
        print(f'Not: {n}')
    print(f'Yazıldı: {a.output} ({ad} ile)')


if __name__ == '__main__':
    main()
