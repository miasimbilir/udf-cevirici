#!/usr/bin/env python3
"""sag_tik.py — Windows Gezgini'nde ve Mac Finder'da sağ tık menüsü ("UDF Çevirici ile çevir"), güvenli başlangıç.

Mac'teki Finder Hızlı Eylemi dosyanın sonundaki "Mac" bölümündedir; aşağıdaki açıklama Windows içindir.

Menü KULLANICI BAŞINA kaydedilir (HKCU\\Software\\Classes\\SystemFileAssociations\\<uzantı>\\shell\\UDFCevirici);
yönetici izni istemez, dosya türünün varsayılan programına dokunmaz. Kayıt yalnız kullanıcı Ayarlar'daki kutuyu
işaretlediğinde (ya da --sag-tik-ekle ile) yazılır, kutu kaldırılınca (ya da --sag-tik-kaldir ile) silinir.

Güvenlik (gece bulgusu 25): Gezgin, sağ tıkla başlattığı sürecin çalışma klasörünü BELGENİN klasörü yapar. Belge
başkasından gelmiş bir klasörde (karşı tarafın gönderdiği zip, USB, ağ paylaşımı) durabilir; Windows yalın adla
aranan programı ve bulamadığı DLL'i çalışma klasöründe de arar, oradaki sahte java.exe / powershell.exe / DLL
yüklenebilirdi. Bu yüzden:
  · komut satırında program TAM yoluyla ve tırnak içinde yazılır (boşluklu yolda "C:\\...\\UDF.exe" çalışmasın);
  · süreç başlar başlamaz çalışma klasörü, TEMP altında yeni açılmış BOŞ bir klasöre alınır (guvenli_baslangic);
  · DLL araması SetDefaultDllDirectories ile program klasörü + System32 + açıkça eklenen klasörlere daraltılır.
Göreli verilen yollar (--rapor sinama.txt gibi) klasör değişmeden ÖNCE tam yola çevrilir (arguman_coz).

Bu modül Tkinter'a bağlı değildir; kayıt defteri erişimi dışarıdan verilebilir (reg=), böylece Windows dışında
sahte bir kayıt defteriyle sınanır: sag_tik_testi.py.
"""
import atexit
import ntpath
import os
import sys
import tempfile

ANAHTAR = "UDFCevirici"                           # kayıt defterindeki fiil adı (değişmez; silme bunu arar)
MENU_YAZISI = "UDF Çevirici ile çevir"
BAYRAK = "--sag-tik"                              # Gezgin'in başlattığı sürece verilen işaret
EKLE, KALDIR = "--sag-tik-ekle", "--sag-tik-kaldir"
# Programın Windows'ta çevirebildiği türler. PDF çevrilmediği için menüye EKLENMEZ (her tıklamada hata verirdi);
# .pages yalnız Mac'te çevrilir.
UZANTILAR = (".udf", ".docx", ".doc", ".rtf", ".odt")
KOK = r"Software\Classes\SystemFileAssociations"


class SagTikHatasi(Exception):
    """Kullanıcıya gösterilecek, anlaşılır hata."""


# ---------------------------------------------------------------- komut satırı ve kayıtlar (yazmadan)
def _tirnakla(yol):
    """Programın tam yolunu kayıt defteri komutu için tırnaklar. Kuşkulu yolu REDDEDER."""
    yol = str(yol)
    if '"' in yol:
        raise SagTikHatasi("programın yolunda tırnak işareti var; sağ tık menüsü eklenmedi.")
    if "%" in yol:
        # Gezgin komuttaki %1, %L, %* gibi yer tutucuları değiştirir; yoldaki % işareti komutu bozabilir.
        raise SagTikHatasi("programın durduğu klasörün adında % işareti var. Programı başka bir klasöre "
                           "taşıyıp yeniden deneyin.")
    if not ntpath.splitdrive(yol)[0] or not ntpath.isabs(yol) or yol.endswith("\\"):
        # sondaki \ kapanış tırnağını kaçış yapardı ("C:\klasör\" → tırnak kapanmaz); dosya yolu \ ile bitmez
        raise SagTikHatasi("programın tam yolu bulunamadı; sağ tık menüsü eklenmedi.")
    return '"' + yol + '"'


def komut_satiri(calistir):
    """Gezgin'in çalıştıracağı komut: "C:\\tam\\yol\\UDF Cevirici.exe" --sag-tik "%1"

    calistir: baştaki parçalar; paketlenmiş programda [exe], kaynaktan çalışırken [pythonw, uygulama.py]."""
    if not calistir:
        raise SagTikHatasi("programın tam yolu bulunamadı; sağ tık menüsü eklenmedi.")
    return " ".join([_tirnakla(p) for p in calistir] + [BAYRAK, '"%1"'])


def kayitlar(calistir, ikon=None):
    """Yazılacak kayıt defteri değerleri: [(HKCU altındaki anahtar, değer adı, değer)], hepsi REG_SZ.

    Hiçbir şey yazmaz. MultiSelectModel=Single: çoklu seçimde menü görünmez; Gezgin her dosya için ayrı süreç
    başlatırdı ve aynı adlı iki belge (A.doc + A.docx) aynı anda aynı "A.udf.gecici" dosyasına yazardı."""
    komut = komut_satiri(calistir)
    liste = []
    for uz in UZANTILAR:
        ana = f"{KOK}\\{uz}\\shell\\{ANAHTAR}"
        liste.append((ana, "", MENU_YAZISI))
        liste.append((ana, "MultiSelectModel", "Single"))
        if ikon:
            liste.append((ana, "Icon", f"{ikon},0"))
        liste.append((ana + "\\command", "", komut))
    return liste


def komut_parcala(satir):
    """Windows komut satırını programın göreceği argümanlara ayırır (Microsoft C çalışma zamanı kuralları:
    tırnak içindeki boşluk ayırmaz; ters bölü yalnız tırnaktan önce kaçış sayılır)."""
    parcalar, simdiki, tirnakta, var, i = [], [], False, False, 0
    while i < len(satir):
        c = satir[i]
        if c == "\\":
            n = 0
            while i < len(satir) and satir[i] == "\\":
                n, i = n + 1, i + 1
            if i < len(satir) and satir[i] == '"':
                simdiki.append("\\" * (n // 2))
                if n % 2:
                    simdiki.append('"')
                    i += 1
            else:
                simdiki.append("\\" * n)
            var = True
            continue
        if c == '"':
            if tirnakta and i + 1 < len(satir) and satir[i + 1] == '"':   # "" → tırnak içinde tek tırnak
                simdiki.append('"')
                i += 1
            else:
                tirnakta = not tirnakta
            var = True
        elif c in " \t" and not tirnakta:
            if var:
                parcalar.append("".join(simdiki))
                simdiki, var = [], False
        else:
            simdiki.append(c)
            var = True
        i += 1
    if var:
        parcalar.append("".join(simdiki))
    return parcalar


def komuttaki_program(komut):
    """Kayıtlı komutun, --sag-tik işaretinden önceki parçaları (program ve varsa betik yolu)."""
    parcalar = komut_parcala(komut or "")
    return parcalar[:parcalar.index(BAYRAK)] if BAYRAK in parcalar else parcalar[:1]


# ---------------------------------------------------------------- program argümanları
def _tam_yol(yol, klasor, yolm):
    tam = yolm.normpath(yolm.join(klasor, yol)) if klasor else yol
    if yolm is os.path:
        try:
            tam = os.path.abspath(tam)
        except OSError:                                     # çalışma klasörü silinmişse yol olduğu gibi kalır
            pass
    return tam


def arguman_coz(argumanlar, klasor=None, yolm=os.path):
    """sys.argv[1:] → {'kip', 'yollar', 'rapor'}; kip: 'pencere' | 'sinama' | 'sag-tik' | 'ekle' | 'kaldir'.

    Göreli yollar `klasor`e (sürecin İLK çalışma klasörü) göre tam yola çevrilir; çünkü hemen ardından çalışma
    klasörü değiştirilir. Sağ tık kipinde işaretten sonraki HER ŞEY belge yoludur: adı "--sinama.docx" ya da
    "--rapor" olan bir dosya seçenek sanılmaz."""
    a = [str(x) for x in argumanlar]
    s = {"kip": "pencere", "yollar": [], "rapor": None}
    if a and a[0] == BAYRAK:
        s["kip"] = "sag-tik"
        s["yollar"] = [_tam_yol(y, klasor, yolm) for y in a[1:] if y]
    elif a and a[0] in (EKLE, KALDIR):
        s["kip"] = "ekle" if a[0] == EKLE else "kaldir"
    elif "--sinama" in a:
        s["kip"] = "sinama"
        i = a.index("--rapor") if "--rapor" in a else -1
        if 0 <= i < len(a) - 1:
            s["rapor"] = _tam_yol(a[i + 1], klasor, yolm)
        s["yollar"] = [_tam_yol(y, klasor, yolm) for k, y in enumerate(a)
                       if y and not y.startswith("--") and not (i >= 0 and k == i + 1)]
    else:
        s["yollar"] = [_tam_yol(y, klasor, yolm) for y in a if y]
    return s


# ---------------------------------------------------------------- güvenli başlangıç
def calisma_klasoru_sec(adaylar, belgeler=(), yolm=os.path, var_mi=None):
    """Adaylardan, var olan ve hiçbir belgenin klasörü OLMAYAN ilkini döndürür; yoksa None.

    Belge programla aynı klasörde (İndirilenler) ya da TEMP'te durabilir; o klasör aday olsa da seçilmez."""
    var_mi = var_mi or os.path.isdir

    def anahtar(p):
        return yolm.normcase(yolm.normpath(p))
    yasak = set()
    for b in belgeler:
        if b:
            yasak.add(anahtar(b))                           # belge bir klasörse (eski .pages) kendisi
            yasak.add(anahtar(yolm.dirname(yolm.normpath(b))))
    for aday in adaylar:
        if aday and anahtar(aday) not in yasak and var_mi(aday):
            return aday
    return None


def guvenli_adaylar(ortam=None, program=None):
    """Yeni boş klasör açılamazsa denenecek çalışma klasörleri, tercih sırasıyla."""
    ortam = os.environ if ortam is None else ortam
    program = program or (sys.executable if getattr(sys, "frozen", False) else None)
    try:
        gecici = tempfile.gettempdir()
    except OSError:                                         # yazılabilir geçici klasör yok: sıradaki adaylar kalsın
        gecici = None
    return [gecici,
            ntpath.join(ortam.get("SystemRoot") or r"C:\Windows", "System32"),
            os.path.dirname(os.path.abspath(program)) if program else None]


def _klasoru_birak(klasor):
    try:
        os.chdir(os.path.dirname(klasor))
        os.rmdir(klasor)                                    # yalnız BOŞSA silinir
    except OSError:
        pass


def guvenli_klasore_gec(belgeler=()):
    """Çalışma klasörünü belgenin klasöründen ayırır; seçilen klasörü (olmadıysa None) döndürür.

    Önce TEMP altında yeni, boş bir klasör açılır: içinde sahte program/DLL olamaz. Açılamazsa TEMP, System32,
    programın klasörü sırasıyla denenir (belgenin klasörü olan atlanır)."""
    try:
        yeni = tempfile.mkdtemp(prefix="udf_cevirici_ck_")
        os.chdir(yeni)
        atexit.register(_klasoru_birak, yeni)
        return yeni
    except OSError:
        pass
    # Aynı klasör iki ayrı yazılmış olabilir: Windows'ta TEMP çoğu zaman kısa adla (C:\Users\AYEZ~1\…) durur,
    # Gezgin belgeyi uzun adla verir. İki taraf da gerçek yola çevrilip karşılaştırılır.
    belgeler = [b for b in belgeler if b]
    belgeler += [os.path.realpath(b) for b in belgeler]
    adaylar = [os.path.realpath(a) for a in guvenli_adaylar() if a]
    while adaylar:
        sec = calisma_klasoru_sec(adaylar, belgeler)
        if not sec:
            break
        try:
            os.chdir(sec)
            return sec
        except OSError:
            adaylar = adaylar[adaylar.index(sec) + 1:]      # bu adaya girilemedi; sıradakini dene
    return None


def dll_aramasini_daralt():
    """Windows'ta DLL aramasını program klasörü + System32 + açıkça eklenen klasörlere (PyInstaller'ın açtığı
    paket klasörü dâhil) daraltır; çalışma klasörü ve PATH aranmaz. Başardıysa True."""
    if os.name != "nt":
        return False
    try:
        import ctypes
        islev = ctypes.WinDLL("kernel32", use_last_error=True).SetDefaultDllDirectories
        islev.argtypes = [ctypes.c_uint32]
        islev.restype = ctypes.c_int
        return bool(islev(0x00001000))                      # LOAD_LIBRARY_SEARCH_DEFAULT_DIRS
    except Exception:
        return False


_DURUM = {"dll": None, "klasor": None}


def guvenli_baslangic(belgeler=()):
    """Sürecin başında BİR kez çağrılır; yalnız Windows'ta iş yapar. Döner: {'dll': bool, 'klasor': yol}."""
    if os.name == "nt" and _DURUM["klasor"] is None:
        _DURUM["dll"] = dll_aramasini_daralt()
        _DURUM["klasor"] = guvenli_klasore_gec(belgeler)
    return dict(_DURUM)


def baslat(argumanlar=None):
    """Programın EN BAŞINDA (pencere açılmadan, hiçbir dış program başlatılmadan) çağrılır: argümanları
    sürecin ilk çalışma klasörüne göre çözer, SONRA güvenli başlangıcı yapar. Sıra önemlidir: klasör değişince
    göreli yol (--rapor sinama.txt) başka yeri gösterirdi. Döner: arguman_coz sözlüğü + 'guvenlik'."""
    try:
        ilk = os.getcwd()
    except OSError:                                         # çalışma klasörü silinmiş
        ilk = None
    a = arguman_coz(sys.argv[1:] if argumanlar is None else argumanlar, ilk)
    try:
        # İlk klasör de (belge verilmeden açılsa bile) yedek adaylar arasında seçilmez: oraya geri dönülmez.
        a["guvenlik"] = guvenli_baslangic(a["yollar"] + ([ilk] if ilk else []))
    except Exception:                                       # beklenmeyen: program yine açılsın; 'klasor' None
        a["guvenlik"] = dict(_DURUM)                        # kalır, öz sınama (--sinama) bunu hata sayar
    return a


def guvenli_klasore_don():
    """Çalışma klasörü sonradan değiştiyse (dosya seçme penceresi gezilen klasöre geçirebilir) güvenli klasöre
    geri döner. Dış program (Word, PowerShell, java) başlatılmadan hemen önce çağrılır; güvenli başlangıç
    yapılmadıysa (Windows dışı) hiçbir şeye dokunmaz. Döner: klasör ya da None."""
    klasor = _DURUM["klasor"]
    if not klasor:
        return None
    try:
        os.chdir(klasor)
        return klasor
    except OSError:
        return None


# ---------------------------------------------------------------- kayıt defteri
def _reg(reg=None):
    if reg is not None:
        return reg
    if os.name != "nt":
        raise SagTikHatasi("sağ tık menüsü yalnız Windows'ta eklenir.")
    import winreg
    return winreg


def kendi_komutu():
    """Bu programı başlatan parçalar. Geçici klasörden (zip'in içinden) çalışıyorsa hata verir: oraya
    yazılan kayıt, klasör silinince boşa düşer."""
    if getattr(sys, "frozen", False):
        exe = os.path.abspath(sys.executable)
        try:
            gecici = os.path.normcase(os.path.realpath(tempfile.gettempdir()))
            if os.path.commonpath([os.path.normcase(os.path.realpath(exe)), gecici]) == gecici:
                raise SagTikHatasi("program geçici bir klasörden çalışıyor (zip'in içinden açılmış olabilir). "
                                   "Önce zip'i bir klasöre çıkarın, programı oradan açıp yeniden deneyin.")
        except ValueError:                                  # ayrı sürücüler
            pass
        return [exe]
    betik = os.path.join(os.path.dirname(os.path.abspath(__file__)), "uygulama.py")
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    return [pyw if os.path.exists(pyw) else sys.executable, betik]


def _kabuga_bildir():
    """Gezgin değişikliği hemen görsün (SHCNE_ASSOCCHANGED). Başarısızlığı önemsizdir."""
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)
    except Exception:
        pass


def menu_yaz(calistir=None, reg=None, ikon=None):
    """Sağ tık menüsünü bu kullanıcı için ekler (varsa günceller)."""
    sahte = reg is not None
    reg = _reg(reg)
    calistir = calistir or kendi_komutu()
    if ikon is None and not sahte and getattr(sys, "frozen", False):
        ikon = calistir[0]
    for alt, ad, deger in kayitlar(calistir, ikon):
        with reg.CreateKeyEx(reg.HKEY_CURRENT_USER, alt, 0, reg.KEY_SET_VALUE) as k:
            reg.SetValueEx(k, ad, 0, reg.REG_SZ, deger)
    if not sahte:
        _kabuga_bildir()


def _bos_ise_sil(reg, alt):
    """Alt anahtarı ve değeri kalmamış anahtarı siler; sildiyse True. Başkasının kaydına dokunmaz."""
    try:
        with reg.OpenKey(reg.HKEY_CURRENT_USER, alt, 0, reg.KEY_READ) as k:
            alt_sayisi, deger_sayisi = reg.QueryInfoKey(k)[:2]
        if alt_sayisi or deger_sayisi:
            return False
        reg.DeleteKey(reg.HKEY_CURRENT_USER, alt)
        return True
    except OSError:
        return False


def menu_sil(reg=None):
    """Sağ tık menüsünü kaldırır. Yalnız kendi anahtarımız (…\\shell\\UDFCevirici) ve onun yüzünden boş
    kalan üst anahtarlar silinir; aynı uzantıya başka programların eklediği menülere dokunulmaz."""
    sahte = reg is not None
    reg = _reg(reg)
    hata = None
    for uz in UZANTILAR:
        ana = f"{KOK}\\{uz}\\shell\\{ANAHTAR}"
        silindi = True
        for alt in (ana + "\\command", ana):
            try:
                reg.DeleteKey(reg.HKEY_CURRENT_USER, alt)
            except FileNotFoundError:
                pass
            except OSError as e:
                hata, silindi = e, False
        if silindi and _bos_ise_sil(reg, f"{KOK}\\{uz}\\shell"):
            _bos_ise_sil(reg, f"{KOK}\\{uz}")
    if not sahte:
        _kabuga_bildir()
    if hata:
        raise SagTikHatasi(f"sağ tık menüsü kaldırılamadı: {hata}")


def kayitli_komutlar(reg=None):
    """{uzantı: kayıtlı komut} (kaydı olmayan uzantı sözlükte yoktur)."""
    reg = _reg(reg)
    bulunan = {}
    for uz in UZANTILAR:
        try:
            with reg.OpenKey(reg.HKEY_CURRENT_USER, f"{KOK}\\{uz}\\shell\\{ANAHTAR}\\command", 0,
                             reg.KEY_READ) as k:
                bulunan[uz] = str(reg.QueryValueEx(k, "")[0])
        except OSError:
            pass
    return bulunan


def menu_durumu(calistir=None, reg=None):
    """'yok' | 'bu' (bu programa kayıtlı, tam) | 'eksik' (bu programa kayıtlı ama bazı uzantılar yok) |
    'baska' (başka bir kopyaya ya da başka bir komuta kayıtlı)."""
    bulunan = kayitli_komutlar(reg)
    if not bulunan:
        return "yok"
    try:
        beklenen = komut_satiri(calistir or kendi_komutu())
    except SagTikHatasi:
        return "baska"
    if any(k != beklenen for k in bulunan.values()):
        return "baska"
    return "bu" if len(bulunan) == len(UZANTILAR) else "eksik"


def menu_onar(calistir=None, reg=None, var_mi=None):
    """Menü açıkken program taşınmış ya da eski kopya silinmişse kaydı bu kopyaya çevirir; yazdıysa True.

    Kayıtlı program hâlâ yerindeyse (iki kopya) dokunulmaz. Menü kapalıyken HİÇBİR ŞEY yazılmaz."""
    var_mi = var_mi or os.path.exists
    try:
        calistir = calistir or kendi_komutu()
        durum = menu_durumu(calistir, reg)
        if durum == "baska":
            # Her uzantının kaydına bakılır (biri bu kopyayı, öbürü silinmiş eski kopyayı gösterebilir). Programı
            # okunamayan (boş, bozuk) komut "yerinde" sayılmaz.
            def yerinde(komut):
                parcalar = komuttaki_program(komut)
                return bool(parcalar) and all(var_mi(p) for p in parcalar)
            if all(yerinde(k) for k in set(kayitli_komutlar(reg).values())):
                return False
        elif durum != "eksik":
            return False
        menu_yaz(calistir, reg)
        return True
    except (OSError, SagTikHatasi):
        return False


# ---------------------------------------------------------------- Mac: Finder Hızlı Eylemi
# Finder'da belgeye sağ tıklayınca menünün altında (çok hizmet kuruluysa "Hizmetler" altında) "UDF Çevirici ile
# çevir" görünür. Kullanıcının ~/Library/Services klasörüne küçük bir Automator iş
# akışı yazılır; yönetici izni istemez, dosya türünün varsayılan programına dokunmaz. İş akışı tek bir kabuk
# satırı çalıştırır: programı seçilen belgelerle YENİ bir örnek olarak açar (open -n; açık bir pencerenin işi
# bölünmez). Önce kaydı yazan kopyanın tam yolu denenir; o kopya taşınmış ya da silinmişse macOS programı paket
# kimliğinden bulur. Windows'tan farkı: birden çok belge seçilebilir, hepsi tek pencerede çevrilir.
PAKET_KIMLIGI = "tr.arabuluculuk.udfcevirici"
# Programın Mac'te çevirebildiği türler (Finder bu listeye uymayan dosyada öğeyi göstermez). .udf türünü UYAP
# Editör tanımlar; Editör kurulu değilse programın kendi Info.plist'i tanımlar (plist_yaz.py).
MAC_TURLER = ("tr.gov.uyap.udf", "org.openxmlformats.wordprocessingml.document", "com.microsoft.word.doc",
              "public.rtf", "org.oasis-open.opendocument.text", "com.apple.iwork.pages.sffpages",
              "com.apple.iwork.pages.pages")
PBS = "/System/Library/CoreServices/pbs"


def is_akisi_yolu(ev=None):
    return os.path.join(ev or os.path.expanduser("~"), "Library", "Services", MENU_YAZISI + ".workflow")


def _kabuk_tirnak(yol):
    yol = str(yol)
    if "\n" in yol or "\r" in yol or "\0" in yol:
        raise SagTikHatasi("programın yolunda satır sonu var; sağ tık menüsü eklenmedi.")
    return "'" + yol.replace("'", "'\\''") + "'"


def mac_komutu(uygulama=None):
    """İş akışının çalıştıracağı kabuk satırı. uygulama: .app paketinin tam yolu ya da None (yalnız paket
    kimliği). "$@" Finder'da seçilen belgelerin tam yollarıdır; her biri tek parça kalır."""
    kimlikle = f'open -n -b {PAKET_KIMLIGI} --args {BAYRAK} "$@"'
    if not uygulama:
        return kimlikle
    return f'open -n -a {_kabuk_tirnak(uygulama)} --args {BAYRAK} "$@" 2>/dev/null || {kimlikle}'


def mac_kendi_uygulamasi():
    """Bu kopyanın .app paketi. Paketlenmemişse (kaynaktan çalışıyorsa) ya da macOS paketi indirildiği yerde
    salt okunur geçici bir kopyadan çalıştırıyorsa (App Translocation) None: o yol sonra geçersizdir."""
    if not getattr(sys, "frozen", False):
        return None
    app = os.path.abspath(os.path.join(os.path.dirname(sys.executable), "..", ".."))
    if not app.endswith(".app") or "/AppTranslocation/" in app:
        return None
    return app


def mac_is_akisi(uygulama=None):
    """Yazılacak iş akışı: {paket içindeki göreli yol: plist sözlüğü}. Hiçbir şey yazmaz."""
    eylem = {
        "AMAccepts": {"Container": "List", "Optional": True, "Types": ["com.apple.cocoa.string"]},
        "AMActionVersion": "2.0.3",
        "AMApplication": ["Automator"],
        "AMParameterProperties": {k: {} for k in ("COMMAND_STRING", "CheckedForUserDefaultShell",
                                                  "inputMethod", "shell", "source")},
        "AMProvides": {"Container": "List", "Types": ["com.apple.cocoa.string"]},
        "ActionBundlePath": "/System/Library/Automator/Run Shell Script.action",
        "ActionName": "Run Shell Script",
        "ActionParameters": {
            "COMMAND_STRING": mac_komutu(uygulama),
            "CheckedForUserDefaultShell": True,
            "inputMethod": 1,                               # seçilen dosyalar argüman olarak ("$@")
            "shell": "/bin/sh",
            "source": "",
        },
        "BundleIdentifier": "com.apple.RunShellScript",
        "CFBundleVersion": "2.0.3",
        "CanShowSelectedItemsWhenRun": False,
        "CanShowWhenRun": True,
        "Category": ["AMCategoryUtilities"],
        "Class Name": "RunShellScriptAction",
        "InputUUID": "6E1B2F0A-55C1-4C2B-9C1E-0D7A4F3B2A11",
        "OutputUUID": "9A3C5D2E-1B4F-4E6A-8C7D-2F1E0B9A8C22",
        "UUID": "3F2E1D0C-9B8A-4765-8432-1F0E9D8C7B33",
        "UnlocalizedApplications": ["Automator"],
        "arguments": {
            "0": {"default value": 0, "name": "inputMethod", "required": "0", "type": "0", "uuid": "0"},
            "1": {"default value": False, "name": "CheckedForUserDefaultShell", "required": "0", "type": "0",
                  "uuid": "1"},
            "2": {"default value": "", "name": "source", "required": "0", "type": "0", "uuid": "2"},
            "3": {"default value": "", "name": "COMMAND_STRING", "required": "0", "type": "0", "uuid": "3"},
            "4": {"default value": "/bin/sh", "name": "shell", "required": "0", "type": "0", "uuid": "4"},
        },
        "conversionLabel": 0,
        "isViewVisible": 1,
        "location": "309.000000:305.000000",
        "nibPath": "/System/Library/Automator/Run Shell Script.action/Contents/Resources/Base.lproj/main.nib",
    }
    belge = {
        "AMApplicationBuild": "534", "AMApplicationVersion": "2.10", "AMDocumentVersion": "2",
        "actions": [{"action": eylem, "isViewVisible": 1}],
        "connectors": {},
        "workflowMetaData": {
            "applicationBundleIDsByPath": {}, "applicationPaths": [],
            "inputTypeIdentifier": "com.apple.Automator.fileSystemObject",
            "outputTypeIdentifier": "com.apple.Automator.nothing",
            "presentationMode": 15, "processesInput": False,
            "serviceInputTypeIdentifier": "com.apple.Automator.fileSystemObject",
            "serviceOutputTypeIdentifier": "com.apple.Automator.nothing",
            "serviceProcessesInput": False, "systemImageName": "NSActionTemplate",
            "useAutomaticInputType": False,
            "workflowTypeIdentifier": "com.apple.Automator.servicesMenu",
        },
    }
    bilgi = {
        "NSServices": [{
            "NSMenuItem": {"default": MENU_YAZISI},
            "NSMessage": "runWorkflowAsService",
            "NSSendFileTypes": list(MAC_TURLER),
            # NSIconName YAZILMAZ: simgeli hizmeti Finder "Hızlı Eylem" sayar ve kullanıcı Sistem Ayarları'nda
            # açmadıkça göstermez (5.12.2026'da denendi). Simgesiz hizmet menünün altında doğrudan görünür.
        }],
        ANAHTAR: {"uygulama": uygulama or ""},             # bizim yazdığımızı ve hangi kopyanın yazdığını gösterir
    }
    return {os.path.join("Contents", "Info.plist"): bilgi, os.path.join("Contents", "document.wflow"): belge}


def _plist_oku(yol):
    import plistlib
    try:
        with open(yol, "rb") as f:
            return plistlib.load(f)
    except Exception:                                       # yok, bozuk ya da okunamıyor
        return None


def _hizmetleri_yenile():
    """Finder değişikliği hemen görsün. Başarısızlığı önemsizdir (en geç oturum yenilenince görünür).

    Klasör değiştiği anda verilen "pbs -update" çoğu zaman değişikliği görmüyor (5.12.2026, macOS 27: eklenen
    iş akışı kaydolmadı, silinen kayıtlı kaldı); bir saniyeden sonra verilen görüyor. Bu yüzden yenileme bir de
    iki saniye sonra, programdan bağımsız bir süreçte tekrarlanır: --sag-tik-ekle hemen çıksa da yenileme olur."""
    import subprocess
    try:
        subprocess.run([PBS, "-update"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15)
        subprocess.Popen(["/bin/sh", "-c", f"sleep 2; {PBS} -update"], stdin=subprocess.DEVNULL,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)
    except Exception:
        pass


def _mac_bilgi(ev=None):
    """Kurulu iş akışının Info.plist'i; bizim değilse ya da yoksa None."""
    bilgi = _plist_oku(os.path.join(is_akisi_yolu(ev), "Contents", "Info.plist"))
    return bilgi if isinstance(bilgi, dict) and isinstance(bilgi.get(ANAHTAR), dict) else None


def mac_menu_durumu(uygulama=None, ev=None):
    """'yok' | 'bu' (bu kopyanın yazacağıyla aynı) | 'eksik' (bizim ama farklı: başka kopya ya da eski sürüm)
    | 'baska' (aynı adla başka birinin iş akışı)."""
    yol = is_akisi_yolu(ev)
    if not os.path.lexists(yol):
        return "yok"
    if _mac_bilgi(ev) is None:
        return "baska"
    for goreli, icerik in mac_is_akisi(uygulama).items():
        if _plist_oku(os.path.join(yol, goreli)) != icerik:
            return "eksik"
    return "bu"


def mac_menu_yaz(uygulama=None, ev=None, yenile=None):
    """İş akışını yazar (varsa yeniler). Aynı adla başka birinin iş akışı varsa dokunmaz, hata verir."""
    import plistlib
    import shutil
    yol = is_akisi_yolu(ev)
    if os.path.lexists(yol) and _mac_bilgi(ev) is None:
        raise SagTikHatasi(f"Hizmetler klasöründe aynı adlı başka bir iş akışı var ({yol}); dokunulmadı.")
    gecici = yol + ".gecici"
    shutil.rmtree(gecici, ignore_errors=True)
    for goreli, icerik in mac_is_akisi(uygulama).items():
        hedef = os.path.join(gecici, goreli)
        os.makedirs(os.path.dirname(hedef), exist_ok=True)
        with open(hedef, "wb") as f:
            plistlib.dump(icerik, f)
    if os.path.lexists(yol):
        shutil.rmtree(yol)
    os.rename(gecici, yol)
    (yenile or _hizmetleri_yenile)()


def mac_menu_sil(ev=None, yenile=None):
    """İş akışını kaldırır; yalnız bizim yazdığımızı. Yoksa hata değildir."""
    import shutil
    yol = is_akisi_yolu(ev)
    if not os.path.lexists(yol) or _mac_bilgi(ev) is None:
        return
    shutil.rmtree(yol)
    (yenile or _hizmetleri_yenile)()


def mac_menu_onar(uygulama=None, ev=None, var_mi=None, yenile=None):
    """Menü açıkken program taşınmışsa ya da eski bir sürüm yazmışsa iş akışını bu kopyaya göre yeniler;
    yazdıysa True. Kaydı yazan başka kopya hâlâ yerindeyse (iki kopya) dokunulmaz. Menü kapalıyken HİÇBİR ŞEY
    yazılmaz."""
    var_mi = var_mi or os.path.exists
    try:
        if mac_menu_durumu(uygulama, ev) != "eksik":
            return False
        kayitli = (_mac_bilgi(ev) or {}).get(ANAHTAR, {}).get("uygulama") or ""
        if kayitli and kayitli != (uygulama or "") and var_mi(kayitli):
            return False
        mac_menu_yaz(uygulama, ev, yenile)
        return True
    except (OSError, SagTikHatasi):
        return False


# ---------------------------------------------------------------- arayüz ve komut satırı için ince sarmalar
def _mac():
    return sys.platform == "darwin"


def destekleniyor():
    """Sağ tık menüsü Windows'ta Gezgin'de, Mac'te Finder'da vardır (Ayarlar'daki kutu yalnız bunlarda görünür)."""
    return os.name == "nt" or _mac()


def acik_mi():
    """Ayarlar'daki kutunun ilk durumu, işletim sistemine göre."""
    if _mac():
        return mac_menu_durumu(mac_kendi_uygulamasi()) != "yok"
    return menu_acik()


def ayarla(acik):
    """Kutunun yaptığı iş, işletim sistemine göre. Her hata SagTikHatasi olarak çıkar."""
    if not _mac():
        return menu_ayarla(acik)
    try:
        if acik:
            mac_menu_yaz(mac_kendi_uygulamasi())
        else:
            mac_menu_sil()
    except OSError as e:
        raise SagTikHatasi(f"Hizmetler klasörüne yazılamadı: {e}")


def onar():
    """Program açılırken: menü açıksa bu kopyaya göre düzeltilir. Hiçbir hata dışarı çıkmaz."""
    if _mac():
        return mac_menu_onar(mac_kendi_uygulamasi())
    return menu_onar()


def menu_acik(reg=None):
    """Ayarlar'daki kutunun ilk durumu: menü (bu kopyaya ya da başka bir kopyaya) kayıtlı mı?"""
    try:
        return bool(kayitli_komutlar(reg))
    except (OSError, SagTikHatasi):
        return False


def menu_ayarla(acik, calistir=None, reg=None):
    """Kutunun yaptığı iş: işaretlenince menüyü BU kopyaya yazar, kaldırılınca siler.
    Her hata kullanıcıya gösterilebilir SagTikHatasi olarak çıkar."""
    try:
        if acik:
            menu_yaz(calistir, reg)
        else:
            menu_sil(reg)
    except OSError as e:
        raise SagTikHatasi(f"kayıt defterine yazılamadı: {e}")


def kur_kaldir(kip, calistir=None, reg=None, yaz=None):
    """--sag-tik-ekle / --sag-tik-kaldir: pencere açmadan, sormadan yapar (kurulum ve kaldırma betikleri
    için). Çıkış kodu döner: 0 tamam, 1 yapılamadı (sebep standart hataya yazılır)."""
    try:
        if calistir is None and reg is None:
            ayarla(kip == "ekle")
        else:
            menu_ayarla(kip == "ekle", calistir, reg)
        return 0
    except SagTikHatasi as e:
        try:
            (yaz or (lambda m: print(m, file=sys.stderr)))(f"UDF Çevirici: {e}")
        except Exception:                                   # yönlendirilmiş çıktı Türkçe harfi yazamıyor olabilir
            pass
        return 1
