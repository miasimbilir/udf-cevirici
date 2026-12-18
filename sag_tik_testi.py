#!/usr/bin/env python3
"""sag_tik_testi.py — sağ tık menüsünün (sag_tik.py) birim testleri. Windows gerekmez.

Kayıt defterine YAZILMAZ: yazma/silme sahte bir kayıt defteriyle (SahteReg) sınanır. Sınananlar:
  1. kayıt anahtarı üretimi (yalnız HKCU, tam yol, tırnak, çoklu seçim kapalı, PDF yok);
  2. komut satırı: Gezgin'in %1 yerine koyduğu boşluklu / Türkçe karakterli yol programa tek parça ulaşıyor mu;
  3. program argümanları: kipler, göreli yolun tam yola çevrilmesi, seçenek gibi görünen dosya adları;
  4. çalışma klasörü seçimi (belgenin klasörü asla seçilmez);
  5. yazma, silme (başkasının menüsüne dokunmadan), durum ve onarma;
  6. Mac: Finder Hızlı Eylemi (geçici bir ev klasörüne yazılır; gerçek ~/Library/Services'e dokunulmaz).

Kullanım:
    python3 sag_tik_testi.py
"""
import ntpath
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import sag_tik                                    # noqa: E402

EXE = r"C:\Users\Ayşe Öz\İndirilenler\UDF Cevirici.exe"
KOK = sag_tik.KOK


class _Anahtar:
    def __init__(self, yol):
        self.yol = yol

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


class SahteReg:
    """winreg'in kullanılan kısmının bellekteki taklidi (anahtar adları büyük/küçük harfe duyarsız)."""
    HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE = "HKCU", "HKLM"
    KEY_READ, KEY_SET_VALUE, REG_SZ = 1, 2, 1

    def __init__(self):
        self.anahtarlar = {}                      # küçük harfli yol -> {değer adı: değer}
        self.yazilan_kok = set()

    def _var(self, yol):
        return yol.lower() in self.anahtarlar

    def _altlar(self, yol):
        on = yol.lower() + "\\"
        return [k for k in self.anahtarlar if k.startswith(on)]

    def CreateKeyEx(self, kok, alt, ayrilmis=0, erisim=0):
        self.yazilan_kok.add(kok)
        parca = alt.split("\\")
        for i in range(1, len(parca) + 1):
            self.anahtarlar.setdefault("\\".join(parca[:i]).lower(), {})
        return _Anahtar(alt)

    def OpenKey(self, kok, alt, ayrilmis=0, erisim=0):
        if not self._var(alt):
            raise FileNotFoundError(alt)
        return _Anahtar(alt)

    def SetValueEx(self, k, ad, ayrilmis, tur, deger):
        assert tur == self.REG_SZ
        self.anahtarlar[k.yol.lower()][ad] = deger

    def QueryValueEx(self, k, ad):
        degerler = self.anahtarlar[k.yol.lower()]
        if ad not in degerler:
            raise FileNotFoundError(ad)
        return degerler[ad], self.REG_SZ

    def QueryInfoKey(self, k):
        dogrudan = [a for a in self._altlar(k.yol) if "\\" not in a[len(k.yol) + 1:]]
        return len(dogrudan), len(self.anahtarlar[k.yol.lower()]), 0

    def DeleteKey(self, kok, alt):
        if not self._var(alt):
            raise FileNotFoundError(alt)
        if self._altlar(alt):
            raise PermissionError("alt anahtarı var: " + alt)
        del self.anahtarlar[alt.lower()]


def gezgin(komut, belge):
    """Gezgin'in yaptığı: %1 yerine belgenin tam yolu; sonra programın gördüğü argümanlar."""
    return sag_tik.komut_parcala(komut.replace("%1", belge))


class Kayitlar(unittest.TestCase):
    def test_her_uzanti_icin_dort_deger(self):
        k = sag_tik.kayitlar([EXE], ikon=EXE)
        self.assertEqual(len(k), 4 * len(sag_tik.UZANTILAR))
        for uz in sag_tik.UZANTILAR:
            ana = f"{KOK}\\{uz}\\shell\\UDFCevirici"
            self.assertIn((ana, "", "UDF Çevirici ile çevir"), k)
            self.assertIn((ana, "MultiSelectModel", "Single"), k)
            self.assertIn((ana, "Icon", EXE + ",0"), k)
            self.assertIn((ana + "\\command", "", f'"{EXE}" --sag-tik "%1"'), k)

    def test_yalniz_kullanici_basina_ve_uzantiya_ozel(self):
        for alt, _, _ in sag_tik.kayitlar([EXE]):
            self.assertTrue(alt.startswith("Software\\Classes\\SystemFileAssociations\\."), alt)
            self.assertNotIn("*", alt)

    def test_udf_ve_docx_var_pdf_yok(self):
        self.assertIn(".udf", sag_tik.UZANTILAR)
        self.assertIn(".docx", sag_tik.UZANTILAR)
        self.assertNotIn(".pdf", sag_tik.UZANTILAR)       # program PDF çevirmez

    def test_ikonsuz(self):
        self.assertFalse([k for k in sag_tik.kayitlar([EXE]) if k[1] == "Icon"])

    def test_program_tam_yolla_ve_tirnakli(self):
        komut = sag_tik.komut_satiri([EXE])
        self.assertTrue(komut.startswith('"' + EXE + '" '))
        self.assertTrue(komut.endswith(' "%1"'))

    def test_kaynaktan_calisirken_betik_de_tirnakli(self):
        komut = sag_tik.komut_satiri([r"C:\Program Files\Python313\pythonw.exe", r"D:\kod deposu\uygulama.py"])
        self.assertEqual(gezgin(komut, r"C:\a b\ç.udf"),
                         [r"C:\Program Files\Python313\pythonw.exe", r"D:\kod deposu\uygulama.py", "--sag-tik",
                          r"C:\a b\ç.udf"])

    def test_kuskulu_program_yolu_reddedilir(self):
        for kotu in ("UDF Cevirici.exe", r"dist\UDF Cevirici.exe", r"\UDF Cevirici.exe", r"C:UDF.exe",
                     r'C:\a"b\UDF.exe', r"C:\%TEMP%\UDF.exe", r"C:\yuzde %1\UDF.exe", "C:\\klasör\\", ""):
            with self.assertRaises(sag_tik.SagTikHatasi, msg=kotu):
                sag_tik.komut_satiri([kotu])
        with self.assertRaises(sag_tik.SagTikHatasi):
            sag_tik.komut_satiri([])

    def test_ag_yolundaki_program(self):
        self.assertIn(r'"\\sunucu\ortak\UDF Cevirici.exe"', sag_tik.komut_satiri([r"\\sunucu\ortak\UDF Cevirici.exe"]))


class KomutSatiri(unittest.TestCase):
    BELGELER = (
        r"C:\Users\Ayşe Öz\Masaüstü\Dava Dosyaları\cevap dilekçesi (son).docx",
        r"D:\İŞ\ÇĞÖŞÜı ığüşöç\bilirkişi raporuna itiraz.udf",
        r"C:\a\Müvekkil & Ortakları %50 'kesin' ^son!.docx",
        r"C:\a\--sinama.docx",
        r"\\sunucu\ortak klasör\karar.udf",
        r"C:\a\iki  boşluk   var.rtf",
        r"C:\a\%1 %L %TEMP%.doc",
    )

    def test_belge_yolu_tek_parca_ulasir(self):
        komut = sag_tik.komut_satiri([EXE])
        for belge in self.BELGELER:
            self.assertEqual(gezgin(komut, belge), [EXE, "--sag-tik", belge], belge)

    def test_uctan_uca_arguman(self):
        komut = sag_tik.komut_satiri([EXE])
        for belge in self.BELGELER:
            a = sag_tik.arguman_coz(gezgin(komut, belge)[1:], r"C:\Karşı Taraf\zip", ntpath)
            self.assertEqual(a, {"kip": "sag-tik", "yollar": [belge], "rapor": None}, belge)

    def test_tirnaksiz_olsaydi_bolunurdu(self):
        """Tırnağın neden şart olduğunu gösterir: tırnaksız komutta yol boşluktan bölünür."""
        self.assertEqual(sag_tik.komut_parcala(EXE + " --sag-tik")[0], r"C:\Users\Ayşe")

    def test_parcalama_kurallari(self):
        p = sag_tik.komut_parcala
        self.assertEqual(p(r'a "b c" d'), ["a", "b c", "d"])
        self.assertEqual(p(r'"C:\klasör\\" x'), ["C:\\klasör\\", "x"])
        self.assertEqual(p(r'"a\"b"'), ['a"b'])
        self.assertEqual(p('a "" b'), ["a", "", "b"])
        self.assertEqual(p("  a\t b  "), ["a", "b"])
        self.assertEqual(p(""), [])

    def test_komuttaki_program(self):
        self.assertEqual(sag_tik.komuttaki_program(sag_tik.komut_satiri([EXE])), [EXE])
        self.assertEqual(sag_tik.komuttaki_program(sag_tik.komut_satiri([r"C:\p\pythonw.exe", r"C:\k\uygulama.py"])),
                         [r"C:\p\pythonw.exe", r"C:\k\uygulama.py"])
        self.assertEqual(sag_tik.komuttaki_program(r'"C:\başka\program.exe" "%1"'), [r"C:\başka\program.exe"])
        self.assertEqual(sag_tik.komuttaki_program(""), [])


class Argumanlar(unittest.TestCase):
    K = r"C:\Users\Ayşe Öz\Belgeler"

    def coz(self, *a):
        return sag_tik.arguman_coz(list(a), self.K, ntpath)

    def test_bos(self):
        self.assertEqual(self.coz(), {"kip": "pencere", "yollar": [], "rapor": None})

    def test_pencere_goreli_yol_ilk_klasore_gore(self):
        self.assertEqual(self.coz("dilekçe.docx", r"alt klasör\ek.udf", r"D:\tam\yol.udf")["yollar"],
                         [self.K + r"\dilekçe.docx", self.K + r"\alt klasör\ek.udf", r"D:\tam\yol.udf"])

    def test_sinama_rapor_goreli(self):
        a = self.coz("--sinama", "--rapor", "sinama.txt")
        self.assertEqual(a, {"kip": "sinama", "yollar": [], "rapor": self.K + r"\sinama.txt"})

    def test_sinama_belgeli(self):
        a = self.coz("--sinama", "--rapor", "r.txt", "belge.docx")
        self.assertEqual((a["kip"], a["rapor"], a["yollar"]),
                         ("sinama", self.K + r"\r.txt", [self.K + r"\belge.docx"]))
        a = self.coz("belge.udf", "--sinama")
        self.assertEqual((a["kip"], a["rapor"], a["yollar"]), ("sinama", None, [self.K + r"\belge.udf"]))

    def test_sinama_rapor_degersiz(self):
        self.assertEqual(self.coz("--sinama", "--rapor"), {"kip": "sinama", "yollar": [], "rapor": None})

    def test_sag_tik(self):
        self.assertEqual(self.coz("--sag-tik", r"C:\a b\ç.docx"),
                         {"kip": "sag-tik", "yollar": [r"C:\a b\ç.docx"], "rapor": None})

    def test_sag_tikta_secenek_gibi_dosya_adi_secenek_sayilmaz(self):
        a = self.coz("--sag-tik", "--sinama", "--rapor", r"C:\Windows\System32\x.txt")
        self.assertEqual(a["kip"], "sag-tik")
        self.assertIsNone(a["rapor"])
        self.assertEqual(a["yollar"], [self.K + r"\--sinama", self.K + r"\--rapor", r"C:\Windows\System32\x.txt"])

    def test_isaret_basta_degilse_sag_tik_degil(self):
        self.assertEqual(self.coz("a.docx", "--sag-tik")["kip"], "pencere")

    def test_ekle_kaldir(self):
        self.assertEqual(self.coz("--sag-tik-ekle")["kip"], "ekle")
        self.assertEqual(self.coz("--sag-tik-kaldir")["kip"], "kaldir")

    def test_gercek_isletim_sistemi_yolu(self):
        with tempfile.TemporaryDirectory() as d:
            a = sag_tik.arguman_coz(["--sinama", "--rapor", "sinama.txt", "çevrilecek belge.docx"], d)
            self.assertEqual(a["rapor"], os.path.join(d, "sinama.txt"))
            self.assertEqual(a["yollar"], [os.path.join(d, "çevrilecek belge.docx")])


class CalismaKlasoru(unittest.TestCase):
    TEMP = r"C:\Users\Ayşe Öz\AppData\Local\Temp"
    SYS = r"C:\Windows\System32"
    IND = r"C:\Users\Ayşe Öz\İndirilenler"

    def sec(self, belgeler, adaylar=None, var=lambda p: True):
        return sag_tik.calisma_klasoru_sec(adaylar or [self.TEMP, self.SYS, self.IND], belgeler, ntpath, var)

    def test_ilk_aday(self):
        self.assertEqual(self.sec([r"C:\Karşı Taraf\zip\dilekçe.docx"]), self.TEMP)

    def test_belgenin_klasoru_secilmez(self):
        self.assertEqual(self.sec([self.TEMP + r"\belge.udf"]), self.SYS)
        self.assertEqual(self.sec([self.IND + r"\belge.udf"], [self.IND, self.SYS]), self.SYS)

    def test_harf_ve_bolu_farki_ayni_klasor(self):
        self.assertEqual(self.sec([self.TEMP.upper().replace("\\", "/") + "/belge.udf"]), self.SYS)
        self.assertEqual(self.sec([self.TEMP + "\\belge.udf"], [self.TEMP + "\\", self.SYS]), self.SYS)

    def test_alt_klasordeki_belge_engel_degil(self):
        self.assertEqual(self.sec([self.TEMP + r"\7zO1234\belge.udf"]), self.TEMP)

    def test_belge_klasorse_kendisi_de_secilmez(self):
        self.assertEqual(self.sec([self.TEMP], [self.TEMP, self.SYS]), self.SYS)

    def test_olmayan_aday_atlanir(self):
        self.assertEqual(self.sec([], var=lambda p: p == self.IND), self.IND)

    def test_hicbiri_uymazsa_yok(self):
        self.assertIsNone(self.sec([self.TEMP + r"\a.udf"], [self.TEMP, None, ""]))

    def test_birden_cok_belge(self):
        self.assertEqual(self.sec([self.TEMP + r"\a.udf", self.SYS + r"\b.udf"]), self.IND)

    def test_gercekten_gecer_ve_belgenin_klasoru_olmaz(self):
        ilk = os.getcwd()
        with tempfile.TemporaryDirectory() as belge_klasoru:
            belge = os.path.join(belge_klasoru, "belge.udf")
            try:
                os.chdir(belge_klasoru)                   # Gezgin'in yaptığı
                yeni = sag_tik.guvenli_klasore_gec([belge])
                self.assertTrue(yeni)
                simdi = os.path.realpath(os.getcwd())
                self.assertEqual(simdi, os.path.realpath(yeni))
                self.assertNotEqual(simdi, os.path.realpath(belge_klasoru))
                self.assertEqual(os.listdir(simdi), [])   # boş: içinde sahte program/DLL olamaz
            finally:
                os.chdir(ilk)
            sag_tik._klasoru_birak(yeni)
            self.assertFalse(os.path.exists(yeni))
            os.chdir(ilk)

    def test_bos_olmayan_klasor_silinmez(self):
        ilk = os.getcwd()
        with tempfile.TemporaryDirectory() as d:
            ic = os.path.join(d, "ck")
            os.mkdir(ic)
            open(os.path.join(ic, "dosya"), "w").close()
            try:
                sag_tik._klasoru_birak(ic)
                self.assertTrue(os.path.exists(os.path.join(ic, "dosya")))
            finally:
                os.chdir(ilk)

    def test_windows_disinda_baslangic_dokunmaz(self):
        if os.name == "nt":
            self.skipTest("yalnız Windows dışında")
        ilk = os.getcwd()
        self.assertEqual(sag_tik.guvenli_baslangic(["/x/belge.udf"]), {"dll": None, "klasor": None})
        self.assertEqual(os.getcwd(), ilk)
        self.assertFalse(sag_tik.dll_aramasini_daralt())


class KayitDefteri(unittest.TestCase):
    def test_yaz_ve_durum(self):
        reg = SahteReg()
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "yok")
        sag_tik.menu_yaz([EXE], reg)
        self.assertEqual(reg.yazilan_kok, {"HKCU"})
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")
        self.assertEqual(sag_tik.kayitli_komutlar(reg),
                         {uz: f'"{EXE}" --sag-tik "%1"' for uz in sag_tik.UZANTILAR})
        self.assertEqual(sag_tik.menu_durumu([r"D:\yeni yer\UDF Cevirici.exe"], reg), "baska")

    def test_iki_kez_yazmak_zararsiz(self):
        reg = SahteReg()
        sag_tik.menu_yaz([EXE], reg)
        once = {k: dict(v) for k, v in reg.anahtarlar.items()}
        sag_tik.menu_yaz([EXE], reg)
        self.assertEqual(reg.anahtarlar, once)

    def test_sil_her_seyi_toplar(self):
        reg = SahteReg()
        reg.CreateKeyEx("HKCU", KOK)                      # üst anahtar bizden önce vardı
        sag_tik.menu_yaz([EXE], reg, ikon=EXE)
        sag_tik.menu_sil(reg)
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "yok")
        self.assertEqual(sorted(reg.anahtarlar), sorted(["software", "software\\classes", KOK.lower()]))

    def test_sil_baskasinin_menusune_dokunmaz(self):
        reg = SahteReg()
        yabanci = f"{KOK}\\.docx\\shell\\BaskaProgram\\command"
        with reg.CreateKeyEx("HKCU", yabanci) as k:
            reg.SetValueEx(k, "", 0, reg.REG_SZ, '"C:\\baska.exe" "%1"')
        with reg.CreateKeyEx("HKCU", f"{KOK}\\.udf") as k:  # uzantı anahtarında başkasının değeri
            reg.SetValueEx(k, "PerceivedType", 0, reg.REG_SZ, "document")
        sag_tik.menu_yaz([EXE], reg)
        sag_tik.menu_sil(reg)
        self.assertIn(yabanci.lower(), reg.anahtarlar)
        self.assertEqual(reg.anahtarlar[yabanci.lower()][""], '"C:\\baska.exe" "%1"')
        self.assertEqual(reg.anahtarlar[f"{KOK}\\.udf".lower()], {"PerceivedType": "document"})
        self.assertNotIn(f"{KOK}\\.udf\\shell".lower(), reg.anahtarlar)
        self.assertFalse([a for a in reg.anahtarlar if "udfcevirici" in a])

    def test_olmayani_silmek_hata_degil(self):
        sag_tik.menu_sil(SahteReg())

    def test_anahtarimizin_altina_baska_sey_eklenmisse_hata_verir_gerisini_siler(self):
        reg = SahteReg()
        sag_tik.menu_yaz([EXE], reg)
        reg.CreateKeyEx("HKCU", f"{KOK}\\.udf\\shell\\UDFCevirici\\yabanci")
        with self.assertRaises(sag_tik.SagTikHatasi):
            sag_tik.menu_sil(reg)
        self.assertEqual(list(sag_tik.kayitli_komutlar(reg)), [])   # komutlar gitti: menü çalışmaz

    def test_onar_tasinan_program(self):
        reg = SahteReg()
        yeni = r"D:\Programlar\UDF Cevirici.exe"
        sag_tik.menu_yaz([EXE], reg)
        self.assertFalse(sag_tik.menu_onar([yeni], reg, var_mi=lambda p: True))    # eski kopya yerinde
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")
        self.assertTrue(sag_tik.menu_onar([yeni], reg, var_mi=lambda p: False))    # eski kopya silinmiş
        self.assertEqual(sag_tik.menu_durumu([yeni], reg), "bu")

    def test_onar_kapali_menuyu_acmaz(self):
        reg = SahteReg()
        self.assertFalse(sag_tik.menu_onar([EXE], reg, var_mi=lambda p: False))
        self.assertEqual(reg.anahtarlar, {})

    def test_onar_eksik_uzantiyi_tamamlar(self):
        reg = SahteReg()
        sag_tik.menu_yaz([EXE], reg)
        ana = f"{KOK}\\.rtf\\shell\\UDFCevirici"
        reg.DeleteKey("HKCU", ana + "\\command")
        reg.DeleteKey("HKCU", ana)
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "eksik")
        self.assertTrue(sag_tik.menu_onar([EXE], reg))
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")

    def test_onar_her_uzantiya_bakar(self):
        """Bir uzantı bu kopyaya, öbürü silinmiş eski kopyaya kayıtlıysa kırık kayıt onarılır."""
        reg = SahteReg()
        sag_tik.menu_yaz([EXE], reg)
        reg.SetValueEx(_Anahtar(f"{KOK}\\.docx\\shell\\UDFCevirici\\command"), "", 0, reg.REG_SZ,
                       '"D:\\silinmiş\\UDF Cevirici.exe" --sag-tik "%1"')
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "baska")
        self.assertTrue(sag_tik.menu_onar([EXE], reg, var_mi=lambda p: p == EXE))
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")

    def test_onar_bos_ya_da_bozuk_komutu_yerinde_saymaz(self):
        for bozuk in ("", "   ", '--sag-tik "%1"'):
            reg = SahteReg()
            sag_tik.menu_yaz([EXE], reg)
            reg.SetValueEx(_Anahtar(f"{KOK}\\.udf\\shell\\UDFCevirici\\command"), "", 0, reg.REG_SZ, bozuk)
            self.assertTrue(sag_tik.menu_onar([EXE], reg, var_mi=lambda p: True), repr(bozuk))
            self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")

    def test_onar_kuskulu_yolda_yazmaz(self):
        reg = SahteReg()
        sag_tik.menu_yaz([EXE], reg)
        once = {k: dict(v) for k, v in reg.anahtarlar.items()}
        self.assertFalse(sag_tik.menu_onar([r"C:\%TEMP%\UDF.exe"], reg, var_mi=lambda p: False))
        self.assertEqual(reg.anahtarlar, once)

    def test_windows_disinda_gercek_kayit_defteri_yok(self):
        if os.name == "nt":
            self.skipTest("yalnız Windows dışında")
        with self.assertRaises(sag_tik.SagTikHatasi):
            sag_tik.menu_yaz([EXE])
        with self.assertRaises(sag_tik.SagTikHatasi):
            sag_tik.menu_sil()
        self.assertFalse(sag_tik.menu_acik())             # kutu için: hata vermez, "kapalı" der
        self.assertFalse(sag_tik.menu_onar([EXE]))
        self.assertEqual(sag_tik.destekleniyor(), sys.platform == "darwin")    # Mac'te Finder Hızlı Eylemi


class YazilamayanReg(SahteReg):
    """Kayıt defterine yazma ilkeyle kapatılmış bilgisayar."""

    def CreateKeyEx(self, *a, **k):
        raise PermissionError(5, "Erişim engellendi")


class ArayuzSarmalari(unittest.TestCase):
    """Ayarlar'daki kutunun ve --sag-tik-ekle / --sag-tik-kaldir'in kullandığı işlevler."""

    def test_kutu_ac_kapat(self):
        reg = SahteReg()
        self.assertFalse(sag_tik.menu_acik(reg))
        sag_tik.menu_ayarla(True, [EXE], reg)
        self.assertTrue(sag_tik.menu_acik(reg))
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")
        sag_tik.menu_ayarla(False, [EXE], reg)
        self.assertFalse(sag_tik.menu_acik(reg))
        self.assertEqual(reg.anahtarlar, {k: {} for k in ("software", "software\\classes", KOK.lower())})

    def test_baska_kopyaya_kayitliyken_kutu_isaretli_gorunur_ve_kapatilabilir(self):
        reg = SahteReg()
        sag_tik.menu_yaz([r"D:\eski\UDF Cevirici.exe"], reg)
        self.assertTrue(sag_tik.menu_acik(reg))
        sag_tik.menu_ayarla(False, [EXE], reg)
        self.assertFalse(sag_tik.menu_acik(reg))

    def test_yazilamayan_kayit_defteri_anlasilir_hata(self):
        with self.assertRaises(sag_tik.SagTikHatasi) as h:
            sag_tik.menu_ayarla(True, [EXE], YazilamayanReg())
        self.assertIn("kayıt defterine yazılamadı", str(h.exception))

    def test_komut_satirindan_ekle_kaldir(self):
        reg, mesaj = SahteReg(), []
        self.assertEqual(sag_tik.kur_kaldir("ekle", [EXE], reg, mesaj.append), 0)
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "bu")
        self.assertEqual(sag_tik.kur_kaldir("kaldir", [EXE], reg, mesaj.append), 0)
        self.assertEqual(sag_tik.menu_durumu([EXE], reg), "yok")
        self.assertEqual(sag_tik.kur_kaldir("kaldir", [EXE], reg, mesaj.append), 0)     # zaten yok: hata değil
        self.assertEqual(mesaj, [])

    def test_komut_satirindan_ekle_basarisiz(self):
        reg, mesaj = SahteReg(), []
        self.assertEqual(sag_tik.kur_kaldir("ekle", [r"C:\%TEMP%\UDF.exe"], reg, mesaj.append), 1)
        self.assertEqual(reg.anahtarlar, {})
        self.assertEqual(len(mesaj), 1)
        self.assertEqual(sag_tik.kur_kaldir("ekle", [EXE], YazilamayanReg(), mesaj.append), 1)
        self.assertEqual(len(mesaj), 2)

        def yazamayan(m):                                 # yönlendirilmiş çıktı Türkçe harfi kodlayamıyor
            raise UnicodeEncodeError("cp1252", "ı", 0, 1, "kodlanamadı")
        self.assertEqual(sag_tik.kur_kaldir("ekle", [EXE], YazilamayanReg(), yazamayan), 1)


class Baslangic(unittest.TestCase):
    """Programın en başındaki sıra: önce yollar ilk klasöre göre çözülür, sonra klasör değişir."""

    def test_goreli_yollar_ilk_klasore_gore(self):
        ilk = os.getcwd()
        with tempfile.TemporaryDirectory() as d:
            d = os.path.realpath(d)
            try:
                os.chdir(d)
                a = sag_tik.baslat(["--sinama", "--rapor", "sinama.txt", "belge.docx"])
            finally:
                os.chdir(ilk)
        self.assertEqual((a["kip"], a["rapor"], a["yollar"]),
                         ("sinama", os.path.join(d, "sinama.txt"), [os.path.join(d, "belge.docx")]))
        self.assertEqual(set(a["guvenlik"]), {"dll", "klasor"})

    def test_sag_tik_kipi(self):
        a = sag_tik.baslat(["--sag-tik", os.path.join(tempfile.gettempdir(), "cevap dilekçesi.udf")])
        self.assertEqual((a["kip"], a["yollar"]),
                         ("sag-tik", [os.path.join(tempfile.gettempdir(), "cevap dilekçesi.udf")]))

    def test_klasor_sonradan_degisirse_geri_donulur(self):
        """Dosya seçme penceresi çalışma klasörünü belgenin klasörüne geçirirse dış programdan önce geri alınır."""
        from unittest import mock
        ilk = os.getcwd()
        try:
            with tempfile.TemporaryDirectory() as guvenli, tempfile.TemporaryDirectory() as belge_klasoru:
                with mock.patch.dict(sag_tik._DURUM, {"klasor": guvenli}):
                    os.chdir(belge_klasoru)
                    self.assertEqual(sag_tik.guvenli_klasore_don(), guvenli)
                    self.assertEqual(os.path.realpath(os.getcwd()), os.path.realpath(guvenli))
                with mock.patch.dict(sag_tik._DURUM, {"klasor": None}):     # güvenli başlangıç yapılmamış
                    os.chdir(belge_klasoru)
                    self.assertIsNone(sag_tik.guvenli_klasore_don())
                    self.assertEqual(os.path.realpath(os.getcwd()), os.path.realpath(belge_klasoru))
                with mock.patch.dict(sag_tik._DURUM, {"klasor": os.path.join(guvenli, "silinmiş")}):
                    self.assertIsNone(sag_tik.guvenli_klasore_don())        # klasör yoksa hata vermez
                os.chdir(ilk)
        finally:
            os.chdir(ilk)

    def test_ilk_klasor_de_yasak_klasorlere_girer(self):
        """Belge verilmeden açılsa da ilk çalışma klasörü yedek adaylar arasında seçilmez."""
        from unittest import mock
        belge = os.path.join(tempfile.gettempdir(), "a.udf")
        with mock.patch.object(sag_tik, "guvenli_baslangic", return_value={"dll": None, "klasor": None}) as g:
            sag_tik.baslat(["--sag-tik", belge])
            sag_tik.baslat([])
        self.assertEqual([c.args[0] for c in g.call_args_list], [[belge, os.getcwd()], [os.getcwd()]])

    def test_gecici_klasor_yoksa_adaylar_yine_uretilir(self):
        from unittest import mock
        with mock.patch.object(sag_tik.tempfile, "gettempdir", side_effect=FileNotFoundError("geçici klasör yok")):
            adaylar = sag_tik.guvenli_adaylar({"SystemRoot": r"D:\Win"}, os.path.join(os.sep, "x", "program.exe"))
        # Program klasörü tam yola çevrilir: Windows'ta "\x" sürücü harfi alır ("C:\x"); Windows'ta ilk koşuda yakalandı
        self.assertEqual(adaylar, [None, r"D:\Win\System32", os.path.dirname(os.path.abspath(os.path.join(os.sep, "x", "program.exe")))])

    def test_beklenmeyen_hata_programi_durdurmaz(self):
        from unittest import mock
        with mock.patch.object(sag_tik, "guvenli_baslangic", side_effect=RuntimeError("beklenmeyen")):
            a = sag_tik.baslat(["--sag-tik-kaldir"])
        self.assertEqual(a["kip"], "kaldir")
        self.assertIn("klasor", a["guvenlik"])

    def test_yeni_klasor_acilamazsa_yedek_adaylar(self):
        """TEMP'e yeni klasör açılamıyorsa TEMP'in kendisine geçilir; belge TEMP'teyse oraya da geçilmez."""
        from unittest import mock
        ilk = os.getcwd()
        gecici = os.path.realpath(tempfile.gettempdir())
        try:
            with tempfile.TemporaryDirectory() as belge_klasoru:
                with mock.patch.object(sag_tik.tempfile, "mkdtemp", side_effect=OSError("dolu")):
                    os.chdir(belge_klasoru)
                    sec = sag_tik.guvenli_klasore_gec([os.path.join(belge_klasoru, "a.udf")])
                    self.assertEqual(os.path.realpath(sec), gecici)
                    self.assertEqual(os.path.realpath(os.getcwd()), gecici)
                    os.chdir(belge_klasoru)
                    # belge TEMP'te; TEMP bir kez olduğu gibi, bir kez gerçek yoluyla yazılmış (kısa/uzun ad)
                    adaylar = [tempfile.gettempdir(), gecici, os.path.join(belge_klasoru, "yok"), None]
                    with mock.patch.object(sag_tik, "guvenli_adaylar", return_value=adaylar):
                        for belge in (os.path.join(tempfile.gettempdir(), "a.udf"), os.path.join(gecici, "a.udf")):
                            self.assertIsNone(sag_tik.guvenli_klasore_gec([belge]))
                    self.assertEqual(os.path.realpath(os.getcwd()), os.path.realpath(belge_klasoru))
                os.chdir(ilk)
        finally:
            os.chdir(ilk)


def _uygulama_yukle():
    """uygulama.py'yi pencere açmadan içe aktarır. Tkinter kurulu değilse (test kumu) boş bir taklidi konur:
    burada yalnız main()'in dağıtımı ve sağ tık yöntemlerinin mantığı sınanır, pencere çizimi değil."""
    try:
        import tkinter                              # noqa: F401
    except Exception:
        import types

        class _Sahte(types.ModuleType):
            def __getattr__(self, ad):
                if ad.startswith("__"):
                    raise AttributeError(ad)
                return type(ad, (), {})
        tk = _Sahte("tkinter")
        tk.__path__, tk.TkVersion = [], 8.6
        sys.modules["tkinter"] = tk
        for alt in ("ttk", "filedialog", "messagebox"):
            m = _Sahte("tkinter." + alt)
            setattr(tk, alt, m)
            sys.modules["tkinter." + alt] = m
    import uygulama
    return uygulama


class _SahteSelf:
    """Uygulama penceresinin, sağ tık yöntemlerinin dokunduğu kadarı."""

    def __init__(self, eklenecek=True):
        self.yollar, self.olaylar, self._eklenecek = [], [], eklenecek

    def ekle(self, yollar):
        self.olaylar.append(("ekle", list(yollar)))
        if self._eklenecek:
            self.yollar += [y for y in yollar if os.path.exists(y)]

    def durum_goster(self, tur, baslik, detay):
        self.olaylar.append(("durum", tur, baslik, detay))

    def after(self, ms, islev):
        self.olaylar.append(("sonra", islev))

    def cevir_baslat(self):
        self.olaylar.append(("cevir",))


class UygulamaBaglantisi(unittest.TestCase):
    """uygulama.py'nin sag_tik'e bağlandığı yerler (pencere açılmaz, kayıt defterine dokunulmaz)."""

    @classmethod
    def setUpClass(cls):
        cls.u = _uygulama_yukle()

    def calistir(self, *argumanlar, windows=False, onar=None):
        """main()'i sahte bir pencere sınıfıyla çalıştırır; (dönüş, pencerede olanlar) döndürür."""
        from unittest import mock
        olanlar = []

        class SahtePencere:
            def ekle(self, yollar):
                olanlar.append(("ekle", list(yollar)))

            def sag_tik_ac(self, yollar):
                olanlar.append(("sag_tik_ac", list(yollar)))

            def mainloop(self):
                olanlar.append(("mainloop",))
        with mock.patch.object(sys, "argv", ["uygulama"] + list(argumanlar)), \
                mock.patch.object(self.u, "Uygulama", SahtePencere), \
                mock.patch.object(self.u, "_eski_gecicileri_sil", lambda: None), \
                mock.patch.object(self.u, "sinama", lambda yollar, rapor: ("sinama", yollar, rapor)), \
                mock.patch.object(sag_tik, "destekleniyor", return_value=windows), \
                mock.patch.object(sag_tik, "onar", onar or (lambda: olanlar.append(("onar",)))), \
                mock.patch.object(sag_tik, "kur_kaldir", lambda kip: ("kur_kaldir", kip)):
            return self.u.main(), olanlar

    def test_ice_aktarmak_calisma_klasorune_dokunmaz(self):
        self.assertIsNone(self.u._ARGUMAN)                # güvenli başlangıç yalnız program olarak çalışınca

    def test_ekle_kaldir_pencere_acmaz(self):
        self.assertEqual(self.calistir("--sag-tik-ekle"), (("kur_kaldir", "ekle"), []))
        self.assertEqual(self.calistir("--sag-tik-kaldir", windows=True), (("kur_kaldir", "kaldir"), []))

    def test_sinama_yalniz_belgeleri_alir(self):
        with tempfile.TemporaryDirectory() as d:
            belge = os.path.join(d, "çevrilecek belge.DOCX")
            sonuc, olanlar = self.calistir("--sinama", "--rapor", os.path.join(d, "r.txt"), belge,
                                           os.path.join(d, "not.txt"))
        self.assertEqual(sonuc, ("sinama", [belge], os.path.join(d, "r.txt")))
        self.assertEqual(olanlar, [])

    def test_sag_tik_belgesi_pencereye_gider(self):
        belge = os.path.join(tempfile.gettempdir(), "cevap dilekçesi (son).udf")
        sonuc, olanlar = self.calistir("--sag-tik", belge)
        self.assertEqual(sonuc, 0)
        self.assertEqual(olanlar, [("sag_tik_ac", [belge]), ("mainloop",)])

    def test_pencere_kipi_yalniz_var_olan_dosyalari_ekler(self):
        with tempfile.TemporaryDirectory() as d:
            var = os.path.join(d, "var olan.docx")
            open(var, "w").close()
            sonuc, olanlar = self.calistir(var, os.path.join(d, "yok.docx"), "-psn_0_12345")
        self.assertEqual((sonuc, olanlar), (0, [("ekle", [var]), ("mainloop",)]))

    def test_windowsta_menu_onarilir_onarim_hatasi_programi_durdurmaz(self):
        self.assertEqual(self.calistir(windows=True)[1], [("onar",), ("ekle", []), ("mainloop",)])
        self.assertEqual(self.calistir(windows=False)[1], [("ekle", []), ("mainloop",)])

        def bozuk():
            raise RuntimeError("kayıt defteri okunamadı")
        self.assertEqual(self.calistir(windows=True, onar=bozuk), (0, [("ekle", []), ("mainloop",)]))

    def test_sag_tikla_gelen_belge_kendiliginden_cevrilir(self):
        with tempfile.TemporaryDirectory() as d:
            belge = os.path.join(d, "dilekçe.udf")
            open(belge, "w").close()
            s = _SahteSelf()
            self.u.Uygulama.sag_tik_ac(s, [belge])
            self.assertEqual(s.olaylar, [("ekle", [belge]), ("sonra", s.cevir_baslat)])

    def test_sag_tikla_gelen_belge_yoksa_cevrilmez_soylenir(self):
        s = _SahteSelf()
        yok = os.path.join(tempfile.gettempdir(), "udf_cevirici_testi_olmayan_belge.udf")
        self.u.Uygulama.sag_tik_ac(s, [yok])
        self.assertEqual(s.olaylar, [("ekle", [yok]), ("durum", "kirmizi", "Belge bulunamadı", yok)])

    def test_sag_tikla_gelen_belge_listeye_alinmadiysa_ceviri_baslamaz(self):
        with tempfile.TemporaryDirectory() as d:
            belge = os.path.join(d, "tablo.xlsx")         # ekle() uzantıyı kabul etmedi
            open(belge, "w").close()
            s = _SahteSelf(eklenecek=False)
            self.u.Uygulama.sag_tik_ac(s, [belge])
            self.assertEqual(s.olaylar, [("ekle", [belge])])

    def test_kutu_hata_verirse_gercek_duruma_doner(self):
        from unittest import mock

        class Kutu:
            deger = True

            def get(self):
                return self.deger

            def set(self, d):
                self.deger = d
        s = _SahteSelf()
        s.sag_tik_var = Kutu()
        istenen, uyari = [], []
        with mock.patch.object(sag_tik, "ayarla", lambda acik: istenen.append(acik)), \
                mock.patch.object(self.u.messagebox, "showwarning", lambda *a, **k: uyari.append(a), create=True):
            self.u.Uygulama.sag_tik_degisti(s)
            self.assertEqual((istenen, uyari, s.sag_tik_var.deger), ([True], [], True))

            def reddet(acik):
                raise sag_tik.SagTikHatasi("kayıt defterine yazılamadı: erişim engellendi")
            with mock.patch.object(sag_tik, "ayarla", reddet), \
                    mock.patch.object(sag_tik, "acik_mi", lambda: False):
                self.u.Uygulama.sag_tik_degisti(s)
        self.assertFalse(s.sag_tik_var.deger)
        self.assertEqual(len(uyari), 1)
        self.assertIn("erişim engellendi", uyari[0][1])


APP = "/Users/ayşe/İndirilenler/Ali'nin kopyası/UDF Cevirici.app"


class MacHizliEylem(unittest.TestCase):
    """Finder Hızlı Eylemi: geçici bir ev klasörüne yazılır, Finder'ı yenileme komutu çağrılmaz."""

    def setUp(self):
        self._d = tempfile.TemporaryDirectory()
        self.ev = self._d.name
        self.yenilenen = []
        self.yenile = lambda: self.yenilenen.append(1)

    def tearDown(self):
        self._d.cleanup()

    def oku(self, goreli):
        import plistlib
        with open(os.path.join(sag_tik.is_akisi_yolu(self.ev), goreli), "rb") as f:
            return plistlib.load(f)

    def komut(self):
        return self.oku(os.path.join("Contents", "document.wflow"))["actions"][0]["action"][
            "ActionParameters"]["COMMAND_STRING"]

    def kabukta(self, komut, belgeler):
        """Komutu gerçek /bin/sh ile, open yerine argümanlarını yazan sahte bir komutla çalıştırır."""
        import subprocess
        with tempfile.TemporaryDirectory() as d:
            sahte = os.path.join(d, "open")
            with open(sahte, "w") as f:
                f.write('#!/bin/sh\nfor a in "$@"; do printf "%s\\0" "$a"; done\n')
            os.chmod(sahte, 0o755)
            cikti = subprocess.run(["/bin/sh", "-c", komut, "sh"] + belgeler, capture_output=True,
                                   env={"PATH": d + ":/usr/bin:/bin"}).stdout
        return cikti.decode("utf-8").split("\0")[:-1]

    def test_yer_ad_ve_turler(self):
        self.assertTrue(sag_tik.is_akisi_yolu(self.ev).endswith(
            os.path.join("Library", "Services", "UDF Çevirici ile çevir.workflow")))
        sag_tik.mac_menu_yaz(APP, self.ev, self.yenile)
        hizmet = self.oku(os.path.join("Contents", "Info.plist"))["NSServices"][0]
        self.assertEqual(hizmet["NSMenuItem"]["default"], sag_tik.MENU_YAZISI)
        self.assertEqual(hizmet["NSMessage"], "runWorkflowAsService")
        self.assertIn("tr.gov.uyap.udf", hizmet["NSSendFileTypes"])
        self.assertIn("org.openxmlformats.wordprocessingml.document", hizmet["NSSendFileTypes"])
        self.assertNotIn("com.adobe.pdf", hizmet["NSSendFileTypes"])
        self.assertNotIn("public.item", hizmet["NSSendFileTypes"])
        self.assertNotIn("NSIconName", hizmet)            # simgeli olsa Finder "Hızlı Eylem" sayıp gizler
        self.assertEqual(self.yenilenen, [1])
        akis = self.oku(os.path.join("Contents", "document.wflow"))
        self.assertEqual(akis["actions"][0]["action"]["ActionParameters"]["inputMethod"], 1)
        self.assertEqual(akis["workflowMetaData"]["workflowTypeIdentifier"], "com.apple.Automator.servicesMenu")

    @unittest.skipIf(os.name == "nt", "kabuk satırı /bin/sh ile sınanır")
    def test_belgeler_tek_parca_ve_isaretten_sonra(self):
        sag_tik.mac_menu_yaz(APP, self.ev, self.yenile)
        belgeler = ["/Users/ayşe/Masaüstü/cevap dilekçesi (son).docx", "/tmp/a'b \"c\" $HOME `x`.udf",
                    "/tmp/--sinama.docx"]
        self.assertEqual(self.kabukta(self.komut(), belgeler),
                         ["-n", "-a", APP, "--args", sag_tik.BAYRAK] + belgeler)
        u = __import__("sag_tik").arguman_coz(["--sag-tik"] + belgeler)
        self.assertEqual((u["kip"], u["yollar"]), ("sag-tik", belgeler))

    def test_kopya_bulunamazsa_paket_kimligi(self):
        komut = sag_tik.mac_komutu(APP)
        self.assertIn("|| open -n -b " + sag_tik.PAKET_KIMLIGI, komut)
        self.assertEqual(sag_tik.mac_komutu(None),
                         f'open -n -b {sag_tik.PAKET_KIMLIGI} --args {sag_tik.BAYRAK} "$@"')
        with self.assertRaises(sag_tik.SagTikHatasi):
            sag_tik.mac_komutu("/tmp/satır\nsonu.app")

    def test_durum_yaz_sil(self):
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "yok")
        sag_tik.mac_menu_yaz(APP, self.ev, self.yenile)
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "bu")
        sag_tik.mac_menu_yaz(APP, self.ev, self.yenile)                     # iki kez yazmak zararsız
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "bu")
        self.assertEqual(sag_tik.mac_menu_durumu("/Applications/UDF Cevirici.app", self.ev), "eksik")
        sag_tik.mac_menu_sil(self.ev, self.yenile)
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "yok")
        self.assertEqual(os.listdir(os.path.join(self.ev, "Library", "Services")), [])
        sag_tik.mac_menu_sil(self.ev, self.yenile)                          # zaten yok: hata değil

    def test_baskasinin_ayni_adli_is_akisina_dokunulmaz(self):
        yol = sag_tik.is_akisi_yolu(self.ev)
        os.makedirs(os.path.join(yol, "Contents"))
        with open(os.path.join(yol, "Contents", "Info.plist"), "w") as f:
            f.write("bozuk ya da başkasının")
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "baska")
        with self.assertRaises(sag_tik.SagTikHatasi):
            sag_tik.mac_menu_yaz(APP, self.ev, self.yenile)
        sag_tik.mac_menu_sil(self.ev, self.yenile)
        self.assertFalse(sag_tik.mac_menu_onar(APP, self.ev, yenile=self.yenile))
        with open(os.path.join(yol, "Contents", "Info.plist")) as f:
            self.assertEqual(f.read(), "bozuk ya da başkasının")
        self.assertEqual(self.yenilenen, [])

    def test_onar_tasinan_program(self):
        sag_tik.mac_menu_yaz("/Users/ayşe/Downloads/UDF Cevirici.app", self.ev, self.yenile)
        self.assertTrue(sag_tik.mac_menu_onar(APP, self.ev, var_mi=lambda p: False, yenile=self.yenile))
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "bu")

    def test_onar_iki_kopyada_dokunmaz(self):
        sag_tik.mac_menu_yaz("/Applications/UDF Cevirici.app", self.ev, self.yenile)
        self.assertFalse(sag_tik.mac_menu_onar(APP, self.ev, var_mi=lambda p: True, yenile=self.yenile))
        self.assertEqual(sag_tik.mac_menu_durumu("/Applications/UDF Cevirici.app", self.ev), "bu")

    def test_onar_eski_surumu_yeniler_kapali_menuyu_acmaz(self):
        self.assertFalse(sag_tik.mac_menu_onar(APP, self.ev, yenile=self.yenile))
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "yok")
        sag_tik.mac_menu_yaz(APP, self.ev, self.yenile)
        import plistlib
        yol = os.path.join(sag_tik.is_akisi_yolu(self.ev), "Contents", "Info.plist")
        bilgi = self.oku(os.path.join("Contents", "Info.plist"))
        bilgi["NSServices"][0]["NSSendFileTypes"] = ["public.item"]                  # eski sürüm yazmış
        with open(yol, "wb") as f:
            plistlib.dump(bilgi, f)
        self.assertTrue(sag_tik.mac_menu_onar(APP, self.ev, var_mi=lambda p: True, yenile=self.yenile))
        self.assertEqual(sag_tik.mac_menu_durumu(APP, self.ev), "bu")

    @unittest.skipIf(os.name == "nt", "macOS yolu (Windows'ta os.path ayracı farklı)")
    def test_paketlenmemis_ya_da_gecici_kopya_yol_yazmaz(self):
        from unittest import mock
        self.assertIsNone(sag_tik.mac_kendi_uygulamasi())                   # kaynaktan çalışıyor
        for exe, beklenen in [
                ("/Applications/UDF Cevirici.app/Contents/MacOS/UDF Cevirici", "/Applications/UDF Cevirici.app"),
                ("/private/var/folders/x/T/AppTranslocation/AB12/d/UDF Cevirici.app/Contents/MacOS/UDF Cevirici",
                 None)]:
            with mock.patch.object(sys, "frozen", True, create=True), mock.patch.object(sys, "executable", exe):
                self.assertEqual(sag_tik.mac_kendi_uygulamasi(), beklenen)


if __name__ == "__main__":
    unittest.main(verbosity=1)
