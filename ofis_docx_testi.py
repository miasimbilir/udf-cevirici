#!/usr/bin/env python3
"""ofis_docx_testi.py — ofis_docx.py'nin dış bağlantı temizliği ve kopya üzerinden açma testleri (19.12.2026).

Uzak şablonlu .docx/.dotm, iç içe şablon gruplu RTF, ODT, HTML gövdeli .doc ve Windows yolu (PowerShell
çağrısı taklit edilerek) denenir. Testlerdeki ağ yolları TEST-NET (192.0.2.1) adresidir; hiçbir belge
gerçek bir programa açtırılmaz.

Kullanım:
    python3 araclar/ofis_docx_testi.py
"""
import io
import os
import shutil
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ofis_docx as od  # noqa: E402

R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
UNC = '\\\\192.0.2.1\\x\\t.dotm'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def _docx(yol, ayar_rels=None, belge_rels=None, ayar=None, ek=None, sikistirma=zipfile.ZIP_DEFLATED):
    belge_rels = belge_rels or (
        f'<Relationship Id="rId1" Type="{R}/settings" Target="settings.xml"/>'
        f'<Relationship Id="rId2" Type="{R}/hyperlink" Target="https://www.example.com/" TargetMode="External"/>'
        f'<Relationship Id="rId3" Type="{R}/styles" Target="styles.xml"/>')
    ayar = ayar or (f'<w:settings xmlns:w="{W}" xmlns:r="{R}"><w:zoom w:percent="100"/>'
                    '<w:attachedTemplate r:id="rId1"/><w:updateFields w:val="true"/>'
                    '<w:defaultTabStop w:val="708"/></w:settings>')
    with zipfile.ZipFile(yol, 'w', sikistirma) as z:
        z.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.'
                   'openxmlformats.org/package/2006/content-types"/>')
        z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.'
                   f'openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}/'
                   'officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/document.xml', f'<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>Merhaba</w:t></w:r>'
                   '</w:p></w:body></w:document>')
        z.writestr('word/styles.xml', f'<w:styles xmlns:w="{W}"/>')
        z.writestr('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + belge_rels + '</Relationships>')
        z.writestr('word/settings.xml', '<?xml version="1.0" encoding="UTF-8"?>' + ayar)
        if ayar_rels is not None:
            z.writestr('word/_rels/settings.xml.rels', ayar_rels)
        for ad, veri in (ek or {}).items():
            z.writestr(ad, veri)


def _sablon_rels(hedef=UNC, kip='External', tirnak='"'):
    q = tirnak
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.'
            'openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id={q}rId1{q} Type={q}{R}/attachedTemplate{q} Target={q}{hedef}{q} '
            f'TargetMode={q}{kip}{q}/></Relationships>')


def _oku(yol, ad):
    with zipfile.ZipFile(yol) as z:
        return z.read(ad).decode('utf-8')


class Temel(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp(prefix='ofis_test_')

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def yol(self, ad):
        return os.path.join(self.d, ad)


def _bir_sure(fn):
    import time
    bas = time.time()
    fn()
    return time.time() - bas


class OOXML(Temel):
    def test_uzak_sablon_kaldirilir(self):
        for uz in ('.docx', '.dotm', '.dotx', '.docm'):
            with self.subTest(uz=uz):
                y = self.yol('a' + uz)
                _docx(y, ayar_rels=_sablon_rels())
                notlar = od._zip_temizle(y)
                self.assertTrue(notlar)
                rels = _oku(y, 'word/_rels/settings.xml.rels')
                self.assertNotIn('attachedTemplate', rels)
                self.assertNotIn('192.0.2.1', rels)
                ET.fromstring(rels.split('?>', 1)[1])
                ayar = _oku(y, 'word/settings.xml')
                self.assertNotIn('attachedTemplate', ayar)
                self.assertNotIn('updateFields', ayar)
                self.assertIn('defaultTabStop', ayar)              # başka ayara dokunulmaz
                ET.fromstring(ayar.split('?>', 1)[1])
                with zipfile.ZipFile(y) as z:
                    self.assertIsNone(z.testzip())

    def test_kopru_ve_ic_iliskiler_korunur(self):
        y = self.yol('a.docx')
        _docx(y, ayar_rels=_sablon_rels())
        rels = _oku(y, 'word/_rels/document.xml.rels')
        od._zip_temizle(y)
        self.assertEqual(_oku(y, 'word/_rels/document.xml.rels'), rels)
        self.assertIn('https://www.example.com/', rels)

    def test_diger_girdiler_ayni_kalir(self):
        y = self.yol('a.docx')
        _docx(y, ayar_rels=_sablon_rels(), ek={'word/media/r.bin': os.urandom(5000)})
        with zipfile.ZipFile(y) as z:
            once = {i.filename: (z.read(i), i.compress_type) for i in z.infolist()}
            sira = z.namelist()
        od._zip_temizle(y)
        with zipfile.ZipFile(y) as z:
            self.assertEqual(z.namelist(), sira)
            for i in z.infolist():
                if i.filename in ('word/settings.xml', 'word/_rels/settings.xml.rels'):
                    continue
                self.assertEqual((z.read(i), i.compress_type), once[i.filename], i.filename)

    def test_temiz_belgeye_dokunulmaz(self):
        y = self.yol('a.docx')
        _docx(y, ayar=f'<w:settings xmlns:w="{W}"/>')
        with open(y, 'rb') as f:
            once = f.read()
        self.assertEqual(od._zip_temizle(y), ([], None))
        with open(y, 'rb') as f:
            self.assertEqual(f.read(), once)

    def test_cerceve_altbelge_resim_nötrlenir(self):
        rels = (f'<Relationship Id="rId1" Type="{R}/settings" Target="settings.xml"/>'
                f'<Relationship Id="rId5" Type="{R}/frame" Target="{UNC}" TargetMode="External"/>'
                f'<Relationship Id="rId6" Type="{R}/subDocument" Target="http://192.0.2.1/a.docx" '
                'TargetMode="External"/>'
                f'<Relationship Id="rId7" Type="{R}/image" Target="file:///C:/a.png" TargetMode="External">'
                '</Relationship>'
                f'<Relationship Id="rId8" Type="{R}/oleObject" Target="\\\\192.0.2.1\\o.xls" TargetMode="External"/>'
                f'<Relationship Id="rId9" Type="{R}/hyperlink" Target="\\\\192.0.2.1\\h" TargetMode="External"/>'
                f'<Relationship Id="rId10" Type="{R}/hyperlink" Target="mailto:a@example.com" TargetMode="External"/>')
        y = self.yol('a.docx')
        _docx(y, belge_rels=rels)
        od._zip_temizle(y)
        yeni = _oku(y, 'word/_rels/document.xml.rels')
        self.assertNotIn('192.0.2.1', yeni)
        self.assertIn('file:///C:/a.png', yeni)                  # yerel bağlı resim ağa çıkmaz, kalır
        self.assertEqual(yeni.count(od.NOTR_HEDEF), 4)
        self.assertIn('mailto:a@example.com', yeni)
        for k in ('rId5', 'rId6', 'rId7', 'rId8', 'rId9'):            # kimlikler yerinde: belge bozulmaz
            self.assertIn(f'"{k}"', yeni)

    def test_gizlenmis_oznitelikler(self):
        # Varlıkla yazılmış TargetMode, tek tırnak, ayrık öznitelik sırası
        rels = ("<?xml version='1.0'?><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/"
                f"relationships'><Relationship TargetMode = '&#69;xternal' Target='{UNC}' "
                f"Type='{R}/attachedTemplate' Id='rId1'/></Relationships>")
        y = self.yol('a.docx')
        _docx(y, ayar_rels=rels)
        od._zip_temizle(y)
        self.assertNotIn('192.0.2.1', _oku(y, 'word/_rels/settings.xml.rels'))

    def test_utf16_rels(self):
        rels = _sablon_rels().replace('encoding="UTF-8"', 'encoding="UTF-16"')
        y = self.yol('a.docx')
        _docx(y, ek={'word/_rels/settings.xml.rels': b'\xff\xfe' + rels.encode('utf-16-le')})
        od._zip_temizle(y)
        with zipfile.ZipFile(y) as z:
            ham = z.read('word/_rels/settings.xml.rels')
        self.assertNotIn('192.0.2.1', ham.decode('utf-8'))      # ilişki dosyası UTF-8 olarak yeniden yazılır
        ET.fromstring(ham)

    def test_varlikli_rels(self):
        # İç varlık tanımı: yeni expat'te çözülüp temizlenir (DTD'siz yeniden yazılır), eskisinde okunmaz
        rels = ('<?xml version="1.0"?><!DOCTYPE x [<!ENTITY e "\\\\192.0.2.1\\x">]><Relationships xmlns="http://'
                f'schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="{R}/frame" '
                'Target="&e;" TargetMode="External"/></Relationships>')
        y = self.yol('a.docx')
        _docx(y, ayar_rels=rels)
        if od._EXPAT_KORUMALI:
            od._zip_temizle(y)
            yeni = _oku(y, 'word/_rels/settings.xml.rels')
            self.assertNotIn('192.0.2.1', yeni)
            self.assertNotIn('DOCTYPE', yeni)
        else:
            with self.assertRaises(od._Temizlenemez):
                od._zip_temizle(y)

    def test_bozuk_zip_reddedilir(self):
        y = self.yol('a.docx')
        with open(y, 'wb') as f:
            f.write(b'PK\x03\x04' + b'\x00' * 50)
        os.mkdir(self.yol('k'))
        with self.assertRaises(od.OfisHatasi) as h:
            od._kopyala_temizle(y, self.yol('k'))
        self.assertIn('bozuk', str(h.exception))

    def test_bozuk_deflate(self):
        # F: zlib.error da sade "bozuk" iletisine döner
        y = self.yol('a.docx')
        with zipfile.ZipFile(y, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('word/_rels/document.xml.rels', 'A' * 1000)
        b = bytearray(open(y, 'rb').read())
        b[30 + len('word/_rels/document.xml.rels')] = 0xff
        b[31 + len('word/_rels/document.xml.rels')] = 0xff
        open(y, 'wb').write(bytes(b))
        os.mkdir(self.yol('k'))
        with self.assertRaises(od.OfisHatasi) as h:
            od._kopyala_temizle(y, self.yol('k'))
        self.assertIn('bozuk', str(h.exception))

    def test_kapanmamis_etiketler_dogrusal(self):
        # A: binlerce kapanmamış etiket karesel süre almamalı
        import time
        y = self.yol('a.docm')
        with zipfile.ZipFile(y, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('word/_rels/document.xml.rels', '<Relationships><Relationship Id="a" Type="http://x/settings" '
                       'Target="settings.xml"/>' + '<Relationship Id="a">' * 50000)
            z.writestr('word/settings.xml', '<w:settings>' + '<w:updateFields>' * 50000 + '<w:mailMerge>' * 50000)
        bas = time.time()
        od._zip_temizle(y)
        self.assertLess(time.time() - bas, 2)
        self.assertLess(_bir_sure(lambda: od._ayar_temizle('<w:settings>' + '<w:attachedTemplate r:id="x">' * 50000,
                                                          {'x'})), 2)

    def test_yerel_sablon_kalir(self):
        y = self.yol('a.docx')
        _docx(y, ayar_rels=_sablon_rels('file:///C:/Users/a/Normal.dotm'))
        notlar, _ = od._zip_temizle(y)
        self.assertEqual(notlar, [])
        self.assertIn('Normal.dotm', _oku(y, 'word/_rels/settings.xml.rels'))
        self.assertIn('attachedTemplate', _oku(y, 'word/settings.xml'))

    def test_yerel_kopru_kalir(self):
        rels = (f'<Relationship Id="rId1" Type="{R}/hyperlink" Target="file:///C:/a.pdf" TargetMode="External"/>'
                f'<Relationship Id="rId2" Type="{R}/hyperlink" Target="file://192.0.2.1/s/a.pdf" TargetMode="External"/>')
        y = self.yol('a.docx')
        _docx(y, belge_rels=rels)
        yeni = _oku(y, 'word/_rels/document.xml.rels') if not od._zip_temizle(y)[0] else \
            _oku(y, 'word/_rels/document.xml.rels')
        self.assertIn('file:///C:/a.pdf', yeni)
        self.assertNotIn('192.0.2.1', yeni)

    def test_adres_mektup(self):
        # D: w:mailMerge settings'ten çıkar, veri kaynağı ilişkisi nötrlenir
        ayar = (f'<w:settings xmlns:w="{W}" xmlns:r="{R}"><w:mailMerge><w:mainDocumentType w:val="formLetters"/>'
                '<w:connectString w:val="Provider=x;Data Source=\\\\192.0.2.1\\s\\d.xlsx"/>'
                '<w:dataSource r:id="rId9"/></w:mailMerge><w:defaultTabStop w:val="708"/></w:settings>')
        y = self.yol('a.docx')
        _docx(y, ayar=ayar, ayar_rels='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
              f'relationships"><Relationship Id="rId9" Type="{R}/mailMergeSource" Target="file:////192.0.2.1/s/d.xlsx" '
              'TargetMode="External"/></Relationships>')
        notlar, _ = od._zip_temizle(y)
        self.assertNotIn('192.0.2.1', _oku(y, 'word/settings.xml') + _oku(y, 'word/_rels/settings.xml.rels'))
        self.assertIn('defaultTabStop', _oku(y, 'word/settings.xml'))
        self.assertTrue(any(od.NOT_BIRLESTIRME in n for n in notlar))

    def test_gomulu_parca(self):
        # E: altChunk RTF temizlenir; HTML parçadaki ağ yolu Windows'ta reddedilir, Mac'te geçer
        rels = (f'<Relationship Id="rId1" Type="{R}/aFChunk" Target="c1.rtf"/>'
                f'<Relationship Id="rId2" Type="{R}/aFChunk" Target="/word/c2.htm"/>')
        ek = {'word/c1.rtf': rb'{\rtf1{\*\template \\\\192.0.2.1\\t.dot}Parca}',
              'word/c2.htm': f'<html><img src="{UNC}"></html>'}
        y = self.yol('a.docx')
        _docx(y, belge_rels=rels, ek=ek)
        with mock.patch.object(od, '_windows', lambda: False):
            od._zip_temizle(y)
        self.assertNotIn(b'192.0.2.1', zipfile.ZipFile(y).read('word/c1.rtf'))
        self.assertIn(b'Parca', zipfile.ZipFile(y).read('word/c1.rtf'))
        with mock.patch.object(od, '_windows', lambda: True):
            with self.assertRaises(od._Riskli):
                od._zip_temizle(y)

    def test_sablon_belgeye_cevrilir(self):
        # L: .dotx/.dotm kopyası .docx olur; .dotm'nin makro bölümü bırakılır
        for uz, tur in (('.dotx', od._TUR_SABLON), ('.dotm', od._TUR_MAKRO_SABLON)):
            with self.subTest(uz=uz):
                y = self.yol('s' + uz)
                ct = ('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/'
                      '2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                      f'<Override PartName="/word/document.xml" ContentType="{tur}"/></Types>')
                rels = (f'<Relationship Id="rId1" Type="{R}/settings" Target="settings.xml"/>'
                        '<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                        'Target="vbaProject.bin"/>')
                with zipfile.ZipFile(y, 'w') as z:
                    z.writestr('[Content_Types].xml', ct)
                    z.writestr('word/document.xml', f'<w:document xmlns:w="{W}"/>')
                    z.writestr('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.'
                               'org/package/2006/relationships">' + rels + '</Relationships>')
                    z.writestr('word/vbaProject.bin', b'\x00' * 10)
                    z.writestr('word/_rels/vbaProject.bin.rels', '<Relationships/>')
                os.makedirs(self.yol('k'), exist_ok=True)
                kopya = od._kopyala_temizle(y, self.yol('k'))
                self.assertTrue(kopya.endswith('.docx'))
                with zipfile.ZipFile(kopya) as z:
                    ct2 = z.read('[Content_Types].xml').decode()
                    self.assertIn(od._TUR_BELGE, ct2)
                    self.assertNotIn('template', ct2.lower())
                    if uz == '.dotm':
                        self.assertNotIn('vbaProject', ct2)
                        self.assertNotIn('vbaProject', z.read('word/_rels/document.xml.rels').decode())
                        self.assertFalse(any('vbaproject' in n.lower() for n in z.namelist()))

    def test_glossary_ve_birden_cok_rels(self):
        y = self.yol('a.docx')
        _docx(y, ayar_rels=_sablon_rels(),
              ek={'word/glossary/_rels/document.xml.rels': _sablon_rels(kip='Internal').replace('attachedTemplate',
                                                                                                'frame')})
        od._zip_temizle(y)
        self.assertNotIn('192.0.2.1', _oku(y, 'word/glossary/_rels/document.xml.rels'))


RTF_SABLONLU = (rb'{\rtf1\ansi\deff0{\fonttbl{\f0 Times;}}'
                rb'{\*\template \\\\192.0.2.1\\x\\t.dotm{\*\ic {ic ice}\}kacisli\{}}'
                rb'{\info{\title Ba\'f0l\{k\}}}'
                rb'\pard Metin \{ayra\c\} devam\par'
                rb'{\field{\*\fldinst {\rtlch INCLUDE}{PICTURE "\\\\\\\\192.0.2.1\\\\a.png" \\d}}{\fldrslt {SONUC}}}'
                rb'{\field{\*\fldinst HYPERLINK "https://www.example.com/"}{\fldrslt bag}}'
                rb'{\shp{\*\shpinst{\sp{\sn pibName}{\sv \\\\192.0.2.1\\p.png}}{\sp{\sn pibFlags}{\sv 10}}}}'
                rb'{\object\objautlink\objupdate {\*\objclass Excel}{\result x}}'
                rb'}')


class RTF(Temel):
    def temizle(self, veri):
        y = self.yol('a.rtf')
        with open(y, 'wb') as f:
            f.write(veri)
        notlar = od._rtf_temizle(y)
        with open(y, 'rb') as f:
            return f.read(), notlar

    def test_sablon_alan_resim_ole(self):
        v, notlar = self.temizle(RTF_SABLONLU)
        self.assertNotIn(b'template', v)
        self.assertNotIn(b'192.0.2.1', v)
        self.assertNotIn(b'pibName', v)
        self.assertIn(b'pibFlags', v)
        self.assertIn(b'{\\fldrslt {SONUC}}', v)                # alanın görünen sonucu kalır
        self.assertIn(b'HYPERLINK "https://www.example.com/"', v)  # köprü kalır
        self.assertIn(b'\\objlink', v)
        self.assertNotIn(b'objautlink', v)
        self.assertNotIn(b'objupdate', v)
        self.assertIn(rb'Metin \{ayra\c\} devam', v)
        self.assertIn(rb'{\info{\title Ba\'f0l\{k\}}}', v)
        self.assertEqual(len(notlar), 3)

    def test_ayrac_dengesi(self):
        v, _ = self.temizle(RTF_SABLONLU)
        gruplar, _ = od._rtf_tara(v)
        self.assertTrue(all(g[1] <= len(v) for g in gruplar))
        self.assertFalse([g for g in gruplar if g[2] == 'template'])
        gruplar, _ = od._rtf_tara(RTF_SABLONLU)                  # yalnız iş görülecek gruplar kaydedilir
        self.assertEqual(sorted({g[2] for g in gruplar}), ['fldinst', 'sn', 'sp', 'sv', 'template'])

    def test_yildizsiz_ve_satir_sonlu_sablon(self):
        v, _ = self.temizle(b'{\\rtf1{\\*\r\n\\template http://192.0.2.1/t.dot}{\\template x}Metin}')
        self.assertEqual(v, b'{\\rtf1{\\template x}Metin}')        # yerel şablon (x) kalır

    def test_bin_icindeki_ayrac(self):
        # \bin verisindeki '}' grubu kapatmaz; ardından gelen şablon yine bulunur
        v, _ = self.temizle(b'{\\rtf1{\\*\\pict \\bin3 }}}}{\\*\\template \\\\\\\\192.0.2.1\\\\t.dot}Son}')
        self.assertNotIn(b'template', v)
        self.assertTrue(v.endswith(b'Son}'))

    def test_unicode_ile_gizlenmis_alan(self):
        v, notlar = self.temizle(b'{\\rtf1{\\field{\\*\\fldinst \\u73?NCLUDEPICTURE "http://192.0.2.1/a.png" \\\\d}{\\fldrslt R}}}')
        self.assertIn(b'{\\*\\fldinst }', v)
        self.assertTrue(notlar)

    def test_hex_ile_gizlenmis_alan(self):
        v, _ = self.temizle(b"{\\rtf1{\\field{\\*\\fldinst \\'49NCLUDETEXT \"\\\\\\\\192.0.2.1\\\\a\"}{\\fldrslt R}}}")
        self.assertNotIn(b'192.0.2.1', v)

    def test_temiz_rtf_degismez(self):
        veri = b'{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard Merhaba \\{ \\} \\\\ d\\u351?nya\\par}'
        v, notlar = self.temizle(veri)
        self.assertEqual(v, veri)
        self.assertEqual(notlar, [])

    def test_kapanmamis_grup(self):
        v, _ = self.temizle(b'{\\rtf1 Metin{\\*\\template \\\\\\\\192.0.2.1\\\\t.dot')
        self.assertNotIn(b'template', v)

    def test_yerel_hedefler_kalir(self):
        veri = (b'{\\rtf1{\\*\\template C:\\\\Users\\\\a\\\\Normal.dotm}'
                b'{\\field{\\*\\fldinst INCLUDEPICTURE "C:\\\\\\\\resim\\\\\\\\a.png"}{\\fldrslt R}}'
                b'{\\shp{\\*\\shpinst{\\sp{\\sn pibName}{\\sv C:\\\\a.png}}}}}')
        v, notlar = self.temizle(veri)
        self.assertEqual(v, veri)
        self.assertEqual(notlar, [])

    def test_adres_mektup_ve_dde(self):
        v, notlar = self.temizle(b'{\\rtf1{\\*\\mailmerge\\mmmaintypeletters{\\*\\mmconnectstr Data Source='
                                 b'\\\\\\\\192.0.2.1\\\\s\\\\d.xlsx}}{\\field{\\*\\fldinst DDEAUTO c:\\\\x.exe}'
                                 b'{\\fldrslt R}}x}')
        self.assertNotIn(b'192.0.2.1', v)
        self.assertNotIn(b'DDEAUTO', v)
        self.assertNotIn(b'mailmerge', v)
        self.assertTrue(v.endswith(b'{\\fldrslt R}}x}'))

    def test_kacisli_template_metni(self):
        # I: düz metindeki "\\template" denetim sözcüğü değildir; ham denetim de onu saymaz
        veri = b'{\\rtf1 Komut: \\\\template ve \\\\include \\\\\\\\192.0.2.1 yazilir.\\par}'
        v, notlar = self.temizle(veri)
        self.assertEqual(v, veri)
        self.assertIsNone(od._RTF_HAM_SOZ.search(veri))
        self.assertIsNotNone(od._RTF_HAM_SOZ.search(b'{\\rtf1{\\*\\template x}}'))

    def test_tarayici_duserse(self):
        # I: tarayıcı düşerse Mac'te olduğu gibi geçer; Windows'ta yalnız gerçek şablon + ağ izi varsa reddedilir
        temiz = b'{\\rtf1 Merhaba\\par}'
        riskli = b'{\\rtf1{\\*\\template \\\\\\\\192.0.2.1\\\\t.dot}}'
        with mock.patch.object(od, '_rtf_duzeltmeler', side_effect=MemoryError):
            with mock.patch.object(od, '_windows', lambda: False):
                self.assertEqual(od._rtf_bayt_temizle(riskli), (riskli, []))
            with mock.patch.object(od, '_windows', lambda: True):
                self.assertEqual(od._rtf_bayt_temizle(temiz), (temiz, []))
                with self.assertRaises(od._Temizlenemez):
                    od._rtf_bayt_temizle(riskli)

    def test_doc_adli_rtf_icerikten_taninir(self):
        y = self.yol('kaynak.doc')
        with open(y, 'wb') as f:
            f.write(RTF_SABLONLU)
        os.mkdir(self.yol('k'))
        kopya = od._kopyala_temizle(y, self.yol('k'))
        with open(kopya, 'rb') as f:
            self.assertNotIn(b'192.0.2.1', f.read())
        with open(y, 'rb') as f:
            self.assertEqual(f.read(), RTF_SABLONLU)             # kullanıcının dosyası aynen


class ODT(Temel):
    def test_sablon_ve_bagli_resim(self):
        y = self.yol('a.odt')
        x = 'xmlns:xlink="http://www.w3.org/1999/xlink"'
        with zipfile.ZipFile(y, 'w') as z:
            z.writestr('mimetype', 'application/vnd.oasis.opendocument.text', compress_type=zipfile.ZIP_STORED)
            z.writestr('META-INF/manifest.xml', '<manifest/>')
            z.writestr('meta.xml', f'<office:document-meta xmlns:office="urn:o" xmlns:meta="urn:m" {x}><office:meta>'
                       f'<meta:template xlink:href="{UNC}" xlink:type="simple"/></office:meta></office:document-meta>')
            z.writestr('content.xml', f'<office:document-content xmlns:office="urn:o" xmlns:draw="urn:d" '
                       f'xmlns:text="urn:t" {x}><draw:image xlink:href="http://192.0.2.1/a.png"/>'
                       '<draw:image xlink:href="Pictures/ic.png"/>'
                       '<text:a xlink:href="https://www.example.com/">bag</text:a>'
                       '<table:table-cell xmlns:table="urn:tb" table:formula="of:=SUM([.A1])"/>'
                       '</office:document-content>', compress_type=zipfile.ZIP_DEFLATED)
        od._zip_temizle(y)
        with zipfile.ZipFile(y) as z:
            self.assertEqual(z.infolist()[0].filename, 'mimetype')
            self.assertEqual(z.infolist()[0].compress_type, zipfile.ZIP_STORED)
            icerik = z.read('content.xml').decode()
            meta = z.read('meta.xml').decode()
        self.assertNotIn('192.0.2.1', icerik + meta)
        self.assertIn('Pictures/ic.png', icerik)
        self.assertIn('https://www.example.com/', icerik)
        self.assertIn('of:=SUM([.A1])', icerik)

    def test_manifest_doctype_ve_parola(self):
        # C: OOo 2/3 manifest'indeki dış DTD bildirimi sorun değil; F: şifreli ODT parola iletisi verir
        for sifreli in (False, True):
            y = self.yol(f'b{int(sifreli)}.odt')
            with zipfile.ZipFile(y, 'w') as z:
                z.writestr('mimetype', 'application/vnd.oasis.opendocument.text')
                z.writestr('content.xml', os.urandom(300) if sifreli else '<office:document-content '
                           'xmlns:office="urn:o"/>')
                z.writestr('META-INF/manifest.xml', '<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE manifest:manifest '
                           'PUBLIC "-//OpenOffice.org//DTD Manifest 1.0//EN" "Manifest.dtd">\n<manifest:manifest '
                           'xmlns:manifest="urn:m"><manifest:file-entry manifest:full-path="content.xml">' +
                           ('<manifest:encryption-data/>' if sifreli else '') +
                           '</manifest:file-entry></manifest:manifest>')
            k = self.yol(f'k{int(sifreli)}')
            os.mkdir(k)
            with mock.patch.object(od, '_windows', lambda: True):
                if sifreli:
                    with self.assertRaises(od.OfisHatasi) as h:
                        od._kopyala_temizle(y, k)
                    self.assertIn('parola', str(h.exception))
                else:
                    self.assertTrue(od._kopyala_temizle(y, k).endswith('.odt'))


class Diger(Temel):
    def dene(self, metin, kodlama='utf-8', windows=True):
        y = self.yol('a.doc')
        with open(y, 'wb') as f:
            f.write(metin.encode(kodlama))
        os.makedirs(self.yol('k'), exist_ok=True)
        with mock.patch.object(od, '_windows', lambda: windows):
            return od._kopyala_temizle(y, self.yol('k'))

    def test_mac_te_reddedilmez(self):
        self.assertTrue(self.dene('<html><img src="\\\\192.0.2.1\\a.png"></html>', windows=False))

    def test_yanlis_alarmlar(self):
        # B: MHT'nin Content-Location'ı, betikteki kaçışlı yerel yol, düz metindeki \\sunucu,
        # web'den yapıştırılmış resmin http INCLUDEPICTURE alanı, yerel file:/// resim
        for metin in ('MIME-Version: 1.0\nContent-Type: multipart/related; boundary="b"\n\n--b\n'
                      'Content-Location: file:///C:/0B6B/belge.htm\nContent-Transfer-Encoding: quoted-printable\n\n'
                      '<html><body><p class=3DMsoNormal>Merhaba</p></body></html>\n--b--',
                      '<html><script>var p="C:\\\\Users\\\\ali";</script><body>a</body></html>',
                      'Dosya \\\\srv\\paylasim\\ klasorunde',
                      '<html><!--[if supportFields]><span>INCLUDEPICTURE &quot;https://ex.com/a.png&quot; '
                      '\\* MERGEFORMATINET</span><![endif]--></html>',
                      '<html><img src="file:///C:/Users/a/resim.png"><a href="\\\\srv\\x">bag</a></html>'):
            with self.subTest(metin=metin[:40]):
                self.assertTrue(self.dene(metin))

    def test_riskli_ornekler(self):
        for metin in ('<html><img src="file://192.0.2.1/s/a.png"></html>',
                      '<html><link rel=stylesheet href="\\\\192.0.2.1\\s.css"></html>',
                      '<html>INCLUDEPICTURE &quot;\\\\\\\\192.0.2.1\\\\a.png&quot; \\d</html>',
                      '<?xml version="1.0"?><w:wordDocument xmlns:w="urn:w"><w:docPr><w:attachedTemplate '
                      'w:val="http://192.0.2.1/t.dot"/></w:docPr></w:wordDocument>',
                      '<html><xml><w:MailMerge><w:ConnectString>Data Source=\\\\192.0.2.1\\d.xlsx</w:ConnectString>'
                      '</w:MailMerge></xml></html>'):
            with self.subTest(metin=metin[:50]):
                with self.assertRaises(od.OfisHatasi):
                    self.dene(metin)

    def test_html_unc_resim_reddedilir(self):
        with self.assertRaises(od.OfisHatasi) as h:
            self.dene('<html><body><img src="\\\\192.0.2.1\\a.png"></body></html>')
        self.assertIn('bağlantı içeriyor', str(h.exception))

    def test_word2003_xml_sablon_reddedilir(self):
        with self.assertRaises(od.OfisHatasi):
            self.dene(f'<?xml version="1.0"?><w:wordDocument xmlns:w="urn:w"><w:docPr><w:attachedTemplate '
                      f'w:val="{UNC}"/></w:docPr></w:wordDocument>', 'utf-16')

    def test_duz_html_gecer(self):
        self.assertTrue(self.dene('<html><body><p>Merhaba</p><a href="https://www.example.com/">bag</a>'
                                  '</body></html>'))


class Akis(Temel):
    """docx_yap: program her zaman temizlenmiş kopyayı açar."""

    def test_windows_kopya_acar(self):
        y = self.yol('Dilekçe örneği.dotx')
        _docx(y, ayar_rels=_sablon_rels())
        with open(y, 'rb') as f:
            once = f.read()
        gorulen = {}

        def sahte(cmd, env=None, kodlama=None):
            gorulen['cmd'], gorulen['kaynak'] = cmd, env['UDF_KAYNAK']
            with open(env['UDF_KAYNAK'], 'rb') as f:
                gorulen['veri'] = f.read()
            _docx(env['UDF_HEDEF'])
            return 0, ''

        with mock.patch.object(od.sys, 'platform', 'win32'), mock.patch.object(od.os, 'name', 'nt'), \
                mock.patch.object(od, '_calistir', sahte), mock.patch.object(od, '_libreoffice', lambda: None), \
                mock.patch.object(od, '_powershell', lambda: 'powershell'):
            ad = od.docx_yap(y, self.yol('cikti.docx'))
        self.assertEqual(ad, 'Microsoft Word')
        self.assertNotEqual(os.path.normcase(gorulen['kaynak']), os.path.normcase(os.path.abspath(y)))
        self.assertTrue(os.path.basename(gorulen['kaynak']).startswith('udf-cevirici-'))
        self.assertTrue(gorulen['kaynak'].endswith('.dotx'))      # içerik türü şablon değil: uzantı kalır
        self.assertFalse(os.path.exists(gorulen['kaynak']))   # geçici klasör silindi
        with zipfile.ZipFile(io.BytesIO(gorulen['veri'])) as z:
            self.assertNotIn(b'192.0.2.1', z.read('word/_rels/settings.xml.rels'))
        with open(y, 'rb') as f:
            self.assertEqual(f.read(), once)
        betik = gorulen['cmd'][-1]
        self.assertIn('UpdateLinksAtOpen', betik)
        self.assertIn('AutomationSecurity = 3', betik)
        self.assertNotIn('"', betik)
        self.assertIn('UDF_ACMA_YEDEK', betik)
        self.assertTrue(all(ord(c) < 128 for c in betik))
        self.assertTrue(zipfile.is_zipfile(self.yol('cikti.docx')))

    def test_windows_docx_izin_cikti_kaynakla_carpismaz(self):
        y = self.yol('a.docx')
        _docx(y)

        def sahte(cmd, env=None, kodlama=None):
            self.assertNotEqual(env['UDF_KAYNAK'], env['UDF_HEDEF'])
            _docx(env['UDF_HEDEF'])
            return 0, ''

        with mock.patch.object(od.sys, 'platform', 'win32'), mock.patch.object(od.os, 'name', 'nt'), \
                mock.patch.object(od, '_calistir', sahte), mock.patch.object(od, '_libreoffice', lambda: None):
            od.docx_yap(y, self.yol('cikti.docx'), docx_izin=True)

    def test_windows_reddedilen_belge_word_e_gitmez(self):
        y = self.yol('a.doc')
        with open(y, 'w') as f:
            f.write('<html><img src="\\\\192.0.2.1\\a.png"></html>')
        cagri = mock.Mock(return_value=(0, ''))
        with mock.patch.object(od.sys, 'platform', 'win32'), mock.patch.object(od.os, 'name', 'nt'), \
                mock.patch.object(od, '_calistir', cagri), mock.patch.object(od, '_libreoffice', lambda: None):
            with self.assertRaises(od.OfisHatasi):
                od.docx_yap(y, self.yol('cikti.docx'))
        cagri.assert_not_called()

    def test_mac_temiz_kopyayi_verir(self):
        y = self.yol('a.rtf')
        with open(y, 'wb') as f:
            f.write(RTF_SABLONLU)
        gorulen = {}

        def sahte_mac(kaynak, bundle, betik):
            with open(kaynak, 'rb') as f:
                gorulen['veri'] = f.read()
            gorulen['kaynak'] = kaynak
            return b'PK\x03\x04sahte', None

        with mock.patch.object(od.sys, 'platform', 'darwin'), mock.patch.object(od.os, 'name', 'posix'), \
                mock.patch.object(od, '_mac_uygulama_var', lambda b: b == od.WORD_MAC), \
                mock.patch.object(od, '_mac', sahte_mac):
            od.docx_yap(y, self.yol('cikti.docx'))
        self.assertNotEqual(gorulen['kaynak'], y)
        self.assertNotIn(b'192.0.2.1', gorulen['veri'])

    @unittest.skipUnless(shutil.which('textutil'), 'textutil yok (yalnız macOS)')
    def test_ikili_dot_bayragi(self):
        # L: ikili .dot'un fDot bayrağı kopyada silinir; Mac'te kopya .doc olur
        import struct
        import subprocess
        txt = self.yol('a.txt')
        with open(txt, 'w') as f:
            f.write('Deneme')
        doc = self.yol('a.doc')
        subprocess.run(['textutil', '-convert', 'doc', txt, '-output', doc], check=True)
        v = bytearray(open(doc, 'rb').read())
        fib = next(o for o in range(512, len(v), 512) if v[o:o + 2] == b'\xec\xa5')
        struct.pack_into('<H', v, fib + 0x0A, struct.unpack_from('<H', v, fib + 0x0A)[0] | 1)
        dot = self.yol('a.dot')
        open(dot, 'wb').write(bytes(v))
        os.mkdir(self.yol('k'))
        with mock.patch.object(od.sys, 'platform', 'darwin'):
            kopya = od._kopyala_temizle(dot, self.yol('k'))
        self.assertTrue(kopya.endswith('.doc'))
        self.assertEqual(open(kopya, 'rb').read(), open(doc, 'rb').read())
        self.assertIsNone(od._dot_bayragini_kaldir(kopya))       # artık şablon değil
        self.assertEqual(open(dot, 'rb').read(), bytes(v))        # kullanıcının dosyası aynen

    def test_okunamayan_dot_mac_te_acik_hata(self):
        y = self.yol('a.dot')
        open(y, 'wb').write(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + b'\x00' * 600)
        os.mkdir(self.yol('k'))
        with mock.patch.object(od.sys, 'platform', 'darwin'):
            with self.assertRaises(od.OfisHatasi) as h:
                od._kopyala_temizle(y, self.yol('k'))
        self.assertIn('.dot', str(h.exception))

    def test_ole_dokunulmadan_gecer(self):
        y = self.yol('a.doc')
        veri = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + b'\x00' * 600
        with open(y, 'wb') as f:
            f.write(veri)
        os.mkdir(self.yol('k'))
        kopya = od._kopyala_temizle(y, self.yol('k'))
        with open(kopya, 'rb') as f:
            self.assertEqual(f.read(), veri)


# ---- İkili .doc: en küçük bileşik dosya (CFB v3, 512 baytlık sektör) + FIB + SttbfAssoc'lu tablo akışı
def _cfb_yap(akislar):
    """akislar: [(ad, bayt)]. 4096 bayt ve üstü düz sektörlere, kısası mini akışa konur."""
    import struct
    ss, SON, FATS, BOS = 512, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    fat = [FATS, SON, SON]                         # 0: FAT, 1: mini FAT, 2: dizin
    veri, mini = [], b''
    girdiler = []
    for ad, b in akislar:
        if len(b) >= 4096:
            bas = len(fat)
            n = (len(b) + ss - 1) // ss
            fat += [bas + k + 1 for k in range(n - 1)] + [SON]
            veri.append(b.ljust(n * ss, b'\x00'))
            girdiler.append((ad, bas, len(b)))
        else:
            bas = len(mini) // 64
            mini += b.ljust((len(b) + 63) // 64 * 64, b'\x00')
            girdiler.append((ad, bas, len(b)))
    mini_sayisi = len(mini) // 64
    minifat = [k + 1 for k in range(mini_sayisi - 1)] + [SON] if mini_sayisi else []
    # Her mini akış kendi zincirinde: birden çok mini akış varsa zincirleri ayır
    k = 0
    for ad, b in akislar:
        if len(b) < 4096:
            n = (len(b) + 63) // 64
            for j in range(n):
                minifat[k + j] = k + j + 1 if j < n - 1 else SON
            k += n
    kok_bas = len(fat) if mini else SON
    if mini:
        n = (len(mini) + ss - 1) // ss
        fat += [kok_bas + j + 1 for j in range(n - 1)] + [SON]
        veri.append(mini.ljust(n * ss, b'\x00'))
    fat += [BOS] * (128 - len(fat))
    assert len(fat) == 128

    def girdi(ad, tur, bas, boy, cocuk=BOS, sag=BOS):
        a = (ad + '\x00').encode('utf-16-le')
        e = bytearray(128)
        e[:len(a)] = a
        struct.pack_into('<HBB', e, 0x40, len(a), tur, 1)
        struct.pack_into('<III', e, 0x44, BOS, sag, cocuk)
        struct.pack_into('<II', e, 0x74, bas, boy)
        return bytes(e)
    dizin = girdi('Root Entry', 5, kok_bas, len(mini), cocuk=1)
    for k, (ad, bas, boy) in enumerate(girdiler):
        dizin += girdi(ad, 2, bas, boy, sag=k + 2 if k + 1 < len(girdiler) else BOS)
    dizin = dizin.ljust(ss, b'\x00')
    h = bytearray(512)
    h[:8] = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
    struct.pack_into('<HHHHH', h, 0x18, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into('<IIIIIIII', h, 0x2C, 1, 2, 0, 4096, 1, 1, SON, 0)
    difat = [0] + [BOS] * 108
    struct.pack_into('<109I', h, 0x4C, *difat)
    mf = struct.pack('<%dI' % len(minifat), *minifat) if minifat else b''
    return (bytes(h) + struct.pack('<128I', *fat) + mf.ljust(ss, b'\xff') + dizin + b''.join(veri))


def _sttb(dizgiler):
    import struct
    b = b'\xff\xff' + struct.pack('<HH', len(dizgiler), 0)
    for d in dizgiler:
        b += struct.pack('<H', len(d)) + d.encode('utf-16-le')
    return b


def _doc_yap(sablon='', veri_kaynagi='', tablo_boy=0, sifreli=False, bozuk=False):
    import struct
    dizgiler = [''] * 18
    dizgiler[1], dizgiler[6], dizgiler[8] = sablon, 'Yazar', veri_kaynagi
    sttb = _sttb(dizgiler)
    if bozuk:
        sttb = sttb[:2] + struct.pack('<H', 500) + sttb[4:]
    on = b'\x00' * max(16, tablo_boy - len(sttb))
    tablo = on + sttb
    fib = bytearray(4096)
    struct.pack_into('<HH', fib, 0, 0xA5EC, 0xC1)
    struct.pack_into('<H', fib, 0x0A, 0x0200 | (0x0100 if sifreli else 0))   # fWhichTblStm = 1Table
    struct.pack_into('<H', fib, 32, 14)
    struct.pack_into('<H', fib, 62, 22)
    struct.pack_into('<H', fib, 152, 93)
    struct.pack_into('<II', fib, 154 + 32 * 8, len(on), len(sttb))
    return _cfb_yap([('WordDocument', bytes(fib)), ('1Table', tablo)])


class IkiliDoc(Temel):
    def yaz(self, veri, ad='a.doc'):
        y = self.yol(ad)
        with open(y, 'wb') as f:
            f.write(veri)
        return y

    def test_sablon_duz_ve_mini_akista(self):
        for tablo_boy in (5000, 0):                # 5000: düz sektörler; 0: 4096'dan kısa -> mini akış
            with self.subTest(tablo_boy=tablo_boy):
                veri = _doc_yap(sablon=UNC, tablo_boy=tablo_boy)
                y = self.yaz(veri)
                with open(y, 'rb') as f:
                    c = od._Cfb(f)
                    self.assertEqual(c.birimler('1Table')[1], 512 if tablo_boy else 64)
                notlar = od._doc_iliskili_temizle(y)
                self.assertEqual(len(notlar), 1)
                self.assertIn(od.NOT_SABLON, notlar[0])
                yeni = open(y, 'rb').read()
                self.assertEqual(len(yeni), len(veri))
                self.assertNotIn(UNC.encode('utf-16-le'), yeni)
                self.assertIn(od._notr_ad(len(UNC)).encode('utf-16-le'), yeni)
                self.assertIn('Yazar'.encode('utf-16-le'), yeni)            # diğer dizgiler yerinde
                farkli = [i for i in range(len(veri)) if veri[i] != yeni[i]]
                self.assertLessEqual(farkli[-1] - farkli[0], len(UNC) * 2)   # yalnız dizginin baytları
                self.assertEqual(od._doc_iliskili_temizle(y), [])            # ikinci geçişte iş yok

    def test_yerel_sablon_kalir(self):
        veri = _doc_yap(sablon='C:\\Users\\a\\Normal.dotm', tablo_boy=5000)
        y = self.yaz(veri)
        self.assertEqual(od._doc_iliskili_temizle(y), [])
        self.assertEqual(open(y, 'rb').read(), veri)

    def test_http_sablon_ve_veri_kaynagi(self):
        veri = _doc_yap(sablon='http://192.0.2.1/t.dot', veri_kaynagi='\\\\192.0.2.1\\s\\d.xlsx')
        y = self.yaz(veri)
        notlar = od._doc_iliskili_temizle(y)
        self.assertEqual(len(notlar), 2)
        self.assertNotIn('192.0.2.1'.encode('utf-16-le'), open(y, 'rb').read())

    def test_bozuk_sttb(self):
        y = self.yaz(_doc_yap(sablon=UNC, bozuk=True))
        with self.assertRaises(od._Temizlenemez):
            od._doc_iliskili_temizle(y)
        y = self.yaz(_doc_yap(sablon='C:\\a.dot', bozuk=True), 'b.doc')
        self.assertEqual(od._doc_iliskili_temizle(y), [])

    def test_sifreli_ve_cfb_olmayan(self):
        veri = _doc_yap(sablon=UNC, sifreli=True)
        y = self.yaz(veri)
        self.assertEqual(od._doc_iliskili_temizle(y), [])
        self.assertEqual(open(y, 'rb').read(), veri)
        y = self.yaz(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + b'\x00' * 600, 'c.doc')
        self.assertEqual(od._doc_iliskili_temizle(y), [])

    def test_kopya_akisi(self):
        # Kopya temizlenir, kullanıcının dosyası aynen kalır; bozuk SttbfAssoc + ağ yolu yalnız Windows'ta reddedilir
        veri = _doc_yap(sablon=UNC, tablo_boy=5000)
        y = self.yaz(veri)
        os.mkdir(self.yol('k'))
        kopya = od._kopyala_temizle(y, self.yol('k'))
        self.assertNotIn(UNC.encode('utf-16-le'), open(kopya, 'rb').read())
        self.assertEqual(open(y, 'rb').read(), veri)
        self.assertTrue(any(od.NOT_SABLON in n for n in od.son_temizlik))
        y = self.yaz(_doc_yap(sablon=UNC, bozuk=True), 'b.doc')
        with mock.patch.object(od, '_windows', lambda: True):
            with self.assertRaises(od.OfisHatasi):
                od._kopyala_temizle(y, self.yol('k'))
        with mock.patch.object(od, '_windows', lambda: False):
            self.assertTrue(od._kopyala_temizle(y, self.yol('k')))

    def test_cikti_docx_teki_notr_sablon_silinir(self):
        y = self.yol('c.docx')
        _docx(y, ayar_rels=_sablon_rels(hedef='udf-cevirici-kaldir'))
        od._zip_temizle(y)
        self.assertNotIn('attachedTemplate', _oku(y, 'word/_rels/settings.xml.rels'))
        self.assertNotIn('attachedTemplate', _oku(y, 'word/settings.xml'))


class Yardimcilar(unittest.TestCase):
    def test_uzak(self):
        for s in ('\\\\h\\s', '//h/s', 'http://x', 'HTTPS://x', 'file://h/x', 'file:////h/x', 'file:\\\\h\\x',
                  ' \t\\\\h', 'mhtml:x', '\\/h', '\\\\?\\UNC\\h\\s'):
            self.assertTrue(od._uzak(s), s)
        for s in ('media/a.png', '../a.png', 'C:\\a.dot', 'data:image/png;base64,AA', '', 'Pictures/x.png',
                  'file:///c:/x', 'file://localhost/c:/x', '\\\\?\\C:\\x', '\\\\.\\pipe'):
            self.assertFalse(od._uzak(s), s)
        self.assertFalse(od._ag_yolu('https://x'))
        self.assertTrue(od._ag_yolu('file://192.0.2.1/s'))

    def test_ps_yedek_isareti_ayiklanir(self):
        def sahte(cmd, env=None, kodlama=None):
            return 1, 'UDF_ACMA_YEDEK\nAsil hata satiri'
        with mock.patch.object(od, '_calistir', sahte):
            d = tempfile.mkdtemp()
            try:
                self.assertEqual(od._windows_word('x.doc', d), (None, 'Asil hata satiri'))
            finally:
                shutil.rmtree(d)


if __name__ == '__main__':
    unittest.main(verbosity=1)
