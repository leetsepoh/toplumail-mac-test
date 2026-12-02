// =====================================================================
//  TopluMail - GERCEK macOS (JXA) uzerinde uctan uca test
//  Diyaloglar ve Outlook taklit edilir; geri kalan HER SEY gercek:
//  ObjC kopru, doShellScript, unzip, iconv, NSData base64, printf ile
//  gunluge ekleme, Belgeler klasoru, JavaScriptCore regex/locale.
//  Kullanim: osascript -l JavaScript jxa_test.js <Resources> <fixtures>
// =====================================================================
ObjC.import('Foundation');

var SONUCLAR = [];
function gecti(ad) { SONUCLAR.push('GECTI  ' + ad); console.log('GECTI  ' + ad); }
function dogrula(kosul, mesajMetni) { if (!kosul) throw new Error('DOGRULAMA HATASI: ' + mesajMetni); }

function run(argv) {
  var R = argv[0], FIX = argv[1];
  var appX = Application.currentApplication(); appX.includeStandardAdditions = true;
  function okuX(p) { var s = $.NSString.stringWithContentsOfFileEncodingError(p, $.NSUTF8StringEncoding, $()); return ObjC.unwrap(s); }
  // main.js'yi gercek JXA'da yukle (run() fonksiyonu cagrilmaz)
  (0, eval)(okuX(R + '/main.js'));
  RES = R;
  (0, eval)(oku(RES + '/core.js'));
  dogrula(typeof TM === 'object' && TM.SURUM, 'core.js yuklenemedi');
  gecti('main.js + core.js gercek JavaScriptCore ile yuklendi (' + TM.SURUM + ')');

  // ---------- Temiz baslangic ----------
  var hedefVeri = ObjC.unwrap($.NSProcessInfo.processInfo.environment.objectForKey('TOPLUMAIL_VERI'));
  dogrula(hedefVeri, 'TOPLUMAIL_VERI tanimli degil');
  sh('/bin/rm -rf ' + q(hedefVeri));
  console.log('Veri klasoru: ' + hedefVeri);

  // ---------- 1) Ilk calisma: Veriler kopyalanir, yazilabilir ----------
  var ilk = veriHazirla();
  ayarlariYukle();
  dogrula(ilk === true, 'ilk calisma algilanmadi');
  var dosyalar = listeDosyalari();
  dogrula(dosyalar.indexOf('liste_test.xlsx') >= 0 && dosyalar.indexOf('liste_test_1254.csv') >= 0, 'Veriler kopyalanmadi: ' + dosyalar);
  sh('/bin/test -w ' + q(LOG) + ' && /bin/test -w ' + q(VERI + '/liste_test.xlsx'));
  gecti('Ilk acilis: Belgeler/TopluMail olustu, listeler + gunluk kopyalandi ve yazilabilir');

  // ---------- 2) Excel okuma (gercek unzip) ----------
  var sayfalar = xlsxOku(VERI + '/liste_test.xlsx');
  dogrula(sayfalar.length === 2 && sayfalar[0].ad === 'Grup1' && sayfalar[1].ad === 'Grup 2', 'sayfalar: ' + JSON.stringify(sayfalar.map(function (s) { return s.ad; })));
  dogrula(sayfalar[0].kisiler.length === 3, 'Grup1 kisi sayisi ' + sayfalar[0].kisiler.length + ' (bos satir atlanmali)');
  var e0 = TM.etiketler(sayfalar[0].kisiler[0], AYAR);
  dogrula(e0.ADSOYAD === 'İLKNUR ĞÜNEŞ' && e0.SIRKET === 'Şık Çelik Ürün A.Ş.' && e0.UNVAN === 'Genel Müdür', JSON.stringify(e0));
  dogrula(TM.etiketler(sayfalar[0].kisiler[2], AYAR).ADSOYAD === '12345', 'sayi hucresi');
  var e3 = TM.etiketler(sayfalar[1].kisiler[0], AYAR);
  dogrula(e3.ADSOYAD === 'Çağrı Öztürk' && e3.SIRKET === 'İzmir Döküm', JSON.stringify(e3));
  gecti('Excel: 2 sayfa, bos satir atlandi, Turkce karakterler, sayi hucresi, Ad+Soyad birlesimi');

  // ---------- 3) CSV Windows-1254 (gercek iconv) ----------
  var csv = csvOku(VERI + '/liste_test_1254.csv');
  dogrula(csv.length === 1 && TM.etiketler(csv[0], AYAR).ADSOYAD === 'Gökçe Işık Şahin', JSON.stringify(csv));
  gecti('CSV: Windows-1254 kodlamasi iconv ile dogru cozuldu');

  // ---------- 4) JavaScriptCore: Turkce buyuk/kucuk harf, \\p{L} ----------
  dogrula(TM.duzgunIsim('İLKNUR ĞÜNEŞ IŞIK-ÇAĞ') === 'İlknur Ğüneş Işık-Çağ', TM.duzgunIsim('İLKNUR ĞÜNEŞ IŞIK-ÇAĞ'));
  gecti('Isim duzeltme (tr-TR locale) gercek JavaScriptCore ile dogru');

  // ---------- Sahte Outlook ----------
  var O = { sayac: 500, secili: ['1'], ilet: true, gonderilen: [], silinen: 0, mesajlar: {} };
  var PNG = FIX + '/logo.png';
  O.mesajlar['1'] = { id: '1', sinif: 'gelen', konu: 'Test Şablon Konusu', kat: [], klasor: ['3', 'Gelen Kutusu'],
    govde: '<html><body><p><span>Sayın [</span><span>Name]</span>,</p><p>[Company] / [Title] / 100$ [1]</p>' +
      '<img src="cid:image001.png@01DC0000.11111111"><img src="https://example.com/x.png"></body></html>',
    kaynak: '', ekler: [{ ad: 'image001.png', yol: PNG }, { ad: 'Broşür Ş.pdf', yol: FIX + '/brosur.pdf' }, { ad: 'oledata.mso', yol: FIX + '/brosur.pdf' }] };
  O.mesajlar['2'] = { id: '2', sinif: 'giden', konu: 'Benim taslağım', kat: ['Kişisel'], klasor: ['7', 'Drafts'], govde: 'x', ekler: [], alici: ['a@b.c'] };
  betik = function (dosya, a) {
    if (dosya === 'outlook_ilet.applescript') {
      if (!O.ilet) return 'HATA|-10000|forward yok';
      var t = O.mesajlar[a[0]], id = String(O.sayac++);
      O.mesajlar[id] = { id: id, sinif: 'giden', konu: 'FW: ' + t.konu, kat: [], klasor: ['7', 'Drafts'], alici: [a[1]],
        govde: '<div>From: x</div>' + t.govde.replace(/cid:/g, 'cid:FW-'), ekler: t.ekler.slice() };
      return 'OK|' + id;
    }
    var k = a[0], m;
    if (k === 'durum') return 'OK|16.99|' + O.secili.length;
    if (k === 'goster') return 'OK';
    if (k === 'sablon') {
      if (!O.secili.length) return 'SECIM_YOK';
      m = O.mesajlar[O.secili[0]];
      yaz(a[1] + '/konu.txt', m.konu); yaz(a[1] + '/govde.html', m.govde); yaz(a[1] + '/kaynak.eml', m.kaynak || '');
      var bilgi = '';
      m.ekler.forEach(function (e, i) {
        var d = a[1] + '/ekler/' + (i + 1); dizin(d); sh('/bin/cp ' + q(e.yol) + ' ' + q(d + '/' + e.ad));
        bilgi += (i + 1) + '\t' + e.ad + '\t' + d + '/' + e.ad + '\tOK\n';
      });
      yaz(a[1] + '/ekler.txt', bilgi);
      return 'OK|' + m.id + '|' + m.ekler.length + '|' + m.sinif;
    }
    if (k === 'taslak') {
      var id2 = String(O.sayac++);
      var ekl = (oku(a[1] + '/ekler.txt') || '').split('\n').filter(function (x) { return x; }).map(function (p) { return { ad: p.split('/').pop(), yol: p }; });
      ekl.forEach(function (e) { sh('/bin/test -r ' + q(e.yol)); });
      O.mesajlar[id2] = { id: id2, sinif: 'giden', konu: oku(a[1] + '/konu.txt'), govde: oku(a[1] + '/govde.html'), alici: [oku(a[1] + '/adres.txt')],
        kat: [oku(a[1] + '/kategori.txt')], klasor: ['7', 'Drafts'], ekler: ekl };
      return 'OK|' + id2 + '|7|Drafts';
    }
    if (k === 'icerik') { m = O.mesajlar[a[1]]; yaz(a[2], m.govde); return 'OK|' + m.ekler.length; }
    if (k === 'guncelle') {
      m = O.mesajlar[a[1]]; m.konu = oku(a[2] + '/konu.txt'); m.govde = oku(a[2] + '/govde.html');
      var atla = (oku(a[2] + '/atla.txt') || '').split('\n');
      m.ekler = m.ekler.filter(function (e) { return atla.indexOf(e.ad) < 0; });
      var kat = oku(a[2] + '/kategori.txt'); if (m.kat.indexOf(kat) < 0) m.kat.push(kat);
      return 'OK|' + m.id + '|7|Drafts';
    }
    if (k === 'bilgiToplu') {
      var s = '';
      (oku(a[1]) || '').split('\n').filter(function (x) { return x; }).forEach(function (id) {
        var mm = O.mesajlar[id];
        if (!mm || mm.silindi || mm.gitti) { s += id + '\tYOK\t\t\t\t0\t-1728\n'; return; }
        s += id + '\tVAR\t' + mm.alici.join(';') + ';\t' + mm.klasor[0] + '\t' + mm.klasor[1] + '\t' + (mm.kat.indexOf(a[2]) >= 0 ? '1' : '0') + '\t' + mm.konu + '\n';
      });
      yaz(a[3], s); return 'OK';
    }
    if (k === 'gonder') {
      m = O.mesajlar[a[1]];
      if (m.kat.indexOf(a[2]) < 0) return 'HATA|DAMGA_YOK|yok';
      if (a[3] && m.klasor[0] !== a[3]) return 'HATA|KLASOR|x';
      m.kat = m.kat.filter(function (c) { return c !== a[2]; });
      O.gonderilen.push({ alici: m.alici.slice(), govde: m.govde, kat: m.kat.slice(), ekler: m.ekler.map(function (e) { return e.ad; }), konu: m.konu });
      m.gitti = true; return 'OK|' + m.alici.join(';') + ';';
    }
    if (k === 'sil') { m = O.mesajlar[a[1]]; if (m.kat.indexOf(a[2]) < 0) return 'HATA|DAMGA_YOK|x'; m.silindi = true; O.silinen++; return 'OK'; }
    return 'HATA|0|?' + k;
  };
  outlookHazir = function () { var p = parca(ol(['durum'])); return p[0] === 'OK' ? { surum: p[1], secim: parseInt(p[2], 10) } : null; };

  // ---------- Sahte diyaloglar (gercek diyaloglar ayrica test edilir) ----------
  var kuyruk = [];
  var gorulen = [];
  function sonraki(tur, metin, secenek) {
    gorulen.push(tur + ': ' + String(metin).substring(0, 80).replace(/\n/g, ' | '));
    var f = kuyruk.shift();
    if (!f) throw new Error('Beklenmeyen diyalog: ' + tur + ' ' + metin);
    return f(tur, String(metin), secenek);
  }
  listedenSec = function (ogeler, metin) { return sonraki('liste', metin, ogeler); };
  mesaj = function (metin, butonlar) { return sonraki('mesaj', metin, butonlar || ['Tamam']); };
  metinSor = function (metin) { return sonraki('yazi', metin, null); };
  bildir = function () { };
  function L(s) { return function (t, m, o) { dogrula(t === 'liste', 'liste bekleniyordu: ' + m); for (var i = 0; i < o.length; i++) if (o[i].indexOf(s) >= 0) return o[i]; throw new Error(s + ' listede yok: ' + o); }; }
  function D(b, ic) { return function (t, m, o) { dogrula(t === 'mesaj', 'mesaj bekleniyordu: ' + m); if (ic) dogrula(m.indexOf(ic) >= 0, '"' + ic + '" bekleniyordu:\n' + m); dogrula(o.indexOf(b) >= 0, b + ' yok'); return b; }; }
  function Y(yazi) { return function (t) { dogrula(t === 'yazi', 'yazi bekleniyordu'); return yazi; }; }
  function bitti() { dogrula(kuyruk.length === 0, 'kullanilmayan adim kaldi: ' + kuyruk.length); }

  var logOnce = oku(LOG);

  // ---------- 5) Mukerrer: Windows gunlugundeki gonderim taninir, ATLA ----------
  kuyruk = [L('liste_test.xlsx'), L('Grup1'), D('Gönderilenleri ATLA', '1 kişiye DAHA ÖNCE'),
    D('Taslakları oluştur', 'Kişi sayısı : 2'), D('Tamam', '2 adet TASLAK')];
  taslakOlustur(); bitti();
  var tas = Object.keys(O.mesajlar).map(function (k) { return O.mesajlar[k]; }).filter(function (m) { return m.kat.indexOf('TopluMail') >= 0; });
  dogrula(tas.length === 2, 'taslak sayisi ' + tas.length);
  dogrula(tas.every(function (m) { return m.alici[0] !== 'test1@example.com'; }), 'gonderilmis kisi atlanmadi');
  var t0 = tas.filter(function (m) { return m.alici[0] === 'test2@example.com'; })[0];
  dogrula(t0.konu === 'Test Şablon Konusu' && t0.govde.indexOf('From: x') < 0, 'FW/iletme basligi kalmis');
  dogrula(t0.govde.indexOf("<span style='color:windowtext'>Gökçe Işık</span>") >= 0, 'isim: ' + t0.govde);
  dogrula(t0.govde.indexOf("<span style='color:windowtext'>Örnek &amp; &lt;Ortak&gt; Ltd</span> /  / 100$ [1]") >= 0, 'firma/unvan: ' + t0.govde);
  dogrula(t0.govde.indexOf('cid:FW-image001.png') >= 0 && t0.govde.indexOf('https://example.com/x.png') >= 0, 'gorsel referansi');
  dogrula(t0.ekler.map(function (e) { return e.ad; }).join(',') === 'image001.png,Broşür Ş.pdf', 'ekler: ' + t0.ekler.map(function (e) { return e.ad; }));
  dogrula(O.gonderilen.length === 0, 'taslak asamasinda gonderim oldu');
  gecti('Mukerrer uyarisi (Windows gunlugu) + ATLA; "ilet" ile 2 taslak; yer tutucu, renk, HTML kacis, CID, ekler, oledata atlandi');

  var logSonra = oku(LOG);
  dogrula(logSonra.indexOf(logOnce) === 0, 'gunlugun eski icerigi bozuldu');
  dogrula(sh('/usr/bin/head -c 3 ' + q(LOG) + ' | /usr/bin/od -An -tx1').replace(/\s+/g, '') === 'efbbbf', 'BOM kayboldu');
  dogrula((logSonra.match(/TASLAK      liste_test\.xlsx > Grup1 \| Test Şablon Konusu  test\d@example\.com\n/g) || []).length === 2, 'TASLAK satirlari:\n' + logSonra);
  gecti('Gunluk: eski Windows satirlari (BOM, CRLF) aynen korundu, yeni satirlar printf ile eklendi');

  // ---------- 6) Elle duzenleme + yanlis onaylar + GONDER ----------
  t0.govde = t0.govde.replace('Sayın', 'Sevgili'); t0.kat.push('Önemli');
  ['gonder', 'GÖNDER', 'Gonder', ' '].forEach(function (yanlis) {
    kuyruk = [L('liste_test.xlsx > Grup1'), D('GÖNDER', '2 taslak'), Y(yanlis), D('Tamam', 'Hiçbir mail gönderilmedi')];
    gonderMenu(); bitti();
  });
  dogrula(O.gonderilen.length === 0, 'yanlis onayla gonderildi!');
  kuyruk = [L('liste_test.xlsx > Grup1'), D('GÖNDER'), Y(null), D('Tamam', 'Hiçbir mail gönderilmedi')];
  gonderMenu(); bitti();
  dogrula(O.gonderilen.length === 0, 'vazgecle gonderildi!');
  gecti('Onay: gonder / GÖNDER / Gonder / bos / Vazgec -> hicbir mail gitmedi');

  var t1 = Date.now();
  AYAR.Bekleme = 2;
  kuyruk = [L('liste_test.xlsx > Grup1'), D('GÖNDER'), Y('GONDER'), D('Tamam', '2 mail gönderildi')];
  gonderMenu(); bitti();
  var sure = (Date.now() - t1) / 1000;
  dogrula(O.gonderilen.length === 2, 'gonderilen ' + O.gonderilen.length);
  var g = O.gonderilen.filter(function (x) { return x.govde.indexOf('Sevgili') >= 0; })[0];
  dogrula(g && g.kat.indexOf('TopluMail') < 0 && g.kat.indexOf('Önemli') >= 0, 'elle duzenleme/kategori');
  dogrula(!O.mesajlar['2'].gitti && O.mesajlar['2'].kat.indexOf('Kişisel') >= 0, 'kullanicinin taslagina dokunuldu');
  dogrula(sure >= 2, 'mailler arasi bekleme uygulanmadi (' + sure + ' sn)');
  dogrula(kayitlariOku().length === 0, 'kayit temizlenmedi');
  var gl = oku(LOG);
  dogrula((gl.match(/GONDERILDI  liste_test\.xlsx > Grup1 \| Test Şablon Konusu  test[23]@example\.com\n/g) || []).length === 2, 'GONDERILDI satirlari:\n' + gl);
  gecti('GONDER: guncel (elle duzeltilmis) taslak gitti, TopluMail kategorisi silindi, diger kategori kaldi, kendi taslagina dokunulmadi, ' + sure.toFixed(1) + ' sn bekleme, gunluk yazildi');

  // ---------- 7) Tekrar: artik herkes gonderilmis ----------
  kuyruk = [L('liste_test.xlsx'), L('Grup1'), D('Gönderilenleri ATLA', '3 kişiye DAHA ÖNCE'), D('Tamam', 'İşlenecek kişi kalmadı')];
  taslakOlustur(); bitti();
  gecti('Ikinci calistirma: 3 kisinin hepsi gonderilmis gorundu, hicbir taslak olusmadi');

  // ---------- 8) "ilet" calismazsa: gorseller gercek NSData base64 ile gomulur ----------
  O.ilet = false;
  kuyruk = [L('liste_test.xlsx'), L('Grup 2'), D('Taslakları oluştur', 'Kişi sayısı : 1'), D('Tamam', 'iletme yöntemi kullanılamadı')];
  taslakOlustur(); bitti();
  var t2 = Object.keys(O.mesajlar).map(function (k) { return O.mesajlar[k]; }).filter(function (m) { return m.kat.indexOf('TopluMail') >= 0 && !m.gitti; })[0];
  var b64 = ObjC.unwrap($.NSData.dataWithContentsOfFile(PNG).base64EncodedStringWithOptions(0));
  dogrula(t2.govde.indexOf('src="data:image/png;base64,' + b64 + '"') >= 0, 'data URI');
  dogrula(t2.govde.indexOf("<span style='color:windowtext'>Çağrı Öztürk</span>") >= 0, 'isim grup2');
  dogrula(t2.ekler.map(function (e) { return e.ad; }).join(',') === 'Broşür Ş.pdf', 'yedek yontem ekleri: ' + t2.ekler.map(function (e) { return e.ad; }));
  gecti('Yedek yontem: logo gercek NSData base64 ile gomuldu, PDF eki dosyadan eklendi, oledata eklenmedi');

  // ---------- 9) SIL ----------
  kuyruk = [L('Grup 2'), D("SİL (Silinmiş Öğeler'e)"), Y('sil'), D('Tamam', 'Hiçbir taslak silinmedi')];
  gonderMenu(); bitti();
  dogrula(O.silinen === 0, 'yanlis onayla silindi');
  kuyruk = [L('Grup 2'), D("SİL (Silinmiş Öğeler'e)"), Y('SIL'), D('Tamam', "1 taslak Silinmiş Öğeler'e")];
  gonderMenu(); bitti();
  dogrula(O.silinen === 1 && !O.mesajlar['2'].silindi, 'silme');
  kuyruk = [D('Tamam', 'taslak bulunamadı')];
  gonderMenu(); bitti();
  gecti("SIL: 'sil' kabul edilmedi, 'SIL' ile Silinmis Ogeler'e tasindi; kendi taslagina dokunulmadi");

  // ---------- 10) Secim yok / CSV ile taslak ----------
  O.secili = [];
  kuyruk = [D('Tamam', 'hiçbir mail seçili değil')];
  taslakOlustur(); bitti();
  O.secili = ['1']; O.ilet = true;
  kuyruk = [L('liste_test_1254.csv'), D('Taslakları oluştur', "Excel'de 'SIRKET' sutunu yok"), D('Tamam', '1 adet TASLAK')];
  taslakOlustur(); bitti();
  gecti('Secim yok uyarisi; CSV (1254) listeden taslak, eksik sutun uyarisi');

  // ---------- 11) Ayarlar kalici ----------
  AYAR.Bekleme = 5; ayarlariKaydet(); AYAR = {}; ayarlariYukle();
  dogrula(AYAR.Bekleme === 5 && AYAR.MukerrerKontrol === true, 'ayarlar');
  gecti('Ayarlar dosyaya yazilip geri okundu');

  // ---------- 12) GERCEK macOS diyaloglari (kendiliginden kapanir) ----------
  var diyalogNotu;
  try {
    one();
    var r1 = app.displayDialog('TopluMail test (1 sn)', { withTitle: BASLIK, buttons: ['Vazgeç', 'Tamam'], defaultButton: 'Tamam', withIcon: 'caution', givingUpAfter: 1 });
    var r2 = app.displayDialog('Onaylamak için GONDER yazın', { withTitle: BASLIK, defaultAnswer: '', buttons: ['Vazgeç', 'Onayla'], defaultButton: 'Onayla', cancelButton: 'Vazgeç', givingUpAfter: 1 });
    diyalogNotu = 'gaveUp=' + r1.gaveUp + '/' + r2.gaveUp;
    gecti('Gercek macOS diyaloglari (ikonlu, yazi alanli) hatasiz acildi: ' + diyalogNotu);
  } catch (e) {
    SONUCLAR.push('UYARI  Gercek diyalog acilamadi (CI ekrani olmayabilir): ' + e.message);
  }

  return SONUCLAR.join('\n') + '\n\nGORULEN DIYALOG SAYISI: ' + gorulen.length + '\nTUM JXA TESTLERI GECTI';
}
