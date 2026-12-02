// =====================================================================
//  TOPLU MAIL (Mac)  -  Outlook sablonunu BOZMADAN kisiye ozel taslak
//  Arayuz + akis. Outlook islemleri outlook.applescript uzerinden yapilir.
//  Hesap / parola / SMTP SORULMAZ: Outlook'ta acik olan hesap kullanilir.
// =====================================================================
ObjC.import('Foundation');

var app = Application.currentApplication();
app.includeStandardAdditions = true;

var BASLIK = 'TopluMail';
var RES = '';          // uygulamanin Resources klasoru
var VERI = '';         // ~/Documents/TopluMail
var CALISMA = '';      // ~/Documents/TopluMail/.calisma
var LOG = '';          // gonderim_log.txt
var KAYIT = '';        // .taslak_kayitlari.json
var AYAR_DOSYA = '';
var AYAR = {};
var KAT = 'TopluMail';

// ---------------------------------------------------------------------
// Genel yardimcilar
// ---------------------------------------------------------------------
function q(s) { return "'" + String(s).replace(/'/g, "'\\''") + "'"; }
function sh(c) { return app.doShellScript(c, { alteringLineEndings: false }); }
function ev() { return ObjC.unwrap($.NSHomeDirectory()); }
function oku(p) {
  var s = $.NSString.stringWithContentsOfFileEncodingError(p, $.NSUTF8StringEncoding, $());
  if (!s || (typeof s.isNil === 'function' && s.isNil())) return null;
  var r = ObjC.unwrap(s);
  return (r === undefined || r === null) ? null : r;
}
function yaz(p, t) { $(String(t)).writeToFileAtomicallyEncodingError(p, true, $.NSUTF8StringEncoding, $()); }
function varMi(p) { return $.NSFileManager.defaultManager.fileExistsAtPath(p); }
function dizin(p) { sh('/bin/mkdir -p ' + q(p)); }
function satirEkle(p, satir) {
  // Yeni dosyada UTF-8 BOM (Windows'taki gibi; TextEdit Turkce karakterleri dogru gosterir)
  if (!varMi(p)) { yaz(p, '\uFEFF' + satir + '\n'); return; }
  // Var olan dosyaya sadece EKLE (dosyanin geri kalanina asla dokunma)
  sh("/usr/bin/printf '%s\\n' " + q(satir) + ' >> ' + q(p));
}
function logla(m) { try { satirEkle(LOG, TM.logSatiri(m)); } catch (e) { } }
function damgaZaman() {
  var d = new Date();
  function i(n) { return (n < 10 ? '0' : '') + n; }
  return d.getFullYear() + i(d.getMonth() + 1) + i(d.getDate()) + '_' + i(d.getHours()) + i(d.getMinutes()) + i(d.getSeconds()) + '_' + Math.floor(Math.random() * 1000);
}
function parca(s) { return String(s).split('|'); }
function kisalt(s, n) { s = String(s); return s.length > n ? s.substring(0, n - 1) + '\u2026' : s; }

// ---------------------------------------------------------------------
// Ekran (diyaloglar)
// ---------------------------------------------------------------------
function one() { try { app.activate(); } catch (e) { } }
function mesaj(metin, butonlar, varsayilan, ikon) {
  one();
  butonlar = butonlar || ['Tamam'];
  var o = { withTitle: BASLIK, buttons: butonlar, defaultButton: varsayilan || butonlar[butonlar.length - 1] };
  if (ikon) o.withIcon = ikon;
  try { return app.displayDialog(String(metin), o).buttonReturned; }
  catch (e) {
    if (e && e.errorNumber === -128) return null;
    // Ikon desteklenmezse ikonsuz tekrar goster (mesaj asla kaybolmasin)
    try { delete o.withIcon; return app.displayDialog(String(metin), o).buttonReturned; } catch (e2) { return null; }
  }
}
function metinSor(metin, varsayilanMetin, butonlar) {
  one();
  butonlar = butonlar || ['Vazge\u00E7', 'Tamam'];
  try {
    var r = app.displayDialog(String(metin), { withTitle: BASLIK, defaultAnswer: varsayilanMetin || '',
      buttons: butonlar, defaultButton: butonlar[1], cancelButton: butonlar[0] });
    return r.textReturned;
  } catch (e) { return null; }
}
function listedenSec(ogeler, metin, okAdi) {
  one();
  // Ilk satir hazir secili gelir: dogrudan 'Devam/Sec' basilabilir
  var r = app.chooseFromList(ogeler, { withTitle: BASLIK, withPrompt: metin, okButtonName: okAdi || 'Se\u00E7', cancelButtonName: 'Vazge\u00E7', defaultItems: ogeler.length ? [ogeler[0]] : [] });
  return (r === false || !r || r.length === 0) ? null : r[0];
}
function bildir(metin) { try { app.displayNotification(metin, { withTitle: BASLIK }); } catch (e) { } }
function hataGoster(baslik, ham) {
  var ek = '';
  if (/-1743/.test(ham)) {
    ek = "\n\nmacOS, TopluMail'in Outlook'u kontrol etmesine izin vermiyor.\n" +
      "Sistem Ayarlar\u0131 > Gizlilik ve G\u00FCvenlik > Otomasyon > TopluMail alt\u0131nda\n'Microsoft Outlook' anahtar\u0131n\u0131 a\u00E7\u0131n ve tekrar deneyin.";
  }
  mesaj(baslik + ek + '\n\nTeknik ayr\u0131nt\u0131:\n' + kisalt(ham, 400), ['Tamam'], 'Tamam', 'stop');
}

// ---------------------------------------------------------------------
// Outlook koprusu
// ---------------------------------------------------------------------
function betik(dosya, argumanlar) {
  try {
    return sh('/usr/bin/osascript ' + q(RES + '/' + dosya) + ' ' + argumanlar.map(q).join(' ')).replace(/[\r\n]+$/, '');
  } catch (e) {
    return 'HATA|' + (e.errorNumber || '') + '|' + e.message;
  }
}
function ol(argumanlar) { return betik('outlook.applescript', argumanlar); }

function yeniOutlookMu() {
  try { return /^\s*1\s*$/.test(sh('/usr/bin/defaults read com.microsoft.Outlook IsRunningNewOutlook 2>/dev/null || true')); }
  catch (e) { return false; }
}

var YENI_OUTLOOK_METNI =
  "Outlook \u015Fu an 'Yeni Outlook' modunda \u00E7al\u0131\u015F\u0131yor gibi g\u00F6r\u00FCn\u00FCyor.\n\n" +
  "Microsoft, Yeni Outlook for Mac'te otomasyon (AppleScript) deste\u011Fini iptal etti; " +
  "\u015Firket hesab\u0131n\u0131z (IMAP/POP) Outlook eklentilerini de desteklemiyor. Bu y\u00FCzden TopluMail " +
  "yaln\u0131zca 'Legacy Outlook' (eski Outlook) ile \u00E7al\u0131\u015Fabilir.\n\n" +
  "Nas\u0131l ge\u00E7ilir:\n" +
  "  \u2022 Outlook men\u00FC \u00E7ubu\u011Funda 'Outlook' ya da 'Yard\u0131m' men\u00FCs\u00FCn\u00FC a\u00E7\u0131n\n" +
  "  \u2022 'Legacy Outlook' / 'Eski Outlook'a D\u00F6n' se\u00E7ene\u011Fini se\u00E7in\n" +
  "  \u2022 Outlook yeniden a\u00E7\u0131l\u0131nca sa\u011F \u00FCstte 'Legacy Outlook' anahtar\u0131 g\u00F6r\u00FCn\u00FCr\n" +
  "  \u2022 Hesab\u0131n\u0131z Legacy Outlook'ta ekli de\u011Filse bir kez ekleyin\n\n" +
  "Sonra TopluMail'i yeniden a\u00E7\u0131n.";

// Outlook acik mi, otomasyona izin veriyor mu?
function outlookHazir() {
  var calisiyor = false;
  try { calisiyor = Application('Microsoft Outlook').running(); }
  catch (e) { mesaj("Bu Mac'te Microsoft Outlook bulunamad\u0131.", ['Tamam'], 'Tamam', 'stop'); return null; }
  if (!calisiyor) {
    var b = mesaj("Outlook a\u00E7\u0131k de\u011Fil.\n\n\u00D6nce Outlook'u a\u00E7\u0131n, \u015Firket hesab\u0131n\u0131z\u0131n y\u00FCklendi\u011Fini g\u00F6r\u00FCn ve " +
      "\u015Fablon olarak kullanaca\u011F\u0131n\u0131z maile bir kez t\u0131klay\u0131n.", ['Vazge\u00E7', "Outlook'u a\u00E7"], "Outlook'u a\u00E7");
    if (b === "Outlook'u a\u00E7") { try { sh("/usr/bin/open -a 'Microsoft Outlook'"); } catch (e) { } }
    return null;
  }
  bildir("Outlook kontrol ediliyor\u2026 \u0130zin sorulursa '\u0130zin Ver' deyin.");
  var r = ol(['durum']);
  var p = parca(r);
  if (p[0] === 'OK') return { surum: p[1], secim: parseInt(p[2], 10) };
  if (/-1743/.test(r)) { hataGoster("Outlook'a eri\u015Fim izni yok.", r); return null; }
  if (/-1712/.test(r) && !yeniOutlookMu()) {
    mesaj("Outlook zaman\u0131nda cevap vermedi.\n\n\u2022 Ekranda 'TopluMail, Microsoft Outlook'u denetlemek istiyor' penceresi varsa '\u0130zin Ver' deyip tekrar deneyin.\n" +
      "\u2022 Outlook bir pencere/soru g\u00F6steriyorsa (giri\u015F, g\u00FCncelleme) onu kapat\u0131n.\n\u2022 Outlook'un sa\u011F \u00FCst\u00FCnde 'Legacy Outlook' anahtar\u0131 a\u00E7\u0131k olmal\u0131.", ['Tamam'], 'Tamam', 'caution');
    return null;
  }
  mesaj(YENI_OUTLOOK_METNI + '\n\nTeknik ayr\u0131nt\u0131: ' + kisalt(r, 200), ['Tamam'], 'Tamam', 'caution');
  return null;
}

// ---------------------------------------------------------------------
// Veri klasoru, ayarlar, taslak kayitlari
// ---------------------------------------------------------------------
function veriHazirla() {
  // Normalde Belgeler > TopluMail. (TOPLUMAIL_VERI yalnizca otomatik testlerde kullanilir.)
  var ozel = ObjC.unwrap($.NSProcessInfo.processInfo.environment.objectForKey('TOPLUMAIL_VERI'));
  VERI = ozel ? String(ozel) : ev() + '/Documents/TopluMail';
  CALISMA = VERI + '/.calisma';
  LOG = VERI + '/gonderim_log.txt';
  KAYIT = VERI + '/.taslak_kayitlari.json';
  AYAR_DOSYA = VERI + '/ayarlar.json';
  var ilk = !varMi(VERI);
  dizin(CALISMA);
  if (ilk) {
    // Paketle gelen "Veriler" klasorunu (listeler + eski gunluk) bir kez kopyala
    var aday = [RES + '/../../../Veriler', RES + '/Veriler'];
    for (var i = 0; i < aday.length; i++) {
      if (varMi(aday[i])) {
        try { sh('/bin/cp -n ' + q(aday[i]) + '/* ' + q(VERI) + '/ 2>/dev/null; /bin/chmod -R u+w ' + q(VERI) + ' 2>/dev/null || true'); } catch (e) { }
        break;
      }
    }
  }
  return ilk;
}
function ayarlariYukle() {
  AYAR = Object.assign({}, TM.VARSAYILAN_AYARLAR);
  var m = oku(AYAR_DOSYA);
  if (m) { try { Object.assign(AYAR, JSON.parse(m)); } catch (e) { } }
}
function ayarlariKaydet() { yaz(AYAR_DOSYA, JSON.stringify(AYAR, null, 2)); }
function kayitlariOku() {
  var m = oku(KAYIT);
  if (!m) return [];
  try { var a = JSON.parse(m); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function kayitlariYaz(a) { yaz(KAYIT, JSON.stringify(a, null, 1)); }

// ---------------------------------------------------------------------
// Liste okuma
// ---------------------------------------------------------------------
function listeDosyalari() {
  var out = '';
  try { out = sh('/bin/ls -1 ' + q(VERI) + ' 2>/dev/null || true'); } catch (e) { }
  return out.split('\n').filter(function (n) {
    return /\.(xlsx|csv)$/i.test(n) && n.indexOf('~$') !== 0 && n.charAt(0) !== '.';
  }).sort();
}
function xlsxOku(yol) {
  var d = CALISMA + '/xlsx_' + damgaZaman();
  dizin(d);
  try {
    sh('/usr/bin/unzip -qq -o ' + q(yol) + ' -d ' + q(d));
    return TM.xlsxSayfalari(function (ic) { return oku(d + '/' + ic); });
  } finally {
    try { sh('/bin/rm -rf ' + q(d)); } catch (e) { }
  }
}
function csvOku(yol) {
  var m = oku(yol);
  if (m === null) {   // UTF-8 degilse Turkce Windows kodlamasi (1254)
    m = sh('/usr/bin/iconv -f CP1254 -t UTF-8 ' + q(yol));
  }
  return TM.csvKisiler(m);
}
function dosyaSec() {
  var dosyalar = listeDosyalari();
  var BASKA = 'Ba\u015Fka bir dosya se\u00E7\u2026';
  var secim = null;
  if (dosyalar.length > 0) {
    secim = listedenSec(dosyalar.concat([BASKA]), 'Hangi Excel / CSV listesini kullanacaks\u0131n\u0131z?\n(Klas\u00F6r: Belgeler > TopluMail)');
    if (secim === null) return null;
  }
  if (secim === null || secim === BASKA) {
    try {
      one();
      var p = app.chooseFile({ withPrompt: 'Excel (.xlsx) ya da CSV listesini se\u00E7in', defaultLocation: Path(VERI),
        ofType: ['org.openxmlformats.spreadsheetml.sheet', 'public.comma-separated-values-text', 'xlsx', 'csv'] });
      var yol = p.toString();
      return { yol: yol, ad: yol.split('/').pop() };
    } catch (e) { return null; }
  }
  return { yol: VERI + '/' + secim, ad: secim };
}
// Dosya + sayfa secimi -> { kisiler, kaynakAdi }
function listeSec() {
  var dosya = dosyaSec();
  if (!dosya) return null;
  if (/\.csv$/i.test(dosya.ad)) {
    try { return { kisiler: csvOku(dosya.yol), kaynakAdi: dosya.ad }; }
    catch (e) { hataGoster(dosya.ad + ' okunamad\u0131.', e.message); return null; }
  }
  var sayfalar;
  try { sayfalar = xlsxOku(dosya.yol); }
  catch (e) { hataGoster(dosya.ad + ' okunamad\u0131. Dosya bozuk ya da \u015Fifreli olabilir.', e.message); return null; }
  if (!sayfalar || sayfalar.length === 0) { mesaj(dosya.ad + ' i\u00E7inde sayfa bulunamad\u0131.'); return null; }
  var sayfa = sayfalar[0];
  if (sayfalar.length > 1) {
    var ogeler = sayfalar.map(function (s, i) { return (i + 1) + ')  ' + s.ad + '   \u2014   ' + s.kisiler.length + ' ki\u015Fi'; });
    var s = listedenSec(ogeler, dosya.ad + '\n\nHangi sayfay\u0131 (grubu) kullanacaks\u0131n\u0131z?');
    if (s === null) return null;
    sayfa = sayfalar[parseInt(s, 10) - 1];
  }
  return { kisiler: sayfa.kisiler, kaynakAdi: dosya.ad + ' > ' + sayfa.ad };
}

// ---------------------------------------------------------------------
// Sablon (Outlook'ta secili mail)
// ---------------------------------------------------------------------
function sablonAl() {
  var d = CALISMA + '/sablon_' + damgaZaman();
  dizin(d);
  var yedek = ev() + '/Downloads/.TopluMail_gecici/' + d.split('/').pop();
  var r = ol(['sablon', d, yedek]);
  var p = parca(r);
  if (p[0] === 'SECIM_YOK') {
    mesaj("Outlook'ta hi\u00E7bir mail se\u00E7ili de\u011Fil.\n\n\u2192 Outlook'ta \u015Fablon olarak kullanaca\u011F\u0131n\u0131z maile B\u0130R KEZ t\u0131klay\u0131n " +
      "(a\u00E7man\u0131z gerekmez, hangi klas\u00F6rde oldu\u011Fu \u00F6nemli de\u011Fil), sonra tekrar deneyin.");
    ol(['goster']);
    return null;
  }
  if (p[0] === 'MAIL_DEGIL') { mesaj("Outlook'ta se\u00E7ili \u00F6\u011Fe bir e-posta de\u011Fil. \u015Eablon maile t\u0131klay\u0131p tekrar deneyin."); return null; }
  if (p[0] !== 'OK') { hataGoster('\u015Eablon mail okunamad\u0131.', r); return null; }
  var html = oku(d + '/govde.html') || '';
  if (!TM.htmlMi(html)) html = TM.duzMetindenHtml(html);
  var ekler = (oku(d + '/ekler.txt') || '').split('\n').filter(function (s) { return s.trim() !== ''; }).map(function (s) {
    var a = s.split('\t');
    return { no: parseInt(a[0], 10), ad: a[1] || '', yol: a[2] || '', not: a[3] || '' };
  });
  return { dizin: d, id: p[1], ekSayi: parseInt(p[2], 10) || 0, tur: p[3], konu: oku(d + '/konu.txt') || '',
    html: html, kaynak: oku(d + '/kaynak.eml') || '', ekler: ekler };
}

// ---------------------------------------------------------------------
// Tek bir taslak uret
// ---------------------------------------------------------------------
function isDizini() { var d = CALISMA + '/is_' + damgaZaman(); dizin(d); return d; }
function base64Dosya(yol) {
  var veri = $.NSData.dataWithContentsOfFile(yol);
  if (!veri || veri.isNil()) return null;
  return ObjC.unwrap(veri.base64EncodedStringWithOptions(0));
}
function iletTaslak(ctx, html, adres, konu) {
  var r = betik('outlook_ilet.applescript', [ctx.sab.id, adres]);
  var p = parca(r);
  if (p[0] !== 'OK') return { ok: false, hata: r, iletHatasi: true };
  var fid = p[1];
  var d = isDizini();
  var ic = ol(['icerik', fid, d + '/ilet.html']);
  var esleme = null;
  if (parca(ic)[0] === 'OK') esleme = TM.iletEslemesi(ctx.html, oku(d + '/ilet.html') || '');
  var govde = esleme ? TM.eslemeUygula(html, esleme) : html;
  yaz(d + '/konu.txt', konu);
  yaz(d + '/govde.html', govde);
  yaz(d + '/kategori.txt', KAT);
  yaz(d + '/atla.txt', ctx.atlanacakAdlar.join('\n'));
  var g = ol(['guncelle', fid, d]);
  var gp = parca(g);
  try { sh('/bin/rm -rf ' + q(d)); } catch (e) { }
  if (gp[0] !== 'OK') return { ok: false, hata: g, yarim: fid };
  return { ok: true, id: gp[1], klasorId: gp[2] || '', klasorAd: gp[3] || '', eslesmedi: esleme === null };
}
function yeniTaslak(ctx, html, adres, konu) {
  var govde = html;
  if (ctx.cidHaritasi) govde = TM.cidDegistir(govde, ctx.cidHaritasi);
  var d = isDizini();
  yaz(d + '/adres.txt', adres);
  yaz(d + '/konu.txt', konu);
  yaz(d + '/govde.html', govde);
  yaz(d + '/ekler.txt', ctx.ekYollari.join('\n'));
  yaz(d + '/kategori.txt', KAT);
  yaz(d + '/sablon_id.txt', ctx.sab.id);
  var r = ol(['taslak', d]);
  var p = parca(r);
  try { sh('/bin/rm -rf ' + q(d)); } catch (e) { }
  if (p[0] !== 'OK') return { ok: false, hata: r };
  return { ok: true, id: p[1], klasorId: p[2] || '', klasorAd: p[3] || '' };
}
// "veri" / "dosya" yontemleri icin gomulu gorsel haritasi
function cidHaritasiHazirla(ctx, tur) {
  var harita = {}, eksik = [];
  ctx.sinif.forEach(function (e) {
    if (e.durum === 'ek' && !e.yol) { eksik.push(e.ad + ' (dosya eki)'); return; }
    if (e.durum !== 'gomulu') return;
    if (!e.yol) { eksik.push(e.ad); return; }
    if (tur === 'dosya') harita[e.cid] = 'file://' + encodeURI(e.yol);
    else {
      var b = base64Dosya(e.yol);
      if (b) harita[e.cid] = 'data:' + TM.mimeTipi(e.ad) + ';base64,' + b; else eksik.push(e.ad);
    }
  });
  ctx.cidHaritasi = harita;
  return eksik;
}

// ---------------------------------------------------------------------
// 1) TASLAK OLUSTUR
// ---------------------------------------------------------------------
function taslakOlustur() {
  var durum = outlookHazir();
  if (!durum) return;
  if (durum.secim === 0) {
    mesaj("Outlook'ta hi\u00E7bir mail se\u00E7ili de\u011Fil.\n\n\u2192 Outlook'ta \u015Fablon maile B\u0130R KEZ t\u0131klay\u0131n, sonra tekrar deneyin.");
    ol(['goster']);
    return;
  }
  var sab = sablonAl();
  if (!sab) return;

  var liste = listeSec();
  if (!liste) return;
  var kisiler = liste.kisiler, kaynakAdi = liste.kaynakAdi;
  if (kisiler.length === 0) { mesaj('Bu sayfada hi\u00E7 ki\u015Fi yok.\nBa\u015Fl\u0131\u011F\u0131n alt\u0131na sat\u0131r ekleyip Excel\'de KAYDED\u0130N (\u2318S) ve tekrar deneyin.'); return; }
  if (!TM.epostaBul(kisiler[0]).var) { mesaj('Listede e-posta s\u00FCtunu bulunamad\u0131.\n\u0130lk sat\u0131rdaki ba\u015Fl\u0131k "Email" (ya da E-Mail, Eposta) olmal\u0131.'); return; }

  // Onceki gonderimden kalan selamlama satiri
  var notlar = [];
  var temiz = TM.selamTemizle(sab.html);
  var sablonHtml = temiz.html;
  if (temiz.sayi > 0) notlar.push('\u015Eablonda \u00F6nceki g\u00F6nderimden kalan ' + temiz.sayi + " adet otomatik 'Merhaba ...' sat\u0131r\u0131 temizlendi.");

  // Yer tutucu raporu
  var rapor = TM.yerTutucuRaporu(sablonHtml, kisiler, AYAR);
  var raporMetni;
  if (rapor.satirlar.length > 0) {
    raporMetni = 'Mailde bulunan yer tutucular:\n' + rapor.satirlar.map(function (s) { return '   ' + s.metin; }).join('\n');
    if (rapor.eksikVar) raporMetni += "\n   \u2192 O bilgiyi kullanmak istiyorsan\u0131z Excel'e o s\u00FCtunu ekleyip kaydedin ve tekrar \u00E7al\u0131\u015Ft\u0131r\u0131n.";
  } else {
    raporMetni = 'Not: Mailde doldurulacak yer tutucu ([Name] [Company] [Title]) bulunamad\u0131.\nMail herkese AYNEN gidecek.';
  }

  // Mukerrer gonderim kontrolu (dosya > sayfa | konu)
  var konu = AYAR.KonuYaz !== '' ? AYAR.KonuYaz : sab.konu;
  var anahtar = TM.partiAnahtari(kaynakAdi, konu);
  if (AYAR.MukerrerKontrol) {
    var g = TM.gonderilmisler(oku(LOG) || '', anahtar);
    if (g.sayi > 0) {
      var b = mesaj('D\u0130KKAT: Bu mail  \u00BB ' + konu + ' \u00AB\n\'' + kaynakAdi + '\' i\u00E7inden ' + g.sayi +
        ' ki\u015Fiye DAHA \u00D6NCE g\u00F6nderilmi\u015F.\nSon g\u00F6nderim: ' + g.sonZaman + '\n\nNe yap\u0131ls\u0131n?',
        ['\u0130ptal', 'Listenin TAMAMI', 'G\u00F6nderilenleri ATLA'], 'G\u00F6nderilenleri ATLA', 'caution');
      if (b === 'G\u00F6nderilenleri ATLA') {
        var once = kisiler.length;
        kisiler = TM.gonderilenleriAyikla(kisiler, g.adresler);
        notlar.push((once - kisiler.length) + ' ki\u015Fi atland\u0131 (daha \u00F6nce g\u00F6nderilmi\u015F), ' + kisiler.length + ' ki\u015Fi kald\u0131.');
      } else if (b !== 'Listenin TAMAMI') { return; }
    }
  }
  if (AYAR.EnFazla > 0) kisiler = kisiler.slice(0, AYAR.EnFazla);
  if (kisiler.length === 0) { mesaj('\u0130\u015Flenecek ki\u015Fi kalmad\u0131.'); return; }

  // Ekler / gomulu gorseller
  var sinif = TM.ekleriSiniflandir(sab.ekler, sablonHtml, sab.kaynak, AYAR);
  var gomulu = sinif.filter(function (e) { return e.durum === 'gomulu'; });
  var gorunur = sinif.filter(function (e) { return e.durum === 'ek'; });
  var atlanan = sinif.filter(function (e) { return e.durum === 'atla'; });
  var ctx = { sab: sab, html: sablonHtml, sinif: sinif, atlanacakAdlar: atlanan.map(function (e) { return e.ad; }),
    ekYollari: gorunur.map(function (e) { return e.yol; }).filter(Boolean), cidHaritasi: null };
  var yontem = AYAR.GorselYontemi;
  if (yontem === 'otomatik') yontem = sab.ekSayi > 0 ? 'ilet' : 'yeni';
  if (yontem === 'yeni' && gomulu.length > 0) yontem = 'veri';
  var ekNot = 'Ek: ' + gorunur.length + ' dosya eki, ' + gomulu.length + ' g\u00F6m\u00FCl\u00FC g\u00F6rsel';
  if (atlanan.length > 0) ekNot += '  |  ' + atlanan.length + ' gizli par\u00E7a atland\u0131 (or. oledata.mso)';

  // Onay
  var ozet = '\u015Eablon mail : ' + kisalt(sab.konu, 80) + (AYAR.KonuYaz ? '\nG\u00F6nderilecek konu: ' + AYAR.KonuYaz : '') +
    '\nListe       : ' + kaynakAdi + '\nKi\u015Fi say\u0131s\u0131 : ' + kisiler.length + '\n' + (sab.ekSayi > 0 ? ekNot + '\n' : '') +
    '\n' + raporMetni + (notlar.length ? '\n\n' + notlar.join('\n') : '') +
    "\n\nHer ki\u015Fi i\u00E7in Outlook > Taslaklar'da AYRI bir taslak olu\u015Fturulacak.\nH\u0130\u00C7B\u0130R MA\u0130L G\u00D6NDER\u0130LMEZ.";
  if (mesaj(ozet, ['Vazge\u00E7', 'Taslaklar\u0131 olu\u015Ftur'], 'Taslaklar\u0131 olu\u015Ftur') !== 'Taslaklar\u0131 olu\u015Ftur') return;

  // Uretim
  var parti = TM.partiKimlik();
  var kayitlar = kayitlariOku();
  var ok = 0, hata = 0, nereye = '', sonHata = '', yontemNotu = '';
  var gecisYapildi = false;
  bildir(kisiler.length + ' taslak haz\u0131rlan\u0131yor\u2026 L\u00FCtfen Outlook\'u kapatmay\u0131n.');
  for (var i = 0; i < kisiler.length; i++) {
    var k = kisiler[i];
    var adres = TM.epostaBul(k).adres;
    if (adres === '' || adres.indexOf('@') < 0) { logla('HATA        ' + anahtar + '  ' + (adres || '(bos)') + '  gecersiz adres'); hata++; continue; }
    var govde = TM.govdeUret(sablonHtml, k, AYAR).html;
    var sonuc;
    if (yontem === 'ilet') {
      sonuc = iletTaslak(ctx, govde, adres, konu);
      if (!sonuc.ok && ok === 0 && !gecisYapildi) {
        // "ilet" bu Outlook'ta calismadi: yarim kalan taslagi temizle, diger yonteme gec
        var yarimKaldi = false;
        if (sonuc.yarim) { yarimKaldi = parca(ol(['sil', sonuc.yarim, KAT]))[0] !== 'OK'; }
        gecisYapildi = true;
        yontem = 'veri';
        var eksik = cidHaritasiHazirla(ctx, 'veri');
        yontemNotu = "Not: Outlook'un iletme y\u00F6ntemi kullan\u0131lamad\u0131, g\u00F6rseller do\u011Frudan g\u00F6m\u00FCld\u00FC." +
          (eksik.length ? '\n!! OKUNAMAYAN: ' + eksik.join(', ') + '  \u2192 bu par\u00E7alar taslaklarda EKS\u0130K olabilir.' : '') +
          (yarimKaldi ? "\nTaslaklar'da 'FW:' ile ba\u015Flayan yar\u0131m bir taslak kalm\u0131\u015F olabilir; onu elle silebilirsiniz." : '');
        sonuc = yeniTaslak(ctx, govde, adres, konu);
      } else if (sonuc.ok && sonuc.eslesmedi) {
        yontemNotu = 'Not: G\u00F6rsel referanslar\u0131 s\u0131ra ile e\u015Fle\u015Ftirilemedi; g\u00F6rselleri ilk taslakta mutlaka kontrol edin.';
      }
    } else {
      if ((yontem === 'veri' || yontem === 'dosya') && !ctx.cidHaritasi) {
        var eksik2 = cidHaritasiHazirla(ctx, yontem);
        if (eksik2.length) yontemNotu = '!! OKUNAMAYAN: ' + eksik2.join(', ') + '  \u2192 bu par\u00E7alar taslaklarda EKS\u0130K olabilir.';
      }
      sonuc = yeniTaslak(ctx, govde, adres, konu);
    }
    if (sonuc.ok) {
      ok++;
      if (!nereye && sonuc.klasorAd) nereye = sonuc.klasorAd;
      kayitlar.push({ id: sonuc.id, parti: parti, kaynak: anahtar, alici: adres, klasorId: sonuc.klasorId,
        klasorAd: sonuc.klasorAd, yontem: yontem, olusturma: TM.zaman() });
      kayitlariYaz(kayitlar);
      logla('TASLAK      ' + anahtar + '  ' + adres);
    } else {
      hata++;
      sonHata = sonuc.hata;
      logla('HATA        ' + anahtar + '  ' + adres + '  ' + String(sonuc.hata).replace(/\s+/g, ' '));
      if (/-1743/.test(sonuc.hata)) break;
    }
    if ((i + 1) % 10 === 0 && i + 1 < kisiler.length) bildir((i + 1) + ' / ' + kisiler.length + ' taslak haz\u0131r\u2026');
  }

  var son = 'B\u0130TT\u0130.  ' + ok + ' adet TASLAK olu\u015Fturuldu, ' + hata + ' hata.\n\nKAYNAK: ' + anahtar +
    (nereye ? "\nTaslaklar\u0131n yeri: " + nereye : '') + '\nParti: ' + parti +
    (yontemNotu ? '\n\n' + yontemNotu : '') +
    "\n\n\u015E\u0130MD\u0130 NE YAPACAKSINIZ:\n  1. Outlook > Taslaklar klas\u00F6r\u00FCn\u00FC a\u00E7\u0131n.\n     Taslaklar 'TopluMail' kategorisiyle i\u015Faretli.\n" +
    "  2. Birka\u00E7\u0131n\u0131 a\u00E7\u0131p kontrol edin (logo, g\u00F6rsel, link, isim).\n     Elle d\u00FCzeltme yapabilirsiniz; kaydetmeniz yeterli.\n" +
    "  3. Haz\u0131rsan\u0131z TopluMail > 'Taslaklar\u0131 g\u00F6nder / sil'.";
  if (hata > 0 && sonHata) son += '\n\nSon hata: ' + kisalt(sonHata, 300);
  var b2 = mesaj(son, ['Tamam', "Outlook'a ge\u00E7"], "Outlook'a ge\u00E7", hata > 0 ? 'caution' : 'note');
  if (b2 === "Outlook'a ge\u00E7") ol(['goster']);
}

// ---------------------------------------------------------------------
// 2) TASLAKLARI GONDER / SIL
// ---------------------------------------------------------------------
function hazirTaslaklar() {
  var kayitlar = kayitlariOku();
  if (kayitlar.length === 0) return { hazir: [], kayitlar: [] };
  var idDosya = CALISMA + '/idler.txt', cikis = CALISMA + '/bilgi.txt';
  yaz(idDosya, kayitlar.map(function (k) { return k.id; }).join('\n'));
  try { sh('/bin/rm -f ' + q(cikis)); } catch (e) { }
  var r = ol(['bilgiToplu', idDosya, KAT, cikis]);
  if (parca(r)[0] !== 'OK') return { hata: r };
  var bilgi = {};
  (oku(cikis) || '').split('\n').forEach(function (s) {
    var a = s.split('\t');
    if (a[0]) bilgi[a[0]] = { durum: a[1], alicilar: a[2] || '', kId: a[3] || '', kAd: a[4] || '', damga: a[5], konu: a.slice(6).join('\t') };
  });
  var hazir = [], kalan = [];
  kayitlar.forEach(function (k) {
    var b = bilgi[String(k.id)];
    if (!b) { kalan.push(k); return; }                       // okunamadi, kaydi koru
    if (b.durum !== 'VAR' || b.damga !== '1') return;        // silinmis / gonderilmis / damgasiz
    var taslakta = (k.klasorId && b.kId === k.klasorId) || /draft|taslak/i.test(b.kAd);
    if (!taslakta) return;                                   // Taslaklar'dan cikmis
    k.guncelAlici = b.alicilar.replace(/;+$/, '');
    k.guncelKlasor = b.kId;
    hazir.push(k);
    kalan.push(k);
  });
  if (kalan.length !== kayitlar.length) kayitlariYaz(kalan);
  return { hazir: hazir };
}

function gonderMenu() {
  if (!outlookHazir()) return;
  var h = hazirTaslaklar();
  if (h.hata) { hataGoster('Taslaklar okunamad\u0131.', h.hata); return; }
  if (h.hazir.length === 0) {
    mesaj("TopluMail ile olu\u015Fturulmu\u015F taslak bulunamad\u0131.\n\n\u2192 \u00D6nce 'Taslak olu\u015Ftur' ile taslaklar\u0131 olu\u015Fturun.\n" +
      '(Sizin kendi yazd\u0131\u011F\u0131n\u0131z taslaklara hi\u00E7bir zaman dokunulmaz.)');
    return;
  }
  var gruplar = TM.partilereAyir(h.hazir);
  var ogeler = gruplar.map(function (g, i) {
    return (i + 1) + ')  ' + g.kaynak + '   \u2014   ' + g.ogeler.length + ' taslak   (haz\u0131rlanma: ' + g.parti + ')';
  });
  if (gruplar.length > 1) ogeler.push('T)  T\u00DCM\u00DC   \u2014   ' + h.hazir.length + ' taslak');
  var s = listedenSec(ogeler, 'Haz\u0131r bekleyen taslaklar:');
  if (s === null) return;
  var secilen, secilenAd;
  if (s.indexOf('T)') === 0) { secilen = h.hazir; secilenAd = 'TUMU'; }
  else { var g = gruplar[parseInt(s, 10) - 1]; secilen = g.ogeler; secilenAd = g.kaynak; }

  var adet = secilen.length;
  var onizleme = secilen.slice(0, 8).map(function (k) { return '   ' + (k.guncelAlici || k.alici); }).join('\n') +
    (adet > 8 ? '\n   ... ve ' + (adet - 8) + ' ki\u015Fi daha' : '');
  var islem = mesaj('Se\u00E7ilen: ' + secilenAd + '\n' + adet + ' taslak\n\nAl\u0131c\u0131lar:\n' + onizleme + '\n\nNe yapmak istiyorsunuz?',
    ['Vazge\u00E7', "S\u0130L (Silinmi\u015F \u00D6\u011Feler'e)", 'G\u00D6NDER'], 'Vazge\u00E7');

  if (islem === 'G\u00D6NDER') {
    var onay = metinSor('!!! D\u0130KKAT !!!\n\n' + adet + ' ki\u015Fiye GER\u00C7EKTEN mail g\u00F6nderilecek. Bu geri al\u0131namaz.\n\n' +
      "Outlook'taki taslaklar\u0131n G\u00DCNCEL hali g\u00F6nderilir (sizin d\u00FCzeltmeleriniz korunur).\n\n" +
      'Onaylamak i\u00E7in b\u00FCy\u00FCk harflerle  GONDER  yaz\u0131n  (\u00D6 de\u011Fil, O):', '', ['Vazge\u00E7', 'Onayla']);
    if (onay === null || onay.trim() !== 'GONDER') { mesaj('\u0130ptal edildi. Hi\u00E7bir mail g\u00F6nderilmedi.'); return; }
    gonderToplu(secilen);
  } else if (islem === "S\u0130L (Silinmi\u015F \u00D6\u011Feler'e)") {
    var onay2 = metinSor(adet + " taslak Outlook'ta Silinmi\u015F \u00D6\u011Feler klas\u00F6r\u00FCne ta\u015F\u0131nacak (oradan geri alabilirsiniz).\n\n" +
      'Onaylamak i\u00E7in b\u00FCy\u00FCk harflerle  SIL  yaz\u0131n:', '', ['Vazge\u00E7', 'Onayla']);
    if (onay2 === null || onay2.trim() !== 'SIL') { mesaj('\u0130ptal edildi. Hi\u00E7bir taslak silinmedi.'); return; }
    silToplu(secilen, secilenAd);
  }
}

function kayittanCikar(id) {
  var a = kayitlariOku().filter(function (k) { return String(k.id) !== String(id); });
  kayitlariYaz(a);
}

function gonderToplu(secilen) {
  var adet = secilen.length, ok = 0, hata = 0, hatalar = [];
  bildir('G\u00F6nderim ba\u015Flad\u0131: ' + adet + ' mail. Outlook\'u kapatmay\u0131n.');
  for (var i = 0; i < adet; i++) {
    var k = secilen[i];
    var r = ol(['gonder', k.id, KAT, k.guncelKlasor || '']);
    if (parca(r)[0] !== 'OK' && !/DAMGA_YOK|KLASOR|-1743/.test(r)) {
      delay(1);                                      // bir kez daha dene
      r = ol(['gonder', k.id, KAT, k.guncelKlasor || '']);
    }
    var p = parca(r);
    if (p[0] === 'OK') {
      var adresler = (p[1] || '').split(';').filter(function (x) { return x.trim() !== ''; });
      if (adresler.length === 0) adresler = [k.guncelAlici || k.alici];
      adresler.forEach(function (a) { logla('GONDERILDI  ' + k.kaynak + '  ' + a.trim()); });
      kayittanCikar(k.id);
      ok++;
      if (AYAR.Bekleme > 0 && i < adet - 1) delay(AYAR.Bekleme);
    } else {
      hata++;
      var acik = r;
      if (/DAMGA_YOK/.test(r)) acik = 'TopluMail damgas\u0131 yok, atland\u0131';
      else if (/KLASOR/.test(r)) acik = 'Taslak art\u0131k Taslaklar klas\u00F6r\u00FCnde de\u011Fil, atland\u0131';
      else if (/-1728|-1719/.test(r)) acik = 'Taslak bulunamad\u0131 (silinmi\u015F ya da ta\u015F\u0131nm\u0131\u015F olabilir)';
      hatalar.push((k.guncelAlici || k.alici) + ': ' + kisalt(acik, 120));
      logla('HATA        ' + k.kaynak + '  ' + (k.guncelAlici || k.alici) + '  ' + String(r).replace(/\s+/g, ' '));
      if (/-1743/.test(r)) break;
    }
    if ((i + 1) % 10 === 0 && i + 1 < adet) bildir((i + 1) + ' / ' + adet + ' g\u00F6nderildi\u2026');
  }
  var metin = 'B\u0130TT\u0130.  ' + ok + ' mail g\u00F6nderildi, ' + hata + ' hata.';
  if (hata > 0) metin += "\n\nG\u00F6nderilemeyenler Taslaklar'da duruyor. Sorunu \u00E7\u00F6z\u00FCp tekrar deneyebilirsiniz.\n\n" +
    hatalar.slice(0, 6).join('\n') + (hatalar.length > 6 ? '\n...' : '') +
    "\n\nBir taslak Outlook'ta a\u00E7\u0131k bir pencerede duruyorsa kapat\u0131p tekrar deneyin.";
  metin += "\n\nG\u00F6nderilenler Outlook'un Giden Kutusu \u00FCzerinden gider; Giden Kutusu bo\u015Fal\u0131nca hepsi gitmi\u015F demektir." +
    '\n\nS\u0131radaki grup i\u00E7in: Taslak olu\u015Ftur > sonraki sayfa > sonra yine g\u00F6nder.';
  mesaj(metin, ['Tamam'], 'Tamam', hata > 0 ? 'caution' : 'note');
}

function silToplu(secilen, secilenAd) {
  var silindi = 0;
  secilen.forEach(function (k) {
    var r = ol(['sil', k.id, KAT]);
    if (parca(r)[0] === 'OK') { silindi++; kayittanCikar(k.id); }
  });
  logla('SILINDI     ' + secilenAd + '  ' + silindi + ' taslak');
  mesaj(silindi + " taslak Silinmi\u015F \u00D6\u011Feler'e ta\u015F\u0131nd\u0131.\nYanl\u0131\u015Fl\u0131kla sildiyseniz oradan Taslaklar'a geri s\u00FCr\u00FCkleyebilirsiniz.");
}

// ---------------------------------------------------------------------
// GELISMIS
// ---------------------------------------------------------------------
var AYAR_ETIKET = {
  Bekleme: 'Mailler aras\u0131 bekleme (saniye)',
  EnFazla: 'En fazla ka\u00E7 ki\u015Fi (0 = sayfan\u0131n tamam\u0131)',
  KonuYaz: 'Farkl\u0131 konu yaz (bo\u015F = \u015Fablonun konusu)',
  MukerrerKontrol: 'M\u00FCkerrer g\u00F6nderim kontrol\u00FC',
  EksikYerTutucuyuSil: "Excel'de kar\u015F\u0131l\u0131\u011F\u0131 olmayan yer tutucuyu sil",
  YaziRengi: "Yerine konan yaz\u0131n\u0131n rengi (windowtext / bo\u015F / #000000)",
  IsimleriDuzelt: 'B\u00DCY\u00DCK HARFL\u0130 isimleri d\u00FCzelt',
  Selamlama: "Yer tutucu yoksa en \u00FCste 'Merhaba X,' ekle",
  OledataEkle: 'oledata.mso ekini koru',
  GorselYontemi: 'G\u00F6rsel/ek kopyalama y\u00F6ntemi'
};
function ayarDegeriYazi(a) {
  var v = AYAR[a];
  if (typeof v === 'boolean') return v ? 'A\u00E7\u0131k' : 'Kapal\u0131';
  if (v === '') return '(bo\u015F)';
  return String(v);
}
function ayarlarMenu() {
  while (true) {
    var anahtarlar = Object.keys(AYAR_ETIKET);
    var ogeler = anahtarlar.map(function (a, i) { return (i + 1) + ')  ' + AYAR_ETIKET[a] + ':   ' + ayarDegeriYazi(a); });
    ogeler.push('Varsay\u0131lanlara d\u00F6n');
    var s = listedenSec(ogeler, 'Ayarlar (Windows s\u00FCr\u00FCm\u00FCndeki ayarlar\u0131n ayn\u0131s\u0131).\nDe\u011Fi\u015Ftirmek istedi\u011Finizi se\u00E7in:', 'De\u011Fi\u015Ftir');
    if (s === null) return;
    if (s === 'Varsay\u0131lanlara d\u00F6n') {
      if (mesaj('T\u00FCm ayarlar varsay\u0131lana d\u00F6ns\u00FCn m\u00FC?', ['Vazge\u00E7', 'Evet'], 'Vazge\u00E7') === 'Evet') {
        AYAR = Object.assign({}, TM.VARSAYILAN_AYARLAR); ayarlariKaydet();
      }
      continue;
    }
    var a = anahtarlar[parseInt(s, 10) - 1];
    var v = AYAR[a];
    if (typeof v === 'boolean') {
      var b = mesaj(AYAR_ETIKET[a] + '\n\n\u015Eu an: ' + ayarDegeriYazi(a), ['Vazge\u00E7', 'Kapal\u0131', 'A\u00E7\u0131k'], v ? 'A\u00E7\u0131k' : 'Kapal\u0131');
      if (b === 'A\u00E7\u0131k') AYAR[a] = true; else if (b === 'Kapal\u0131') AYAR[a] = false;
    } else if (a === 'GorselYontemi') {
      var y = listedenSec([
        'otomatik  \u2014  \u00F6nerilen: ekli \u015Fablonda Outlook\'un iletme y\u00F6ntemi',
        'ilet  \u2014  Outlook\'un kendi iletme komutuyla kopyala (CID korunur)',
        'veri  \u2014  g\u00F6rselleri do\u011Frudan HTML i\u00E7ine g\u00F6m',
        'dosya  \u2014  g\u00F6rselleri yerel dosyadan ba\u011Fla'
      ], 'G\u00F6rsel ve ek kopyalama y\u00F6ntemi:\n(Logo g\u00F6r\u00FCnmezse buray\u0131 de\u011Fi\u015Ftirip kendinize test edin.)');
      if (y) AYAR[a] = y.split(' ')[0];
    } else if (typeof v === 'number') {
      var t = metinSor(AYAR_ETIKET[a] + ':', String(v));
      if (t !== null && /^\s*\d+\s*$/.test(t)) AYAR[a] = parseInt(t, 10);
    } else {
      var t2 = metinSor(AYAR_ETIKET[a] + ':', String(v));
      if (t2 !== null) AYAR[a] = t2.trim();
    }
    ayarlariKaydet();
  }
}

// Kontrol raporu (Windows'taki Kontrol.bat): hicbir sey gondermez/olusturmaz
function kontrolRaporu() {
  var r = [];
  r.push('TOPLUMAIL KONTROL RAPORU   ' + TM.zaman());
  r.push('S\u00FCr\u00FCm: ' + TM.SURUM);
  r.push('Veri klas\u00F6r\u00FC: ' + VERI);
  r.push('');
  r.push('---------- OUTLOOK ----------');
  var calisiyor = false;
  try { calisiyor = Application('Microsoft Outlook').running(); } catch (e) { r.push('Microsoft Outlook bulunamad\u0131.'); }
  r.push('Yeni Outlook ayar\u0131 a\u00E7\u0131k m\u0131: ' + (yeniOutlookMu() ? 'EVET (Legacy Outlook gerekli)' : 'hay\u0131r / bilinmiyor'));
  if (calisiyor) {
    var d = ol(['durum']);
    var p = parca(d);
    if (p[0] === 'OK') {
      r.push('Outlook s\u00FCr\u00FCm\u00FC: ' + p[1] + '   \u2014 otomasyon \u00C7ALI\u015EIYOR (Legacy Outlook)');
      r.push('Se\u00E7ili \u00F6\u011Fe say\u0131s\u0131: ' + p[2]);
    } else r.push('Otomasyon \u00C7ALI\u015EMIYOR: ' + d + '\n' + YENI_OUTLOOK_METNI);
  } else r.push("Outlook a\u00E7\u0131k de\u011Fil.");
  r.push('');
  r.push('---------- L\u0130STE DOSYALARI ----------');
  listeDosyalari().forEach(function (ad) {
    r.push('DOSYA: ' + ad);
    try {
      var sayfalar = /\.csv$/i.test(ad) ? [{ ad: '(csv)', kisiler: csvOku(VERI + '/' + ad) }] : xlsxOku(VERI + '/' + ad);
      sayfalar.forEach(function (s) {
        r.push("   Sayfa '" + s.ad + "'   (" + s.kisiler.length + ' ki\u015Fi)');
        if (!s.kisiler.length) return;
        r.push('      S\u00FCtun ba\u015Fl\u0131klar\u0131: ' + s.kisiler[0].map(function (x) { return '[' + x[0] + ']'; }).join(' '));
        var m = TM.mevcutSutunlar(s.kisiler[0]);
        Object.keys(TM.YER_TUTUCULAR).forEach(function (yt) {
          var hedef = TM.YER_TUTUCULAR[yt];
          r.push('      ' + (yt + '          ').substring(0, 10) + ' -> ' + hedef + (m[hedef] ? ' s\u00FCtunu VAR' :
            ' s\u00FCtunu YOK  (kabul edilen ba\u015Fl\u0131k: ' + [hedef].concat(TM.SUTUN_ESLERI[hedef]).join(' / ') + ')'));
        });
        if (!TM.epostaBul(s.kisiler[0]).var) r.push('      !! E-posta s\u00FCtunu bulunamad\u0131');
      });
    } catch (e) { r.push('   okunamad\u0131: ' + e.message); }
  });
  r.push('');
  r.push("---------- OUTLOOK'TA SE\u00C7\u0130L\u0130 MA\u0130L ----------");
  if (calisiyor && parca(ol(['durum']))[0] === 'OK') {
    var sab = sablonAl();
    if (sab) {
      r.push('Konu : ' + sab.konu);
      r.push('HTML : ' + sab.html.length + ' karakter');
      r.push('Ek   : ' + sab.ekSayi + '  (' + sab.ekler.map(function (e) { return e.ad + (e.yol ? '' : ' [okunamad\u0131]'); }).join(', ') + ')');
      ['[Name]', '[Company]', '[Title]'].forEach(function (yt) {
        var duz = sab.html.toLowerCase().indexOf(yt.toLowerCase()) >= 0;
        var tol = TM.ytVarMi(sab.html, yt);
        r.push('   ' + (yt + '          ').substring(0, 10) + (tol ? ' MA\u0130LDE VAR' + (duz ? '' : '   (Word b\u00F6lm\u00FC\u015F, tolerans ile bulundu)') : ' mailde YOK'));
      });
      ['[\u0130sim Soyisim]', '[Ad Soyad]', '[Firma]', '[\u015Eirket]', '[Unvan]', '{{NAME}}', '{{SIRKET}}'].forEach(function (eski) {
        if (TM.ytVarMi(sab.html, eski)) r.push("   UYARI: mailde h\u00E2l\u00E2 '" + eski + "' yaz\u0131yor. Bu art\u0131k TANINMIYOR.");
      });
    } else r.push('Se\u00E7ili mail yok.');
  }
  r.push('');
  r.push('---------- TASLAKLAR ----------');
  r.push('Kay\u0131tl\u0131 TopluMail tasla\u011F\u0131: ' + kayitlariOku().length);
  var dosya = VERI + '/kontrol_raporu.txt';
  yaz(dosya, '\uFEFF' + r.join('\n'));
  try { sh('/usr/bin/open -e ' + q(dosya)); } catch (e) { mesaj(r.join('\n')); }
}

function gelismisMenu() {
  while (true) {
    var A = 'Kontrol raporu  (hi\u00E7bir \u015Fey g\u00F6ndermez)', B = 'Ayarlar', C = 'Liste klas\u00F6r\u00FCn\u00FC a\u00E7 (Belgeler > TopluMail)',
      D = 'G\u00F6nderim g\u00FCnl\u00FC\u011F\u00FCn\u00FC a\u00E7', E = 'Kullan\u0131m k\u0131lavuzunu a\u00E7', F = 'Ge\u00E7ici dosyalar\u0131 temizle', G = '\u2190 Ana men\u00FC';
    var s = listedenSec([A, B, C, D, E, F, G], 'Geli\u015Fmi\u015F', 'A\u00E7');
    if (s === null || s === G) return;
    if (s === A) kontrolRaporu();
    else if (s === B) ayarlarMenu();
    else if (s === C) sh('/usr/bin/open ' + q(VERI));
    else if (s === D) { if (!varMi(LOG)) yaz(LOG, '\uFEFF'); sh('/usr/bin/open -e ' + q(LOG)); }
    else if (s === E) sh('/usr/bin/open -e ' + q(RES + '/KULLANIM_KILAVUZU_MAC.txt'));
    else if (s === F) {
      if (kayitlariOku().length > 0 && mesaj("Bekleyen TopluMail taslaklar\u0131 var. Ge\u00E7ici dosyalar yaln\u0131zca 'veri/dosya' y\u00F6nteminde " +
        'g\u00F6rseller i\u00E7in kullan\u0131l\u0131r. Yine de temizlensin mi?', ['Vazge\u00E7', 'Temizle'], 'Vazge\u00E7') !== 'Temizle') continue;
      try { sh('/bin/rm -rf ' + q(CALISMA) + ' ' + q(ev() + '/Downloads/.TopluMail_gecici')); dizin(CALISMA); } catch (e) { }
      mesaj('Temizlendi.');
    }
  }
}

// ---------------------------------------------------------------------
// ANA MENU
// ---------------------------------------------------------------------
function run(argv) {
  RES = (argv && argv[0]) ? argv[0] : ObjC.unwrap($.NSFileManager.defaultManager.currentDirectoryPath);
  (0, eval)(oku(RES + '/core.js'));
  var ilk = veriHazirla();
  ayarlariYukle();
  if (ilk) {
    var listeler = listeDosyalari();
    var b = mesaj("TopluMail'e ho\u015F geldiniz.\n\nListe klas\u00F6r\u00FCn\u00FCz:  Belgeler > TopluMail\n\n" +
      (listeler.length ? 'Bulunan listeler: ' + listeler.join(', ') + '\n\n' :
        "Windows'taki liste.xlsx, liste_kisisel.xlsx gibi Excel dosyalar\u0131n\u0131z\u0131 ve gonderim_log.txt dosyan\u0131z\u0131 bu klas\u00F6re kopyalay\u0131n " +
        '(g\u00FCnl\u00FCk, m\u00FCkerrer g\u00F6nderim korumas\u0131n\u0131n devam etmesini sa\u011Flar).\n\n') +
      "\u00D6nemli: Outlook 'Legacy Outlook' modunda a\u00E7\u0131k olmal\u0131.", ['Klas\u00F6r\u00FC a\u00E7', 'Devam'], 'Devam');
    if (b === 'Klas\u00F6r\u00FC a\u00E7') sh('/usr/bin/open ' + q(VERI));
  }
  while (true) {
    var A = '1 \u00B7  Taslak olu\u015Ftur', B = '2 \u00B7  Taslaklar\u0131 g\u00F6nder / sil', C = 'Geli\u015Fmi\u015F\u2026';
    var s = listedenSec([A, B, C],
      "1. Outlook'u a\u00E7\u0131n, \u015Fablon maile bir kez t\u0131klay\u0131n\n" +
      "2. 'Taslak olu\u015Ftur' \u2192 Excel listesi \u2192 grup\n" +
      "3. Outlook > Taslaklar'da kontrol edin (d\u00FCzeltebilirsiniz)\n" +
      "4. 'Taslaklar\u0131 g\u00F6nder' \u2192 GONDER yazarak onaylay\u0131n", 'Devam');
    if (s === null) return;
    try {
      if (s === A) taslakOlustur();
      else if (s === B) gonderMenu();
      else if (s === C) gelismisMenu();
    } catch (e) {
      hataGoster('Beklenmeyen bir hata oldu.', String(e && e.message ? e.message : e));
    }
  }
}
