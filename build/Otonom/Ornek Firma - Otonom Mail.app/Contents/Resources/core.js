// =====================================================================
//  TOPLU MAIL (Mac) - CEKIRDEK MANTIK
//  Windows'taki TopluMail.ps1 / Gonder.ps1 mantiginin BIREBIR karsiligi.
//  Bu dosya Outlook'a ve ekrana dokunmaz; sadece veri isler.
//  (Hem Mac'te JXA icinde hem de testlerde Node ile calisir.)
// =====================================================================
(function (root) {
  'use strict';

  const SURUM = 'Mac 2026-12-02 / 1';

  // ---- Varsayilan ayarlar (Windows'taki TopluMail.ps1 ust kismi) ----
  const VARSAYILAN_AYARLAR = {
    KonuYaz: '',                 // "" = sablondaki konu
    Bekleme: 2,                  // mailler arasi saniye
    EnFazla: 0,                  // 0 = sayfanin tamami
    Selamlama: false,            // yer tutucu yoksa "Merhaba X," ekle
    MukerrerKontrol: true,       // ayni sayfa + konu tekrar islenirse uyar
    EksikYerTutucuyuSil: true,   // Excel'de karsiligi olmayan yer tutucuyu sil
    YaziRengi: 'windowtext',     // yerine konan yazinin rengi
    OledataEkle: false,          // Word artigi oledata.mso eklensin mi
    IsimleriDuzelt: false,       // AMNEH JABER -> Amneh Jaber
    GorselYontemi: 'otomatik'    // otomatik | ilet | veri | dosya
  };

  // Yalnizca bu uc yer tutucu taninir.
  const YER_TUTUCULAR = { '[Name]': 'ADSOYAD', '[Company]': 'SIRKET', '[Title]': 'UNVAN' };
  const SUTUN_ESLERI = { ADSOYAD: ['NAME'], SIRKET: ['COMPANY'], UNVAN: ['TITLE'] };
  const STANDART_ADLAR = ['ADSOYAD', 'SIRKET', 'UNVAN'];
  const ISIM_ALANLARI = ['AD', 'SOYAD', 'ADSOYAD', 'NAME'];

  const DAMGA_KATEGORI = 'TopluMail';
  const EPOSTA_SUTUN_RX = /ma[i\u0130]l|posta|adres|e-?posta/i;

  // ------------------------------------------------------------------
  // Kucuk yardimcilar
  // ------------------------------------------------------------------
  function ust(s) { return String(s).trim().toUpperCase(); }   // ToUpperInvariant karsiligi
  function rxKacis(s) { return s.replace(/[.*+?^${}()|[\]\\\/-]/g, '\\$&'); }
  function htmlKacis(t) {
    return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function iki(n) { return (n < 10 ? '0' : '') + n; }
  function zaman(d) {
    d = d || new Date();
    return d.getFullYear() + '-' + iki(d.getMonth() + 1) + '-' + iki(d.getDate()) + ' ' +
      iki(d.getHours()) + ':' + iki(d.getMinutes()) + ':' + iki(d.getSeconds());
  }
  function partiKimlik(d) { return zaman(d).substring(0, 16); }   // yyyy-MM-dd HH:mm

  // Kisi = sutun sirasini koruyan [baslik, deger] ciftleri
  function kisiDeger(kisi, baslik) {
    for (const [b, v] of kisi) if (b === baslik) return v;
    return undefined;
  }
  function kisiEkle(kisi, baslik, deger) {
    for (const p of kisi) if (p[0] === baslik) { p[1] = deger; return; }
    kisi.push([baslik, deger]);
  }

  // ------------------------------------------------------------------
  // XLSX OKUYUCU  (Excel gerekmez; dosya zip/XML olarak okunur)
  // ------------------------------------------------------------------
  function xmlCoz(s) {
    if (s == null) return '';
    s = s.replace(/&#x([0-9a-fA-F]+);/g, (m, h) => String.fromCodePoint(parseInt(h, 16)))
         .replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(parseInt(d, 10)))
         .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
         .replace(/&apos;/g, "'").replace(/&amp;/g, '&');
    // Excel'in _x000D_ kacislari
    return s.replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));
  }
  function nitelik(etiket, ad) {
    const m = new RegExp('(?:^|\\s)(?:[\\w-]+:)?' + ad + '\\s*=\\s*("([^"]*)"|\'([^\']*)\')').exec(etiket);
    return m ? xmlCoz(m[2] !== undefined ? m[2] : m[3]) : null;
  }
  function metinTopla(xml) {   // <t>...</t> parcalarini birlestir, fonetik (<rPh>) haric
    xml = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
    let sonuc = '';
    const rx = /<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>|<(?:\w+:)?t(?:\s[^>]*)?\/>/g;
    let m;
    while ((m = rx.exec(xml))) sonuc += xmlCoz(m[1] || '');
    return sonuc;
  }
  function paylasilanMetinler(xml) {
    const liste = [];
    if (!xml) return liste;
    const rx = /<(?:\w+:)?si\b[^>]*>([\s\S]*?)<\/(?:\w+:)?si>|<(?:\w+:)?si\b[^>]*\/>/g;
    let m;
    while ((m = rx.exec(xml))) liste.push(metinTopla(m[1] || ''));
    return liste;
  }
  function sutunNo(ref) {
    const m = /^([A-Z]+)/.exec(ref || '');
    if (!m) return -1;
    let n = 0;
    for (const ch of m[1]) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  function sayfaHucreleri(xml, paylasilan) {
    const hucreler = [];   // {r, c, v}
    const satirRx = /<(?:\w+:)?row\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?row>/g;
    let sm, sonSatir = 0;
    while ((sm = satirRx.exec(xml))) {
      const rAt = nitelik(sm[1], 'r');
      const r = rAt ? parseInt(rAt, 10) - 1 : sonSatir;
      sonSatir = r + 1;
      const hucreRx = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
      let hm, sonSutun = 0;
      while ((hm = hucreRx.exec(sm[2]))) {
        const at = hm[1], ic = hm[2] || '';
        const ref = nitelik(at, 'r');
        const c = ref ? sutunNo(ref) : sonSutun;
        sonSutun = c + 1;
        const t = nitelik(at, 't') || 'n';
        let v = '';
        if (t === 'inlineStr') {
          const is = /<(?:\w+:)?is\b[^>]*>([\s\S]*?)<\/(?:\w+:)?is>/.exec(ic);
          v = is ? metinTopla(is[1]) : '';
        } else {
          const vm = /<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/.exec(ic);
          const ham = vm ? xmlCoz(vm[1]) : '';
          if (t === 's') v = ham === '' ? '' : (paylasilan[parseInt(ham, 10)] || '');
          else if (t === 'b') v = ham === '1' ? 'True' : (ham === '0' ? 'False' : ham);
          else v = ham;
        }
        hucreler.push({ r: r, c: c, v: v });
      }
    }
    return hucreler;
  }
  // Windows'taki UsedRange mantigi: ilk dolu satir = basliklar,
  // basligi bos sutunlar atlanir, tamamen bos satirlar atlanir.
  function hucrelerdenKisiler(hucreler) {
    const dolu = hucreler.filter(h => String(h.v).trim() !== '');
    if (dolu.length === 0) return [];
    let r1 = Infinity, r2 = -1, c1 = Infinity, c2 = -1;
    for (const h of dolu) {
      r1 = Math.min(r1, h.r); r2 = Math.max(r2, h.r);
      c1 = Math.min(c1, h.c); c2 = Math.max(c2, h.c);
    }
    const tablo = {};
    for (const h of hucreler) { (tablo[h.r] = tablo[h.r] || {})[h.c] = h.v; }
    const basliklar = [];
    for (let c = c1; c <= c2; c++) basliklar.push(String((tablo[r1] || {})[c] || '').trim());
    const kisiler = [];
    for (let r = r1 + 1; r <= r2; r++) {
      const satir = tablo[r] || {};
      const kisi = [];
      let bos = true;
      for (let c = c1; c <= c2; c++) {
        const ad = basliklar[c - c1];
        if (ad === '') continue;
        const deger = String(satir[c] == null ? '' : satir[c]).trim();
        if (deger !== '') bos = false;
        kisiEkle(kisi, ad, deger);
      }
      if (!bos) kisiler.push(kisi);
    }
    return kisiler;
  }
  // dosyaOku(yolIcinde) -> metin ya da null  (xl/workbook.xml gibi)
  function xlsxSayfalari(dosyaOku) {
    const wb = dosyaOku('xl/workbook.xml');
    if (!wb) throw new Error('Excel dosyasi okunamadi (workbook.xml yok).');
    const rels = dosyaOku('xl/_rels/workbook.xml.rels') || '';
    const hedefler = {};
    const relRx = /<(?:\w+:)?Relationship\b([^>]*)\/?>/g;
    let m;
    while ((m = relRx.exec(rels))) {
      const id = nitelik(m[1], 'Id'), hedef = nitelik(m[1], 'Target');
      if (id && hedef) hedefler[id] = hedef;
    }
    const paylasilan = paylasilanMetinler(dosyaOku('xl/sharedStrings.xml'));
    const sayfalar = [];
    const sayfaRx = /<(?:\w+:)?sheet\b([^>]*)\/?>/g;
    let no = 0;
    while ((m = sayfaRx.exec(wb))) {
      no++;
      const ad = nitelik(m[1], 'name');
      const rid = nitelik(m[1], 'id');
      let hedef = (rid && hedefler[rid]) || ('worksheets/sheet' + no + '.xml');
      hedef = hedef.replace(/\\/g, '/');
      const yol = hedef.charAt(0) === '/' ? hedef.substring(1) : 'xl/' + hedef.replace(/^\.\//, '');
      const xml = dosyaOku(yol);
      if (xml == null) continue;   // grafik sayfasi vb.
      sayfalar.push({ ad: ad, kisiler: hucrelerdenKisiler(sayfaHucreleri(xml, paylasilan)) });
    }
    return sayfalar;
  }

  // ------------------------------------------------------------------
  // CSV OKUYUCU  (liste.csv)  -  ayirac: ; varsa ;  sonra TAB  yoksa ,
  // ------------------------------------------------------------------
  function csvSatirBol(satir, ayirac) {
    const alanlar = [];
    let alan = '', tirnak = false;
    for (let i = 0; i < satir.length; i++) {
      const ch = satir[i];
      if (tirnak) {
        if (ch === '"') {
          if (satir[i + 1] === '"') { alan += '"'; i++; } else tirnak = false;
        } else alan += ch;
      } else if (ch === '"') tirnak = true;
      else if (ch === ayirac) { alanlar.push(alan); alan = ''; }
      else alan += ch;
    }
    alanlar.push(alan);
    return alanlar;
  }
  function csvKisiler(metin) {
    if (metin.charCodeAt(0) === 0xFEFF) metin = metin.substring(1);
    const satirlar = metin.split(/\r?\n/).filter(s => s.trim() !== '');
    if (satirlar.length < 2) return [];
    let ayirac = ',';
    if (satirlar[0].indexOf(';') >= 0) ayirac = ';';
    else if (satirlar[0].indexOf('\t') >= 0) ayirac = '\t';
    const basliklar = csvSatirBol(satirlar[0], ayirac).map((b, i) => b.trim() === '' ? 'H' + (i + 1) : b.trim());
    const kisiler = [];
    for (let i = 1; i < satirlar.length; i++) {
      const alanlar = csvSatirBol(satirlar[i], ayirac);
      const kisi = [];
      basliklar.forEach((b, j) => kisiEkle(kisi, b, alanlar[j] === undefined ? '' : alanlar[j]));
      kisiler.push(kisi);
    }
    return kisiler;
  }

  // ------------------------------------------------------------------
  // YER TUTUCULAR  -  Word'un bolmesine dayanikli arama
  //   <span>Sayin [</span><span>Name],</span>  ->  yine bulunur
  // ------------------------------------------------------------------
  const ARA = '(?:<[^>]*>|&nbsp;)*';
  function ytDesen(yt) { return yt.split('').map(rxKacis).join(ARA); }
  function ytVarMi(html, yt) { return new RegExp(ytDesen(yt), 'i').test(html); }
  function ytDegistir(html, yt, deger) {
    return html.replace(new RegExp(ytDesen(yt), 'gi'), () => deger);
  }

  // Excel basliklarindan hangi standart alanlar mevcut?
  function mevcutSutunlar(ilkKisi) {
    const set = {};
    for (const [b] of ilkKisi) set[ust(b)] = true;
    for (const std of STANDART_ADLAR) {
      if (set[std]) continue;
      for (const alt of SUTUN_ESLERI[std]) if (set[alt]) { set[std] = true; break; }
    }
    if (set.AD || set.SOYAD) set.ADSOYAD = true;
    return set;
  }

  function yerTutucuRaporu(html, kisiler, ayar) {
    const mevcut = mevcutSutunlar(kisiler[0] || []);
    const satirlar = [];
    let eksikVar = false;
    for (const yt of Object.keys(YER_TUTUCULAR)) {
      if (!ytVarMi(html, yt)) continue;
      const hedef = YER_TUTUCULAR[yt];
      if (mevcut[hedef]) satirlar.push({ ok: true, metin: yt + '  ->  Excel sutunu: ' + hedef });
      else if (ayar.EksikYerTutucuyuSil) {
        satirlar.push({ ok: true, uyari: true, metin: yt + "  ->  Excel'de '" + hedef + "' sutunu yok, MAILDEN SILINECEK" });
        eksikVar = true;
      } else {
        satirlar.push({ ok: false, metin: yt + "  ->  !! Excel'de '" + hedef + "' sutunu YOK, mailde OLDUGU GIBI kalacak" });
        eksikVar = true;
      }
    }
    return { satirlar: satirlar, eksikVar: eksikVar };
  }

  // AMNEH JABER -> Amneh Jaber   (Turkce I/i kurallari)
  function duzgunIsim(t) {
    if (t == null || String(t).trim() === '') return t;
    const kucuk = String(t).toLocaleLowerCase('tr-TR');
    return kucuk.replace(/(^|[\s\-.,;:\/(])(\p{L})/gu, (m, a, h) => a + h.toLocaleUpperCase('tr-TR'));
  }

  function epostaBul(kisi) {
    for (const [b, v] of kisi) if (EPOSTA_SUTUN_RX.test(b)) return { var: true, adres: String(v).trim() };
    return { var: false, adres: '' };
  }

  function etiketler(kisi, ayar) {
    const e = {};
    for (const [b, v] of kisi) {
      const ad = ust(b);
      if (ad === '') continue;
      e[ad] = String(v).trim();
    }
    for (const std of STANDART_ADLAR) {
      if ((e[std] || '').trim() !== '') continue;
      for (const alt of SUTUN_ESLERI[std]) {
        if (e[alt] !== undefined && e[alt].trim() !== '') { e[std] = e[alt].trim(); break; }
      }
    }
    if ((e.ADSOYAD || '').trim() === '') {
      const birlesik = ((e.AD || '') + ' ' + (e.SOYAD || '')).trim();
      if (birlesik !== '') e.ADSOYAD = birlesik;
    }
    if (ayar.IsimleriDuzelt) {
      for (const a of ISIM_ALANLARI) if (e[a] !== undefined) e[a] = duzgunIsim(e[a]);
    }
    return e;
  }

  // Bir kisi icin govdeyi uretir (TopluMail.ps1 bolum 7)
  function govdeUret(sablonHtml, kisi, ayar) {
    const e = etiketler(kisi, ayar);
    let govde = sablonHtml, degisti = false;
    for (const yt of Object.keys(YER_TUTUCULAR)) {
      const hedef = YER_TUTUCULAR[yt];
      let karsilik = e[hedef] !== undefined ? String(e[hedef]) : null;
      if (karsilik === null) {
        if (!ayar.EksikYerTutucuyuSil) continue;
        karsilik = '';
      }
      if (ytVarMi(govde, yt)) {
        let yazilacak = htmlKacis(karsilik);
        if (ayar.YaziRengi !== '' && karsilik !== '') {
          yazilacak = "<span style='color:" + ayar.YaziRengi + "'>" + yazilacak + '</span>';
        }
        govde = ytDegistir(govde, yt, yazilacak);
        degisti = true;
      }
    }
    let isim = '';
    if (e.ADSOYAD !== undefined) isim = e.ADSOYAD;
    else if (e.AD !== undefined) isim = e.AD;
    if (ayar.Selamlama && !degisti && isim !== '') {
      const stil = 'font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#000000;';
      const ek = '<p id="tm-selam" style="' + stil + '">Merhaba ' + htmlKacis(isim) + ',</p>';
      const m = /<body[^>]*>/i.exec(govde);
      govde = m ? govde.substring(0, m.index + m[0].length) + ek + govde.substring(m.index + m[0].length) : ek + govde;
    }
    return { html: govde, degisti: degisti };
  }

  // Onceki gonderimden kalan otomatik selamlama satirini temizle
  function selamTemizle(html) {
    const desenler = [
      /<p[^>]*id="tm-selam"[^>]*>[\s\S]*?<\/p>/gi,
      /<p style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#000000;">\s*Merhaba[^<]{0,60}<\/p>/gi
    ];
    let n = 0;
    for (const d of desenler) {
      const es = html.match(d);
      if (es) { n += es.length; html = html.replace(d, ''); }
    }
    return { html: html, sayi: n };
  }

  // Duz metin sablon gelirse HTML'e cevir (Windows HTMLBody bunu kendisi yapar)
  function htmlMi(s) { return /<\s*(html|body|div|p|table|span|br)\b/i.test(s || ''); }
  function duzMetindenHtml(s) {
    return '<html><body><div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">' +
      htmlKacis(s || '').replace(/\r\n|\r|\n/g, '<br>') + '</div></body></html>';
  }

  // ------------------------------------------------------------------
  // GUNLUK ve MUKERRER GONDERIM KONTROLU  (Windows ile ayni bicim)
  //   2026-09-17 10:00:02  GONDERILDI  liste.xlsx > Grup1 | Konu  adres@x.com
  // ------------------------------------------------------------------
  function logSatiri(mesaj, d) { return zaman(d) + '  ' + mesaj; }
  function partiAnahtari(kaynakAdi, konu) { return kaynakAdi + ' | ' + konu; }
  function gonderilmisler(logMetni, anahtar) {
    const adresler = {};
    let sayi = 0, sonZaman = '';
    if (!logMetni) return { adresler: adresler, sayi: 0, sonZaman: '' };
    if (logMetni.charCodeAt(0) === 0xFEFF) logMetni = logMetni.substring(1);
    for (const satir of logMetni.split(/\r?\n/)) {
      const m = /^(\S+ \S+)\s+GONDERILDI\s+(.+)$/.exec(satir);
      if (!m) continue;
      const rest = m[2].trim();
      const par = rest.split(/\s+/);
      if (par.length < 2) continue;
      const adr = par[par.length - 1].trim();
      const kaynak = rest.substring(0, rest.length - adr.length).trim();
      if (kaynak !== anahtar) continue;
      const a = adr.toLowerCase();
      if (a !== '') {
        if (!adresler[a]) sayi++;
        adresler[a] = true;
        sonZaman = m[1];
      }
    }
    return { adresler: adresler, sayi: sayi, sonZaman: sonZaman };
  }
  function gonderilenleriAyikla(kisiler, adresler) {
    return kisiler.filter(k => !adresler[epostaBul(k).adres.toLowerCase()]);
  }

  // ------------------------------------------------------------------
  // EKLER ve GOMULU GORSELLER
  // ------------------------------------------------------------------
  function rfc2047(s) {
    if (!s) return s;
    return s.replace(/=\?([^?]+)\?([BbQq])\?([^?]*)\?=/g, (m, cs, enc, veri) => {
      try {
        let baytlar;
        if (enc.toUpperCase() === 'B') baytlar = base64Bayt(veri);
        else baytlar = qBayt(veri.replace(/_/g, ' '));
        return baytCoz(baytlar, cs);
      } catch (e) { return m; }
    }).replace(/\?=\s+=\?/g, '');
  }
  function base64Bayt(b64) {
    const alf = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
    const temiz = b64.replace(/[^A-Za-z0-9+/]/g, '');
    const out = [];
    let tampon = 0, bit = 0;
    for (const ch of temiz) {
      tampon = (tampon << 6) | alf.indexOf(ch); bit += 6;
      if (bit >= 8) { bit -= 8; out.push((tampon >> bit) & 255); }
    }
    return out;
  }
  function qBayt(s) {
    const out = [];
    for (let i = 0; i < s.length; i++) {
      if (s[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(s.substr(i + 1, 2))) { out.push(parseInt(s.substr(i + 1, 2), 16)); i += 2; }
      else out.push(s.charCodeAt(i) & 255);
    }
    return out;
  }
  const CP1254_EK = { 0xD0: '\u011E', 0xDD: '\u0130', 0xDE: '\u015E', 0xF0: '\u011F', 0xFD: '\u0131', 0xFE: '\u015F' };
  function baytCoz(b, cs) {
    cs = (cs || '').toLowerCase();
    if (cs === 'utf-8' || cs === 'utf8') {
      let s = '';
      for (let i = 0; i < b.length;) {
        const c = b[i];
        if (c < 0x80) { s += String.fromCharCode(c); i++; }
        else if (c >= 0xF0) { s += String.fromCodePoint(((c & 7) << 18) | ((b[i + 1] & 63) << 12) | ((b[i + 2] & 63) << 6) | (b[i + 3] & 63)); i += 4; }
        else if (c >= 0xE0) { s += String.fromCharCode(((c & 15) << 12) | ((b[i + 1] & 63) << 6) | (b[i + 2] & 63)); i += 3; }
        else { s += String.fromCharCode(((c & 31) << 6) | (b[i + 1] & 63)); i += 2; }
      }
      return s;
    }
    // iso-8859-9 / windows-1254 / latin1
    return b.map(c => (CP1254_EK[c] && /8859-9|1254|turkish/.test(cs)) ? CP1254_EK[c] : String.fromCharCode(c)).join('');
  }
  function basliklariAyir(blok) {
    const satirlar = blok.replace(/\r\n/g, '\n').split('\n');
    const h = {};
    let son = null;
    for (const s of satirlar) {
      if (/^[ \t]/.test(s) && son) { h[son] += ' ' + s.trim(); continue; }
      const m = /^([\w-]+)\s*:\s*(.*)$/.exec(s);
      if (m) { son = m[1].toLowerCase(); h[son] = (h[son] ? h[son] + ', ' : '') + m[2]; }
    }
    return h;
  }
  function parametre(baslikDeger, ad) {
    if (!baslikDeger) return null;
    // RFC 2231: filename*=utf-8''... ya da filename*0=...
    const yildiz = new RegExp(ad + "\\*(?:0\\*?)?\\s*=\\s*([^;]+)", 'i').exec(baslikDeger);
    if (yildiz) {
      let v = yildiz[1].trim().replace(/^"|"$/g, '');
      const m = /^([^']*)'[^']*'(.*)$/.exec(v);
      if (m) { try { return baytCoz(qBayt(m[2].replace(/%([0-9A-Fa-f]{2})/g, '=$1')), m[1] || 'utf-8'); } catch (e) { return m[2]; } }
      return v;
    }
    const m = new RegExp('(?:^|;)\\s*' + ad + '\\s*=\\s*("([^"]*)"|([^;]+))', 'i').exec(baslikDeger);
    if (!m) return null;
    return rfc2047((m[2] !== undefined ? m[2] : m[3]).trim());
  }
  // Ham MIME'den ek parcalarinin Content-ID / dosya adi bilgisini cikarir
  // (govde cozulmez; sadece basliklar okunur)
  function mimeEkParcalari(kaynak) {
    const parcalar = [];
    if (!kaynak) return parcalar;
    kaynak = kaynak.replace(/\r\n/g, '\n');
    function isle(metin) {
      const ayir = metin.indexOf('\n\n');
      const bas = basliklariAyir(ayir >= 0 ? metin.substring(0, ayir) : metin);
      const govde = ayir >= 0 ? metin.substring(ayir + 2) : '';
      const ct = bas['content-type'] || 'text/plain';
      const sinir = parametre(ct, 'boundary');
      if (/^\s*multipart\//i.test(ct) && sinir) {
        const bolumler = govde.split(new RegExp('\\n?--' + rxKacis(sinir) + '(?:--)?[ \\t]*\\n?'));
        for (let i = 1; i < bolumler.length; i++) if (bolumler[i].trim() !== '') isle(bolumler[i]);
        return;
      }
      const cd = bas['content-disposition'] || '';
      const cidHam = (bas['content-id'] || '').trim();
      const ad = parametre(cd, 'filename') || parametre(ct, 'name') || '';
      const tip = ct.split(';')[0].trim().toLowerCase();
      const metinGovde = /^text\/(html|plain)$/.test(tip) && !/attachment/i.test(cd) && ad === '';
      if (metinGovde) return;
      parcalar.push({ cid: cidHam.replace(/^<|>$/g, ''), ad: ad, tip: tip, satirIci: /inline/i.test(cd) });
    }
    isle(kaynak);
    return parcalar;
  }
  function cidListesi(html) {
    const set = [];
    const rx = /cid:([^"'\s)>]+)/gi;
    let m;
    while ((m = rx.exec(html || ''))) {
      let c = m[1];
      try { c = decodeURIComponent(c); } catch (e) { }
      if (set.indexOf(c) < 0) set.push(c);
    }
    return set;
  }
  // Outlook'tan kaydedilen ekleri (sirasiyla) MIME bilgisi ve HTML ile eslestirir.
  //   ekler: [{no, ad, yol}]   -> her birine cid / gomulu / atla bilgisi ekler
  function ekleriSiniflandir(ekler, html, kaynak, ayar) {
    const cidler = cidListesi(html);
    const mime = mimeEkParcalari(kaynak);
    const kullanilanMime = {};
    const sonuc = [];
    ekler.forEach((ek, i) => {
      let ad = ek.ad || ('ek' + (i + 1) + '.dat');
      // eski surumlerin "001_" oneki
      const onek = /^\d{3}_(.+)$/.exec(ad);
      if (onek && (/\.mso$/i.test(onek[1]) || /^image/i.test(onek[1]))) ad = onek[1];
      // MIME parcasi: once ada gore, olmazsa siraya gore
      let mp = null;
      for (let j = 0; j < mime.length; j++) {
        if (!kullanilanMime[j] && mime[j].ad && mime[j].ad === ek.ad) { mp = mime[j]; kullanilanMime[j] = true; break; }
      }
      if (!mp && mime[i] && !kullanilanMime[i]) { mp = mime[i]; kullanilanMime[i] = true; }
      let cid = mp ? mp.cid : '';
      // MIME yoksa Outlook kaliplarina gore tahmin: cid:image001.png@01DC...
      if (!cid) {
        for (const c of cidler) {
          const kok = c.split('@')[0];
          if (c === ad || kok === ad) { cid = c; break; }
        }
      }
      const govdedeGeciyor = cid !== '' && cidler.indexOf(cid) >= 0;
      const oledata = /oledata/i.test(ad);
      let durum = 'ek';                       // gorunur ek
      if (oledata && !ayar.OledataEkle) durum = 'atla';
      else if (govdedeGeciyor) durum = 'gomulu';
      else if (cid !== '' || /\.mso$/i.test(ad)) durum = 'atla';   // govdede kullanilmayan gizli parca
      sonuc.push(Object.assign({}, ek, { ad: ad, cid: cid, durum: durum }));
    });
    return sonuc;
  }

  // HTML'deki img src degerleri (sirasiyla)
  function imgKaynaklari(html) {
    const liste = [];
    const rx = /<img\b[^>]*?\ssrc\s*=\s*("([^"]*)"|'([^']*)'|([^\s>]+))/gi;
    let m;
    while ((m = rx.exec(html || ''))) liste.push(m[2] !== undefined ? m[2] : (m[3] !== undefined ? m[3] : m[4]));
    return liste;
  }
  // "ilet" yontemi: Outlook'un iletme taslagindaki gorsel referanslarini
  // sablondakilerle sirasina gore eslestirir. Uymazsa null doner.
  function iletEslemesi(sablonHtml, iletHtml) {
    const t = imgKaynaklari(sablonHtml);
    const f = imgKaynaklari(iletHtml);
    if (t.length === 0) return {};
    if (f.length < t.length) return null;
    const kuyruk = f.slice(f.length - t.length);
    const esleme = {};
    for (let i = 0; i < t.length; i++) {
      const a = t[i], b = kuyruk[i];
      if (/^cid:/i.test(a)) {
        if (/^https?:/i.test(b)) return null;        // sira kaymis
        esleme[a] = b;
      } else if (/^https?:/i.test(a) && a !== b && b.indexOf(a) < 0) {
        return null;                                  // uzak gorsel ayni yerde olmali
      }
    }
    return esleme;
  }
  function eslemeUygula(html, esleme) {
    const anahtarlar = Object.keys(esleme).sort((a, b) => b.length - a.length);
    for (const k of anahtarlar) {
      if (k === esleme[k]) continue;
      html = html.split(k).join(esleme[k]);
    }
    return html;
  }
  // "veri"/"dosya" yontemi: cid:XYZ -> data:... ya da file:///...
  function cidDegistir(html, cidHaritasi) {
    return html.replace(/(["'(=])\s*cid:([^"'\s)>]+)/gi, (m, on, cid) => {
      let c = cid;
      try { c = decodeURIComponent(cid); } catch (e) { }
      const yeni = cidHaritasi[c] || cidHaritasi[cid];
      return yeni ? on + yeni : m;
    });
  }
  function mimeTipi(ad) {
    const u = (ad.split('.').pop() || '').toLowerCase();
    return { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
      webp: 'image/webp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff' }[u] || 'application/octet-stream';
  }

  // ------------------------------------------------------------------
  // TASLAK KAYITLARI  (Windows'taki UserProperties damgasinin karsiligi)
  // ------------------------------------------------------------------
  function partilereAyir(kayitlar) {
    const gruplar = [];
    for (const k of kayitlar) {
      const anahtar = k.parti + ' | ' + k.kaynak;
      let g = gruplar.find(x => x.anahtar === anahtar);
      if (!g) { g = { anahtar: anahtar, parti: k.parti, kaynak: k.kaynak, ogeler: [] }; gruplar.push(g); }
      g.ogeler.push(k);
    }
    return gruplar.sort((a, b) => a.parti < b.parti ? -1 : (a.parti > b.parti ? 1 : 0));
  }

  const TM = {
    SURUM, VARSAYILAN_AYARLAR, YER_TUTUCULAR, SUTUN_ESLERI, STANDART_ADLAR, DAMGA_KATEGORI,
    zaman, partiKimlik, htmlKacis, kisiDeger,
    xlsxSayfalari, csvKisiler, paylasilanMetinler, sayfaHucreleri, hucrelerdenKisiler,
    ytDesen, ytVarMi, ytDegistir, mevcutSutunlar, yerTutucuRaporu, duzgunIsim,
    epostaBul, etiketler, govdeUret, selamTemizle, htmlMi, duzMetindenHtml,
    logSatiri, partiAnahtari, gonderilmisler, gonderilenleriAyikla,
    mimeEkParcalari, cidListesi, ekleriSiniflandir, imgKaynaklari, iletEslemesi, eslemeUygula,
    cidDegistir, mimeTipi, partilereAyir, rfc2047
  };
  root.TM = TM;
  if (typeof module !== 'undefined' && module.exports) module.exports = TM;
})(this);
