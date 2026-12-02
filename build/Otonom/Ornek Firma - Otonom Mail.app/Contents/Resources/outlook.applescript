-- =====================================================================
--  TOPLU MAIL (Mac) - OUTLOOK KOPRUSU
--  Legacy Outlook for Mac'in kendi AppleScript komutlarini kullanir.
--  Hesap, parola, SMTP YOK: Outlook'ta acik olan hesap kullanilir.
--  Bu dosyayi uygulama cagirir; elle calistirmana gerek yok.
-- =====================================================================

use AppleScript version "2.4"
use scripting additions
use framework "Foundation"

on run argv
	set komut to item 1 of argv
	try
		if komut is "durum" then return my durum()
		if komut is "sablon" then return my sablon(item 2 of argv, item 3 of argv)
		if komut is "taslak" then return my taslak(item 2 of argv)
		if komut is "guncelle" then return my guncelle(item 2 of argv, item 3 of argv)
		if komut is "icerik" then return my icerik(item 2 of argv, item 3 of argv)
		if komut is "bilgiToplu" then return my bilgiToplu(item 2 of argv, item 3 of argv, item 4 of argv)
		if komut is "gonder" then return my gonder(item 2 of argv, item 3 of argv, item 4 of argv)
		if komut is "sil" then return my sil(item 2 of argv, item 3 of argv)
		if komut is "goster" then return my goster()
		return "HATA|0|Bilinmeyen komut: " & komut
	on error msg number num
		return "HATA|" & num & "|" & msg
	end try
end run

-- ---------------------------------------------------------------------
-- Dosya yardimcilari (UTF-8)
-- ---------------------------------------------------------------------
on oku(yol)
	set s to current application's NSString's stringWithContentsOfFile:yol encoding:4 |error|:(missing value)
	if s is missing value then return ""
	return (s as text)
end oku

on yaz(yol, metin)
	if metin is missing value then set metin to ""
	set s to current application's NSString's stringWithString:(metin as text)
	set sonuc to s's writeToFile:yol atomically:true encoding:4 |error|:(missing value)
	if not (sonuc as boolean) then error "Dosyaya yazilamadi: " & yol
end yaz

on temizAd(adi)
	set sonuc to ""
	repeat with ch in (characters of adi)
		set c to contents of ch
		if c is "/" or c is ":" then
			set sonuc to sonuc & "_"
		else
			set sonuc to sonuc & c
		end if
	end repeat
	if sonuc is "" then set sonuc to "ek.dat"
	return sonuc
end temizAd

-- ---------------------------------------------------------------------
-- DURUM: Outlook surumu ve otomasyon destegi
-- ---------------------------------------------------------------------
on durum()
	-- Ilk seferde macOS "Outlook'u denetleme izni" sorar; kullaniciya 60 sn tanir
	with timeout of 60 seconds
		tell application "Microsoft Outlook"
			set v to (version as text)
		end tell
	end timeout
	set secimSayi to -1
	try
		with timeout of 20 seconds
			tell application "Microsoft Outlook"
				set s to selected objects
				set secimSayi to count of s
			end tell
		end timeout
	on error msg number num
		return "SINIRLI|" & v & "|" & num & "|" & msg
	end try
	return "OK|" & v & "|" & secimSayi
end durum

-- ---------------------------------------------------------------------
-- SABLON: Outlook'ta SECILI maili disari aktarir
--   konu.txt, govde.html, kaynak.eml, ekler/N/ad, ekler.txt
-- ---------------------------------------------------------------------
on sablon(cikis, yedekDizin)
	tell application "Microsoft Outlook"
		set secim to selected objects
	end tell
	if (count of secim) is 0 then return "SECIM_YOK"
	set m to item 1 of secim
	tell application "Microsoft Outlook"
		set sinif to class of m
		if sinif is incoming message then
			set tur to "gelen"
		else if sinif is outgoing message then
			set tur to "giden"
		else
			return "MAIL_DEGIL"
		end if
		set konu to subject of m
		set govde to content of m
		set mid to (id of m) as text
		set ekListe to attachments of m
		set ekSayi to count of ekListe
	end tell
	if konu is missing value then set konu to ""
	if govde is missing value then set govde to ""
	my yaz(cikis & "/konu.txt", konu)
	my yaz(cikis & "/govde.html", govde)

	set kaynak to ""
	try
		tell application "Microsoft Outlook"
			set kaynak to source of m
		end tell
	end try
	if kaynak is missing value then set kaynak to ""
	try
		my yaz(cikis & "/kaynak.eml", kaynak)
	end try

	set ekBilgi to ""
	repeat with i from 1 to ekSayi
		set a to item i of ekListe
		set adi to ""
		try
			tell application "Microsoft Outlook"
				set adi to name of a
			end tell
		end try
		if adi is missing value then set adi to ""
		if adi is "" then set adi to "ek" & i & ".dat"
		set adi to my temizAd(adi)
		set kaydedildi to ""
		set sonHata to ""
		-- Outlook (sandbox) her klasore yazamayabilir; sirayla dene
		repeat with kok in {cikis & "/ekler", yedekDizin}
			if kaydedildi is "" then
				set dizin to (contents of kok) & "/" & i
				try
					do shell script "/bin/mkdir -p " & quoted form of dizin
					set hedef to dizin & "/" & adi
					set hedefDosya to POSIX file hedef
					tell application "Microsoft Outlook"
						save a in hedefDosya
					end tell
					do shell script "/bin/test -f " & quoted form of hedef
					set kaydedildi to hedef
				on error msg number num
					set sonHata to (num as text) & " " & msg
				end try
			end if
		end repeat
		if kaydedildi is "" then
			set ekBilgi to ekBilgi & i & tab & adi & tab & "" & tab & sonHata & linefeed
		else
			set ekBilgi to ekBilgi & i & tab & adi & tab & kaydedildi & tab & "OK" & linefeed
		end if
	end repeat
	my yaz(cikis & "/ekler.txt", ekBilgi)
	return "OK|" & mid & "|" & ekSayi & "|" & tur
end sablon

-- ---------------------------------------------------------------------
-- Kategori yardimcilari (TopluMail damgasi)
-- ---------------------------------------------------------------------
on kategoriKoy(m, katAdi)
	tell application "Microsoft Outlook"
		set kat to missing value
		try
			set kat to first category whose name is katAdi
		end try
		if kat is missing value then
			set kat to make new category with properties {name:katAdi}
		end if
		set mevcut to category of m
		set varMi to false
		repeat with c in mevcut
			if name of c is katAdi then set varMi to true
		end repeat
		if not varMi then
			set end of mevcut to kat
			set category of m to mevcut
		end if
	end tell
end kategoriKoy

-- Sadece TopluMail damgasini siler, senin ekledigin kategorilere dokunmaz
on kategoriSil(m, katAdi)
	tell application "Microsoft Outlook"
		set kalan to {}
		repeat with c in (category of m)
			if name of c is not katAdi then set end of kalan to contents of c
		end repeat
		set category of m to kalan
	end tell
end kategoriSil

on klasorBilgisi(m)
	set kId to ""
	set kAd to ""
	try
		tell application "Microsoft Outlook"
			set k to folder of m
			set kId to (id of k) as text
			set kAd to name of k
		end tell
	end try
	return kId & "|" & kAd
end klasorBilgisi

-- ---------------------------------------------------------------------
-- TASLAK: yeni bir taslak olusturur (gondermez)
--   is dizini: adres.txt konu.txt govde.html ekler.txt kategori.txt sablon_id.txt
-- ---------------------------------------------------------------------
on taslak(isDizin)
	set adres to my oku(isDizin & "/adres.txt")
	set konu to my oku(isDizin & "/konu.txt")
	set govde to my oku(isDizin & "/govde.html")
	set ekMetni to my oku(isDizin & "/ekler.txt")
	set katAdi to my oku(isDizin & "/kategori.txt")
	set sablonId to my oku(isDizin & "/sablon_id.txt")
	set ekDosyalari to {}
	repeat with p in (paragraphs of ekMetni)
		set yol to contents of p
		if yol is not "" then set end of ekDosyalari to (POSIX file yol)
	end repeat

	tell application "Microsoft Outlook"
		set m to make new outgoing message with properties {subject:konu, content:govde}
	end tell
	try
		if sablonId is not "" then
			tell application "Microsoft Outlook"
				set hesap to account of (message id (sablonId as integer))
				set account of m to hesap
			end tell
		end if
	end try
	tell application "Microsoft Outlook"
		make new to recipient at m with properties {email address:{address:adres}}
		repeat with f in ekDosyalari
			make new attachment at m with properties {file:(contents of f)}
		end repeat
	end tell
	my kategoriKoy(m, katAdi)
	tell application "Microsoft Outlook"
		set mid to (id of m) as text
	end tell
	return "OK|" & mid & "|" & my klasorBilgisi(m)
end taslak

-- ---------------------------------------------------------------------
-- ICERIK: bir taslagin govdesini dosyaya yazar ("ilet" yontemi icin)
-- ---------------------------------------------------------------------
on icerik(idMetni, cikisDosya)
	tell application "Microsoft Outlook"
		set m to outgoing message id (idMetni as integer)
		set h to content of m
		set ekSayi to count of attachments of m
	end tell
	if h is missing value then set h to ""
	my yaz(cikisDosya, h)
	return "OK|" & ekSayi
end icerik

-- ---------------------------------------------------------------------
-- GUNCELLE: "ilet" yontemiyle olusan taslagi sablona cevirir
--   konu + govde degisir, oledata.mso (istenmiyorsa) cikarilir, damga vurulur
-- ---------------------------------------------------------------------
on guncelle(idMetni, isDizin)
	set konu to my oku(isDizin & "/konu.txt")
	set govde to my oku(isDizin & "/govde.html")
	set katAdi to my oku(isDizin & "/kategori.txt")
	set atlanacak to paragraphs of (my oku(isDizin & "/atla.txt"))
	tell application "Microsoft Outlook"
		set m to outgoing message id (idMetni as integer)
		set subject of m to konu
		set content of m to govde
	end tell
	-- Istenmeyen ekleri (or. oledata.mso) cikar
	tell application "Microsoft Outlook"
		set ekSayi to count of attachments of m
	end tell
	repeat with i from ekSayi to 1 by -1
		try
			tell application "Microsoft Outlook"
				set a to attachment i of m
				set adi to name of a
			end tell
			if atlanacak contains adi then
				tell application "Microsoft Outlook"
					delete a
				end tell
			end if
		end try
	end repeat
	my kategoriKoy(m, katAdi)
	return "OK|" & idMetni & "|" & my klasorBilgisi(m)
end guncelle

-- ---------------------------------------------------------------------
-- BILGI: kayitli taslaklarin GUNCEL durumunu okur
--   satir: id TAB durum TAB alicilar TAB klasorId TAB klasorAdi TAB damga TAB konu
-- ---------------------------------------------------------------------
on bilgiToplu(idDosya, katAdi, cikisDosya)
	set sonuc to ""
	repeat with p in (paragraphs of (my oku(idDosya)))
		set idMetni to contents of p
		if idMetni is not "" then
			try
				tell application "Microsoft Outlook"
					set m to outgoing message id (idMetni as integer)
					set konu to subject of m
					set adresler to ""
					repeat with r in (to recipients of m)
						set adresler to adresler & (address of (email address of r)) & ";"
					end repeat
					set damga to "0"
					repeat with c in (category of m)
						if name of c is katAdi then set damga to "1"
					end repeat
				end tell
				if konu is missing value then set konu to ""
				set kb to my klasorBilgisi(m)
				set AppleScript's text item delimiters to "|"
				set kId to text item 1 of kb
				set kAd to text item 2 of kb
				set AppleScript's text item delimiters to ""
				set sonuc to sonuc & idMetni & tab & "VAR" & tab & adresler & tab & kId & tab & kAd & tab & damga & tab & konu & linefeed
			on error msg number num
				set AppleScript's text item delimiters to ""
				set sonuc to sonuc & idMetni & tab & "YOK" & tab & "" & tab & "" & tab & "" & tab & "0" & tab & (num as text) & linefeed
			end try
		end if
	end repeat
	my yaz(cikisDosya, sonuc)
	return "OK"
end bilgiToplu

-- ---------------------------------------------------------------------
-- GONDER: Outlook'taki GUNCEL taslagi gonderir. Yeniden uretmez.
--   Guvenlik: sadece TopluMail damgali ve hala ayni klasorde (Taslaklar)
--   duran taslak gonderilir. Gondermeden hemen once damga silinir.
-- ---------------------------------------------------------------------
on gonder(idMetni, katAdi, beklenenKlasor)
	tell application "Microsoft Outlook"
		set m to outgoing message id (idMetni as integer)
		set damga to false
		repeat with c in (category of m)
			if name of c is katAdi then set damga to true
		end repeat
		set adresler to ""
		repeat with r in (to recipients of m)
			set adresler to adresler & (address of (email address of r)) & ";"
		end repeat
	end tell
	if not damga then return "HATA|DAMGA_YOK|Bu taslakta TopluMail damgasi yok."
	set kb to my klasorBilgisi(m)
	if beklenenKlasor is not "" and kb does not start with (beklenenKlasor & "|") then
		return "HATA|KLASOR|Taslak artik Taslaklar klasorunde degil (" & kb & ")."
	end if
	my kategoriSil(m, katAdi)
	try
		tell application "Microsoft Outlook"
			send m
		end tell
	on error msg number num
		try
			my kategoriKoy(m, katAdi)
		end try
		return "HATA|" & num & "|" & msg
	end try
	return "OK|" & adresler
end gonder

-- ---------------------------------------------------------------------
-- SIL: taslagi Silinmis Ogeler'e tasir (geri alinabilir)
-- ---------------------------------------------------------------------
on sil(idMetni, katAdi)
	tell application "Microsoft Outlook"
		set m to outgoing message id (idMetni as integer)
		set damga to false
		repeat with c in (category of m)
			if name of c is katAdi then set damga to true
		end repeat
	end tell
	if not damga then return "HATA|DAMGA_YOK|Bu taslakta TopluMail damgasi yok."
	tell application "Microsoft Outlook"
		delete m
	end tell
	return "OK"
end sil

on goster()
	tell application "Microsoft Outlook" to activate
	return "OK"
end goster
