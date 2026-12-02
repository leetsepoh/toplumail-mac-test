-- =====================================================================
--  TOPLU MAIL (Mac) - "ilet" yontemi
--  Sablonu Outlook'un KENDI iletme komutuyla kopyalar. Boylece logo,
--  gomulu (CID) gorseller ve ekler Outlook tarafindan aynen tasinir.
--  Ayrica tutuldu: bu komut Outlook surumunde yoksa ana kopru bozulmaz,
--  uygulama otomatik olarak diger yonteme gecer.
-- =====================================================================
on run argv
	set sablonId to item 1 of argv
	set adres to item 2 of argv
	try
		tell application "Microsoft Outlook"
			set t to message id (sablonId as integer)
			set f to forward t to adres without opening window
			return "OK|" & ((id of f) as text)
		end tell
	on error msg number num
		return "HATA|" & num & "|" & msg
	end try
end run
