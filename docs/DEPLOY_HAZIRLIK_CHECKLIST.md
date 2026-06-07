# Deploy Hazırlık Checklist (e-office)

## 1) Teknik doğrulama (zorunlu)
- [ ] `python3 -m py_compile main.py app/ui.py app/database.py app/excel_importer.py app/excel_exporter.py smoke_test.py`
- [ ] `python3 smoke_test.py`
- [ ] Uygulama açılış testi: `python3 main.py`

## 2) Kritik loop/data-entry regresyon testi
Hedef: "3. rakamdan sonra başa dönme", "değer kaybolma", "özet kartlarda sürekli oynama" buglarını doğrulamak.

- [ ] Müşteriler > bir müşteriye gir
- [ ] Ledger satırında `amount_in` hücresine sırayla yaz: `1` -> `12` -> `123` -> `1234`
- [ ] Aynı testi `amount_out` için yap
- [ ] Yazarken imleç hücreden atlıyor mu?
- [ ] Değer hücrede kalıyor mu (focus kaybı sonrası da)?
- [ ] Üst kartlar (Qalıq / Ümumi mədaxil / Ümumi borc / Əməliyyat) tek adımda stabil güncelleniyor mu?
- [ ] Aynı hücreye aynı değeri tekrar yazınca gereksiz hareket/log oluşuyor mu?

## 3) Görsel QA (elle)
- [ ] Dashboard kart renk/kontrast okunabilir
- [ ] Customers tablosunda satır seçimi, arama, sıralama düzgün
- [ ] Customer detail ekranında satır ekle/sil akışı düzgün
- [ ] Daily report düzenleme sonrası tablo bozulmuyor
- [ ] Import/Export ekranında sistem logları görünür ve scroll düzgün
- [ ] Uzun listelerde performans kabul edilebilir (takılma/freeze yok)

## 4) Veri güvenliği
- [ ] Backup oluştur
- [ ] Backup geri yükle testi
- [ ] Geri yükleme sonrası örnek müşteri bakiyesi doğrula

## 5) Təhvil (handoff) kararı
- [ ] P0 bug yok
- [ ] P1 bug yok (data kaybı, edit bozulması, kritik UI loop)
- [ ] Smoke test PASS
- [ ] Görsel QA PASS

Not: P0/P1 varsa deploy ertelenmeli.
