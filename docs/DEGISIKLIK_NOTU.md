# Değişiklik Notu

## Tarih
2026-05-29

## Yapılan güncellemeler

1. **Sistem log bölməsi eklendi**
   - Dosya: `app/ui.py`
   - Import/Export ekranına read-only bir "Sistem logları" alanı eklendi.
   - Aşağıdaki olaylar loglanıyor:
     - edit değişiklikleri
     - dirty status değişiklikleri
     - "Dəyişikliklər yadda saxlanıldı"
     - DB bağlantısının yeniden açılması

2. **Loop / spam hissi azaltıldı**
   - Ledger edit sonrası sürekli success toast gösterimi kaldırıldı.
   - Bu olaylar sessiz şekilde log paneline yazılıyor.

3. **0.00 gösterim davranışı düzeltildi**
   - Ledger yüklenirken `amount_in` / `amount_out` alanlarında sıfır değer artık `0.00` olarak zorlanmıyor.
   - Değer `0` ise hücre boş gösteriliyor.
   - Sert `:,.2f` formatlama kaldırıldı.

## Doğrulama

- `python3 -m py_compile app/ui.py app/database.py main.py smoke_test.py` ✅
- `python3 smoke_test.py` ✅

Smoke test çıktısı:
- `1443 əməliyyat, 431 yeni tərəf, 88 qeyd import edildi.`
- `parties=431 entries=1443`
- `Afiq Taleh: #10 afiq_sale new_debt=475.02 daily=475.02`
