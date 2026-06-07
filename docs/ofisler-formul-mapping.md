# Ofislər.xlsx formula mapping ve uygulama karşılığı

Bu doküman, Excel dosyasındaki ana formül mantıklarının uygulamadaki karşılığını özetler.

## 1) Satır bazlı işlem formülleri

### Elman / Prometal (alış)
- Excel:
  - F = E * D * C  (area)
  - H = G * F      (amount_in)
- Uygulama:
  - importer: area boş/0 ise width * length * quantity ile hesaplanır
  - importer: amount_in boş/0 ise area * price ile hesaplanır
  - database recompute: ölçü/alan/fiyat değişince alan ve tutar tekrar hesaplanır

### Afiq Taleh / Cavid Ofis (satış/mixed)
- Excel:
  - F = C * E  (amount_in)
  - G = D * E  (amount_out)
- Uygulama:
  - importer: amount_in ve amount_out sıfırsa quantity * price ile hesaplanır
  - database recompute: satış yönü (in/out flow) korunarak yeniden hesaplanır

## 2) Sayfa üstü bakiye formülleri

### Satış/alış sayfaları üst satırları
- Excel örnekleri:
  - I2 = SUM(G:G)-SUM(F:F)+J2
  - K2 = I2-J2
  - L2 / M2 türevleri
- Uygulama:
  - recompute_balances():
    - new_debt = SUM(amount_out) - SUM(amount_in)
    - total = new_debt + old_debt
  - total_balances tablosuna yazılır

## 3) TOTAL ve Günlük hesabat əsas lookup formülleri

### Günlük hesabat əsas
- Excel:
  - D = IFERROR(VLOOKUP(B, TOTAL!B:D, 3, 0), ...)
  - G = D + E
- Uygulama:
  - importer günlükde office_debt D sütunundan alınır
  - D hücresi boşsa (formula sonucu cache yoksa):
    - office_debt uygulamada ledger toplamından hesaplanır:
      SUM(amount_out) - SUM(amount_in)
  - balance = office_debt + region_debt - payment

## 4) Filtreleme mantığı (çıkarılan)

Excelde tipik kullanım:
- kod/ad bazlı arama
- şablon (sheet/template) bazlı daraltma
- borç durumuna göre filtre (pozitif/negatif/sıfır)

Uygulamaya taşınan filtreler:
- Müştərilər ekranında yeni filtre:
  - Bütün saldo
  - Borclu (cəmi > 0)
  - Alacaqlı (cəmi < 0)
  - Sıfır saldo
- Mevcut template filtresi ile birlikte çalışır.

## 5) Not

Excel’de formül metnini birebir DB’de saklamıyoruz; iş kuralını uygulama mantığına taşıyoruz.
Bu yaklaşım, kullanıcı hücre düzenlese bile hesaplamanın tutarlı kalmasını sağlar.
