# E-Office Yol Xəritəsi (Qısa / Orta / Uzun vade)

Bu sənədin məqsədi:
- Hesablama etibarlılığını artırmaq
- UI oxunaqlılıq və sürəti yaxşılaşdırmaq
- Kod bazasını modul və saxlanıla bilən hala gətirmək

## 1) Qısa vade (1-2 həftə)

### 1.1 Hesablama və data doğruluğu
- [x] Area + price yenilənməsində amount_in/amount_out axın istiqamətini qorumaq
- [x] Bu bug üçün regresyon test əlavə etmək
- [ ] Aşağıdakı edge-case testləri əlavə etmək:
  - mixed template-də həm quantity_in, həm quantity_out olan sətirlər
  - manual amount override sonrası description/price editində məbləğin yanlış sıfırlanmaması
  - measure (məs: `6x4`) parse olunanda width default fallback-in stabil qalması

### 1.2 Smoke test sərtləşdirilməsi
- [ ] smoke_test.py içində test bloklarını funksiya-funksiya ayırmaq (oxunaqlılıq)
- [ ] import nəticəsi üçün daha konkret assert-lər (sheet üzrə count toleransları)
- [ ] failure mesajlarını daha diaqnostik etmək (entry id/source_hash göstərmək)

### 1.3 UI oxunaqlılıq (tez qazanclar)
- [x] Alternating row/selection kontrastını artırmaq
- [x] Header vurğusu və cell padding artırmaq
- [ ] Cədvəl sütunlarına min width və elastik resize siyasəti standartlaşdırmaq
- [ ] Tez axtarış inputlarında placeholder və qısa yardım mətni birləşdirmək

## 2) Orta vade (2-6 həftə)

### 2.1 app/ui.py modullaşdırma
Hazırda `app/ui.py` çox böyüyüb. Təklif olunan bölünmə:
- `app/ui/main_window.py` — MainWindow və layout skeleti
- `app/ui/views/dashboard_view.py`
- `app/ui/views/ledger_view.py`
- `app/ui/views/parties_view.py`
- `app/ui/widgets/table_helpers.py` (ortaq table util)
- `app/ui/dialogs/*.py` (import/export/confirm dialoqları)

Hədəf:
- Fayl ölçüsünü azaltmaq
- Dəyişiklik riskini lokal etmək
- Test edilə bilən sinif sərhədləri yaratmaq

### 2.2 Hesablama qaydalarının servis qatına çıxarılması
- `app/services/ledger_rules.py` kimi ayrıca modul
- `_recompute_ledger_entry` məntiqini kiçik saf funksiyalara bölmək:
  - axın istiqaməti tapma
  - area hesablaması
  - amount recompute qaydası
- unit testləri bu funksiyalar üzərindən yazmaq (DB-dən asılılığı azaltmaq)

### 2.3 Import doğrulama hesabatı
Importdan sonra istifadəçiyə qısa audit:
- neçə satır uğurlu
- neçə satır skip olundu
- əsas səbəblər (tarix formatı, rəqəm parse xətası, duplicate hash)
- `exports/import_audit_YYYYMMDD_HHMM.xlsx` kimi çıxış

## 3) Uzun vade (6+ həftə)

### 3.1 Dizayn sistemi
- Rəng tokenləri (`PRIMARY_500`, `NEUTRAL_200`)
- Spacing tokenləri (4/8/12/16)
- Typography skala
- Theme sabitlərini tək mənbəyə toplamaq

### 3.2 Performans və böyük data
- Böyük cədvəllər üçün pagination və ya model/view optimallaşdırma
- Hesabat sorğuları üçün indekslərin audit-i
- Ağır əməliyyatlarda async worker + progress feedback

### 3.3 Keyfiyyət qapıları
- `test_*.py` əsasında formal test mərhələsi
- CI-də smoke + seçilmiş unit testlər
- release checklist (backup, import sanity, export sanity)

## 4) Risklər və qarşı tədbirlər

- Risk: Maliyyə axınında səssiz səhv
  - Qarşı tədbir: yüksək riskli qaydalar üçün regresyon test şablonu
- Risk: UI refaktorunda davranış dəyişməsi
  - Qarşı tədbir: modullaşdırmanı mərhələli etmək, hər mərhələdə smoke
- Risk: Import formatının dəyişməsi
  - Qarşı tədbir: parser fallback və import audit hesabatı

## 5) İcra prioriteti
1. Edge-case regresyon testləri
2. UI sütun/filtr UX düzəlişləri
3. ui.py modullaşdırma planının tətbiqi
4. ledger_rules servis ayrımı
5. import audit export-u

---
Son yenilənmə: 2026-05-29
