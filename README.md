# KTF Elmi Monitorinq — Windows tətbiqi

Kimya texnologiyaları fakültəsi müəllimlərinin Scopus statistikası: məqalə, istinad, jurnal kvartili, h-index, kafedraların liderləri. AZ / EN / RU.

## Quraşdırma faylını yükləmək
Sağ tərəfdə **Releases** → ən son versiya → öz fakültənizin faylı:
- `EF_Elmi_Monitorinq_Setup.exe` — Energetika fakültəsi
- `BIF_Elmi_Monitorinq_Setup.exe` — Biznes və idarəetmə fakültəsi
- `RTF_Elmi_Monitorinq_Setup.exe` — Rəqəmsal texnologiyalar fakültəsi
- `SMF_Elmi_Monitorinq_Setup.exe` — Sənaye mühəndisliyi fakültəsi
Quraşdırma: Next → Install. "Windows protected your PC" görünsə: **More info → Run anyway**.
Python və ya başqa proqram lazım deyil.

## Müəllim siyahısı
`Sənədlər\KTF Elmi Monitorinq\muellimler.xlsx` — tətbiqdəki **Müəllim siyahısı (Excel)** düyməsi bu faylı açır.
Dəyişib yadda saxlayın, sonra tətbiqdə **Yenilə** basın.

## Yeni versiya
Faylları dəyişib `main`-ə yükləyin — GitHub Actions yeni quraşdırma faylı yığır və Releases-ə qoyur.

## Fakültələr
Hər fakültənin `config.json` və `muellimler.xlsx` faylı `faculties/<kod>/` qovluğundadır (ktf, ef, bif, rtf, smf).
Mac/Linux-da vebdə baxmaq: `./run.sh ef` (və ya `bif`, `rtf`, `smf`, `ktf`).
