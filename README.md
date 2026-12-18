# Akt və Hesab

## Quraşdırma

1. Windows və Microsoft Word olmalıdır.
2. Python-u https://www.python.org/downloads/ səhifəsindən quraşdırın. Quraşdırma pəncərəsində "Add python.exe to PATH" seçimini işarələyin.
3. ZIP faylını adi qovluğa çıxarın (ZIP-in içindən işə salmayın).
4. `start.bat` faylını iki dəfə klikləyin. İlk dəfə lazım olan paketləri yükləyir, ona görə internet lazımdır.
5. Brauzerdə `http://127.0.0.1:5050` açılır. İşləyərkən qara pəncərəni bağlamayın.
6. "İmza və möhür" bölməsində öz imza və möhür şəkillərinizi bir dəfə yükləyin.

## Serverdə (Docker)

Serverdə Word yoxdur, PDF-ləri LibreOffice hazırlayır.

```
cd webapp
cp .env.example .env
docker compose up -d --build
```

Tətbiqi necə açmaq (`.env` faylında seçilir):

- **Daxili şəbəkə və ya VPN:** `BIND=0.0.0.0` yazın, sonra `http://server-ünvanı:5050` açın.
- **Yalnız özünüz:** heç nə dəyişməyin, kompüterinizdə `ssh -L 5050:127.0.0.1:5050 istifadeci@server` işlədin və `http://127.0.0.1:5050` açın.
- **İnternet:** `DOMAIN` və `AKT_PASSWORD` yazın, sonra `docker compose --profile https up -d --build`. Domen serverə yönəlməli, 80 və 443 portları açıq olmalıdır.

Parol istəyə bağlıdır. Parolsuz ünvana çatan hər kəs sənədləri görə, imza və möhürdən istifadə edə bilər, ona görə parolsuz tətbiqi internetə açmayın.

- İmzalar və sənədlər `akt-data` adlı Docker volume-da qalır, yeniləmə onları silmir. `docker compose down -v` isə silir.
- Yeniləmək: `git pull`, sonra eyni `docker compose` əmri.

## Nə edir

1. Aktları və hesabları köhnə nömrəyə görə cütləşdirir (nömrə fərqlidirsə, şirkət adına görə). Cüt səhvdirsə, sətirdəki siyahıdan düzgün hesabı seçin; başqa cütdə olan hesab seçilsə, yerlərini dəyişirlər. Cütü olmayan akt və ya hesab tək PDF olur.
2. Köhnə nömrə sırası ilə yeni nömrə verir: son nömrə 4500 → 4501, 4502, 4503. Hər sətrin nömrəsi və tarixi ayrıca əl ilə dəyişilə bilər.
3. Word faylında ayı, ili, `AFN-il/ay/nömrə` və `HESAB № nömrə` yazılarını yeniləyir. Şrift və format qalır. Müqavilə tarixi (`... tarixli FNP-...`) dəyişmir.
4. PDF-ə çevirir, seçilmiş imza və möhürləri vurur (hər biri ayrıca söndürülə bilər), hər aktı öz hesabı ilə birləşdirir (əvvəl akt, sonra hesab).
5. Hər cüt üçün birləşmiş Word faylı da hazırlayır. Seçilmiş imza və möhürlər orada da PDF-dəki yerlərindədir; düzülüş və imza yerləri PDF ilə müqayisə edilir, fərq varsa xəbərdarlıq çıxır.
6. Hər sənəd üçün jurnal göstərir: hansı nömrə və tarix dəyişib, neçə imza və möhür vurulub. Excel kimi də endirilir.

## Məlumat

- `data/stamps`: imza və möhür şəkilləri. Bu qovluğu heç kimlə paylaşmayın.
- `data/jobs`: yüklənən və hazırlanan fayllar; 30 gündən köhnələr proqram açılanda silinir.
- Heç nə çap olunmur. Gizli Word nüsxəsi "Microsoft Print to PDF" printerindən istifadə edir ki, söndürülmüş printeri gözləməsin; Windows-un əsas printeri dəyişmir.
