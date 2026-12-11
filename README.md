# Uztelecom — modemlar vitrinasi (QR kod orqali)

Sayt: **https://hackerak47.github.io/modemlar/**

Sotuv ofisi vitrinasidagi har bir modem yonida QR kodli yorliq turadi. Mijoz QR kodni skanerlaydi va qurilmaning narxi va xarakteristikalarini telefonida ko'radi. Har bir sahifadan boshqa modemlarga ham o'tish mumkin.

## Papkalar
| Fayl / papka | Nima |
|---|---|
| `modemlar.xlsx` | **Asosiy jadval.** Har qator — bitta modem (narx, xarakteristikalar). |
| `build.py` | Jadvaldan saytni, QR kodlarni va yorliqlarni yaratadi. |
| `docs/` | Tayyor sayt (har modem — `docs/<ID>/`). |
| `chop-etish/yorliqlar.pdf` | Vitrina yorliqlari — A4, chop etishga tayyor. |
| `chop-etish/qr-kodlar/` | Yuqori sifatli QR kodlar (`_barcha-modemlar.png` — butun katalog uchun). |

## Narx o'zgarsa yoki yangi modem qo'shilsa
**Eng oson yo'l:** GitHub'da `modemlar.xlsx` faylini yangisi bilan almashtiring (Add file → Upload files).
Sayt 1–2 daqiqada o'zi yangilanadi (Actions → "Saytni yangilash").

**Kompyuterda:** `modemlar.xlsx` ni tahrirlang → `python build.py` → o'zgarishlarni GitHub'ga yuklang.

### Muhim
- `ID` ustunini o'zgartirmang — QR kod shu manzilga olib boradi.
- Narx o'zgarsa QR kod o'zgarmaydi, faqat yorliqni qayta chop etish kifoya (narx yozuvi uchun).
- Yangi modem uchun yangi qator qo'shing va `ID` ga lotin harflari va chiziqcha bilan nom bering (masalan `tp-link-xc220`).
- Rasm qo'shish (ixtiyoriy): rasmni `docs/img/` ga qo'ying va nomini "Rasm fayli" ustuniga yozing.
