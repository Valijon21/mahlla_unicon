# SysOne Mahalla — Build qo'llanmasi

`mahalla.ijro.uz` avto-yordamchi dasturini Windows `.exe` ga aylantirish.

---

## Papkada nima bo'lishi kerak

Bitta papkaga quyidagilarni joylang:

```
📁 SysOne_Build/
 ├── SysOne_Mahalla.py        ← asosiy dastur
 ├── build.bat                ← bir tugma bilan build
 ├── requirements.txt         ← kerakli kutubxonalar
 ├── version_info.txt         ← exe xossalari (brend)
 └── sysone.ico               ← ICON (siz keyin joylaysiz)
```

> `sysone.ico` hozir yo'q — keyin qo'shasiz. Iconsiz ham build bo'ladi,
> faqat standart Python icon bilan chiqadi. Icon qo'shgach `build.bat` ni
> qayta ishga tushiring.

---

## Build qilish (3 qadam)

1. **Python** o'rnatilgan bo'lsin (Windows 8, 10, 11 va ham x86, ham x64 da muammosiz ishlashi uchun **Python 3.9 yoki 3.10 ning 32-bit (x86)** talqini tavsiya etiladi. 32-bit Python da yig'ilgan `.exe` barcha Windows arxitekturalarida hech qanday xatosiz ishlaydi). O'rnatishda **"Add to PATH"** va **"pip"** kataklarini belgilang.
2. Yuqoridagi papkani oching, **`build.bat`** ni ikki marta bosing (Sichqonchaning o'ng tugmasini bosib "Ishga tushirish (Run as Administrator)" qiling).
3. Yig'ish tugagach, **`dist\POP data mahalla.exe`** hosil bo'ladi. U to'liq grafik interfeysli (GUI) va konsol oynasisiz ishga tushadi.

`build.bat` skripti o'zi: kutubxonalarni o'rnatadi → iconni tekshiradi → konsolsiz chiroyli grafikali exe yasaydi.

---

## Windows 8, 10, 11 va 32-bit/64-bit Mosligi haqida muhim eslatmalar:

- **Selenium Manager**: Dasturga avtomatik Selenium Manager ulandi. Endi siz alohida `chromedriver.exe` drayverini yuklab joylashingiz shart emas! Tizim kompyuteringiz 32 yoki 64 bitli ekanligini va o'rnatilgan Chrome versiyasini o'zi aniqlab, mos keladigan drayverni orqa fonda avtomatik yuklaydi.
- **x86 va x64 universal yig'ish**: Agar yig'ilgan EXE faqat 64-bitli Windowsda emas, balki 32-bitli eski Windows 8/10 tizimlarida ham ishga tushishi kerak bo'lsa, loyihani **32-bitli Python** o'rnatilgan kompyuterda `build.bat` yordamida yig'ing. 32-bitda yig'ilgan EXE fayli 64-bitli Windows 10/11 da ham muammosiz ochiladi.
- **Konsolsiz rejim**: Dastur grafik interfeysga o'tkazilgani sababli, orqa fondagi qora CMD terminal oynasi berkitilgan (PyInstaller `--noconsole` rejimi). Barcha jurnallar (logs) endi dasturning grafik oynasida real vaqtda chiroyli ranglarda aks etadi.

---

## Icon (sysone.ico) haqida

- Kerak format: **`.ico`** (PNG yoki JPG to'g'ridan-to'g'ri ishlamaydi).
- Eng yaxshisi — ko'p o'lchamli `.ico` (16, 32, 48, 256 px).
- PNG dan ICO ga aylantirish:
  - Onlayn: convertio.co, icoconvert.com
  - Yoki menga PNG/JPG rasmni yuboring — men `.ico` qilib beraman.
- Faylni aynan **`sysone.ico`** deb nomlab, build papkasiga qo'ying.

---

## Exe ni ishlatish

`POP data mahalla.exe` yoniga **`ro'yhat.xlsx`** faylini qo'ying (PNFL/JSHSHIR
ustuni bilan). Exe ishga tushganda:

1. SysOne banneri + avtor ma'lumoti chiqadi.
2. Chrome ochiladi → tizimga kirasiz → ENTER bosasiz.
3. Bot navbatma-navbat qidiradi, topilganda formani SIZ to'ldirib saqlaysiz.
4. Natijalar `natijalar_hisoboti.xlsx` va `.csv` ga yoziladi.

**Shartlar:**
- Google Chrome o'rnatilgan bo'lsin.
- Birinchi ishga tushishda internet kerak (Selenium ChromeDriver'ni yuklaydi).

**Boshqaruv:** `F7` pauza/davom · `Shift+1` sekin · `Shift+2` tez.

---

## Tez-tez uchraydigan muammolar

| Muammo | Yechim |
|--------|--------|
| `python topilmadi` | Python'ni PATH bilan qayta o'rnating |
| Antivirus exe'ni o'chiradi | PyInstaller exe'lari ba'zan false-positive beradi — istisno (exclusion) qo'shing yoki imzolang |
| Chrome ochilmadi | Chrome o'rnatilganini va internetni tekshiring |
| exe juda katta (~80–150 MB) | Normal holat — pandas/selenium ichida. `--onefile` shunaqa |
| Icon o'zgarmadi | Eski iconni Windows kesh qiladi — exe nomini o'zgartiring yoki keshni tozalang |

---

© 2026 SysOne Digital Solutions — Qobilbek Odilov
