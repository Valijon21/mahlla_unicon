#  Mahalla (Popdata Unicon) — Foydalanish bo'yicha qo'llanma 📘

Ushbu qo'llanma **Popdata Unicon** dasturi bilan ishlashni eng sodda va tushunarli tilda tushuntirib beradi. Dastur kompyuterni yaxshi bilmaydigan foydalanuvchilar uchun ham juda qulay qilib loyihalashtirilgan.

---

## 🌟 Dastur nima vazifani bajaradi?
Dastur **mahalla.ijro.uz** saytida ishlovchi mahalla xodimlarining og'irini yengil qilish uchun yaratilgan. U Excel ro'yxatidagi fuqarolarni saytdan avtomatik qidiradi va quyidagi amallarni bajarishga yordam beradi:
* **Vaqtingizni tejaydi:** Har bir fuqaroning JSHSHIR (PINFL) raqami va tug'ilgan sanasini birma-bir nusxalab, saytga qo'lda yozib o'tirmaysiz.
* **Avtomatik aniqlaydi:** Fuqaro tizimda allaqachon bor bo'lsa yoki boshqa mahallaga tegishli bo'lsa, dastur buni o'zi bilib, sizga xabar beradi.
* **Yangi fuqarolarni qo'shishni osonlashtiradi:** Agar fuqaro tizimda umuman yo'q bo'lsa, dastur uning anketasini ochib, to'ldirishingiz uchun tayyorlab beradi.
* **Hisobot tayyorlaydi:** Bajarilgan barcha ishlarni Excel jadvali shaklida tayyorlab, kompyuteringizga saqlab qo'yadi.

---

## 📥 Ishni boshlashdan oldin nimalar kerak?
Dastur to'g'ri ishlashi uchun kompyuteringizda quyidagilar bo'lishi shart:
1. **Google Chrome** brauzeri o'rnatilgan bo'lishi kerak.
2. **Internet aloqasi** yoqilgan bo'lishi lozim (dastur birinchi marta ishga tushganida internet orqali o'zini sozlab oladi).

---

## 📂 1-QADAM: Excel faylini tayyorlash
Dastur ishlashi uchun unga fuqarolar ro'yxati yozilgan Excel fayli kerak bo'ladi:
1. Dastur joylashgan papkada **`pinfllar.xlsx`** (yoki **`ro'yxat.xlsx`**) nomi hohlagan Excel fayli bo'lishi kerak.
2. Excel fayli ichida quyidagi ustunlar bo'lishi shart:
   * **JSHSHIR** (yoki PINFL) — fuqaroning 14 xonali shaxsiy raqami (majburiy).
   * **F.I.O** — fuqaroning ism-familiyasi (ixtiyoriy).

> [!IMPORTANT]
> **Muhim qoida:** JSHSHIR raqami aniq 14 ta raqamdan iborat bo'lishi shart. Agar raqam xato kiritilgan bo'lsa, dastur uni jadvalda qizil rangga bo'yab, o'tkazib yuboradi.

---

## 🚀 2-QADAM: Dasturni ishga tushirish
1. Dastur papkasidagi **`POP data mahalla.exe`** (yoki Python orqali ishlatilayotgan bo'lsa `PopUnicon_yordamchi.py`) faylini sichqoncha bilan ikki marta bosib oching.
2. Dastur ochilganda ekranda ikkita oyna paydo bo'ladi:
   * **Asosiy oyna (Chap tomonda):** Bu yerda sozlamalar, boshqaruv tugmalari ("Boshlash", "Pauza", "To'xtatish"), statistika va fuqarolar ro'yxati joylashgan.
   * **Tizim jurnali (O'ng tomondagi qora oyna):** Bu yerda dasturning hozirda nima ish qilayotgani real vaqtda yozib boriladi.

---

## ⚙️ 3-QADAM: Dasturni sozlash va Boshlash
1. **Excel faylni tanlash:** Dastur avtomatik ravishda yonidagi Excel faylini o'qiydi. Agar boshqa fayldan foydalanmoqchi bo'lsangiz, **"Tanlash..."** tugmasini bosib, istalgan nomdagi Excel faylini ko'rsatishingiz mumkin.
2. **Tezlikni sozlash:** Slayder yordamida dastur tezligini (odatda 97% atrofida bo'ladi) o'zgartirishingiz mumkin. Agar internetingiz sekin ishlayotgan bo'lsa, tezlikni 70-80% atrofida o'rnatish tavsiya qilinadi.
3. **Boshlash ▶** tugmasini bosing.

---

## 🔑 4-QADAM: Tizimga kirish va Avtomatlashtirish
1. **"Boshlash"** tugmasini bosganingizdan keyin dastur avtomatik ravishda **Google Chrome** brauzerini ochadi.
2. Dastur oynasida sizga tizimga kirish haqida eslatma (bildirishnoma) chiqadi.
3. Ochilgan brauzer oynasida **mahalla.ijro.uz** saytiga o'zingizning **OneID** (yoki E-Imzo kalitingiz) orqali odatdagidek kiring.
4. Tizimga muvaffaqiyatli kirganingizdan so'ng, dastur chiqargan bildirishnomada **"OK"** tugmasini bosing.
5. Shundan so'ng, dastur ro'yxatdagi fuqarolarni birma-bir avtomatik ravishda qidirishni boshlaydi.

---

## 🔄 5-QADAM: Fuqarolarni qidirish jarayoni va sizning vazifangiz
Dastur fuqarolarni qidirganda natijaga qarab quyidagi holatlardan biri yuz beradi:

### 1. 🟡 Yangi fuqaro aniqlanganda ("Forma tayyor")
* **Nima bo'ladi:** Saytda ushbu fuqaroning anketasi (formasi) ochiladi va ekranda paydo bo'ladi.
* **Siz nima qilishingiz kerak:** Dastur xavfsizlik va aniqlik uchun ma'lumotlarni o'zi saqlamaydi. Siz fuqaroning qolgan ma'lumotlarini (masalan, telefon raqami, oila a'zolari va h.k.) tekshirib/to'ldirib, pastdagi **"Saqlash" (Сохранить)** tugmasini o'zingiz bosishingiz kerak.
* **Kutish va eslatma:** Siz formani saqlaguningizcha yoki yopguningizcha dastur kutib turadi. Sizga eslatish uchun har 10 soniyada **tovushli signal (beep)** berib turadi. Formani saqlab yopishingiz bilan dastur avtomatik keyingi fuqaroga o'tadi.

### 2. 🟡 Fuqaro boshqa mahallada ro'yxatda bo'lsa ("Boshqa MFY")
* **Nima bo'ladi:** Saytda "Davom etish" tugmasi chiqadi. Dastur bu tugmani o'zi bosib, anketani ochib beradi.
* **Siz nima qilishingiz kerak:** Yuqoridagidek, anketa ma'lumotlarini to'ldirasiz va **"Saqlash" (Сохранить)** tugmasini bosasiz.

### 3. ⏭️ Fuqaro allaqachon mahallangizda mavjud bo'lsa
* **Nima bo'ladi:** Agar fuqaro sizning mahallangizda ro'yxatdan o'tib bo'lgan bo'lsa, vaqtingizni ketkazmaslik uchun dastur bu oynani avtomatik yopadi va keyingi fuqaroga o'tadi.

### 4. ⏭️ Fuqaro tizimdan topilmasa
* **Nima bo'ladi:** Fuqaroning ma'lumotlari umuman topilmasa, dastur uni avtomatik ravishda ro'yxatdan o'tkazib yuboradi va keyingisiga o'tadi.

---

## ⌨️ Boshqaruv tugmalari va Tezkor klavishlar
Ish davomida dasturni boshqarish uchun quyidagi tugmalardan foydalanishingiz mumkin:

* **Pauza ⏸ (yoki klaviaturada F8):** Ishni vaqtincha to'xtatib turish. Agar choy ichmoqchi bo'lsangiz yoki boshqa shoshilinch ish chiqib qolsa, klaviaturadagi `F8` tugmasini bosing. Qaytib kelgach, yana `F8` ni bossangiz, dastur to'xtagan joyidan davom etadi.
* **O'tkazib yuborish ⏭:** Agar biror fuqaroni hozircha kiritishni istamasangiz yoki uning ustida ko'p o'ylanib qolsangiz, dasturdagi "O'tkazib yuborish" tugmasini bosing. Dastur bu fuqaroni tashlab, keyingisiga o'tadi.
* **To'xtatish 🛑:** Avtomatlashtirishni butunlay to'xtatish va brauzerni yopish.
* **ctrl + 1 (Sekinlashtirish):** Dastur ishlash tezligini pasaytiradi.
* **ctrl + 2 (Tezlashtirish):** Dastur ishlash tezligini oshiradi.
* **Ovozni o'chirish 🔇:** Anketa to'ldirilayotganda chalinadigan ovozli signal yoqmasa, dasturdagi **"Ovoz: YOQILGAN 🔊"** tugmasini bosib uni o'chirib qo'yishingiz mumkin.

---

## 📊 6-QADAM: Natijalar va Hisobotlar
Dastur o'z ishini tugatganda yoki siz uni to'xtatganingizda to'liq hisobot fayli yaratiladi:
1. Dastur papkasida ikkita yangi fayl paydo bo'ladi:
   * **`natijalar_hisoboti.xlsx`** — Excel formatidagi batafsil hisobot.
   * **`natijalar_hisoboti.csv`** — zaxira hisobot fayli.
2. Bu fayllarda har bir fuqaroning to'g'risida qanday natija bo'lgani (masalan: `forma_tayyor`, `joriy_mahallada_mavjud`, `hududda_topilmadi`) va aniq qaysi vaqtda bajarilgani yoziladi.
3. Dasturdagi **"Natijalar papkasini ochish 📂"** tugmasini bossangiz, hisobotlar saqlangan papka avtomatik ravishda ochiladi.

---

## 🔁 Xatolarni qayta ishlash (Retry) funksiyasi
Agar internet o'chib qolsa, chiroq ketsa yoki tizimdagi uzilishlar tufayli ba'zi fuqarolar kiritilmay qolsa, hammasini boshidan boshlash shart emas!
1. Dasturdagi **"Xatolarni qayta ishlash 🔁"** tugmasini bosing.
2. Dastur avvalgi hisobotni o'qib chiqib, **faqat kiritilmay qolgan yoki xato bergan** fuqarolarnigina qaytadan tekshiradi. Muvaffaqiyatli kiritilgan fuqarolar esa qayta tekshirilmaydi va vaqtingiz tejaladi.

---

## 🛠️ Tez-tez uchraydigan muammolar va ularning yechimi

| Muammo | Sababi | Yechimi |
| :--- | :--- | :--- |
| **Qizil rangga bo'yalgan qatorlar (XATO)** | JSHSHIR xato kiritilgan (14 ta raqam emas) yoki jadvalda takrorlangan. | Excel faylini ochib, o'sha fuqaroning JSHSHIR raqamini tekshiring va to'g'rilang. |
| **Brauzer ochilmayapti / Drayver xatosi** | Google Chrome eski versiyada yoki internet ulanmagan. | Internet borligini tekshiring va Chrome brauzerini yangilang. Dastur drayverni o'zi yangilab oladi. |
| **Dastur o'zidan-o'zi to'xtab qoldi** | Internet uzilgan yoki mahalla.ijro.uz sayti juda sekin ishlamoqda. | Internet ulanishini tekshiring. Dasturdagi tezlik slayderini biroz kamaytiring (masalan, 70-80% ga). |

---

!!!!!! Eslatma
Papka ichidagi lokal chromedriver.exe drayverining versiyasi: 149.0.7827.201.

Bu degani:

Agar dastur internet ulanmagan (offline) holatda yoki drayverni avtomatik yangilay olmaydigan vaziyatda shu lokal fayldan foydalansa, kompyuteringizdagi Google Chrome brauzerining versiyasi ham 149 boʻlishi kerak.
Agar internetingiz yonigʻiq boʻlsa, kompyuteringizda xoh 115, xoh 128, xoh 149 versiyadagi Google Chrome oʻrnatilgan boʻlishidan qatʼi nazar, dastur internetdan unga mos keladigan yangi drayverni avtomatik topib olaveradi va versiyalar farq qilishi muammo boʻlmaydi.

Dasturda muammolarga duch kelmaslik uchun brauzerni kamida 115-versiya yoki undan yangiroq holatda saqlash tavsiya etiladi.

Brauzerni yangilash juda oson va mutlaqo bepul:

Google Chrome brauzerini oching ➔ Oʻng tepada 3 ta nuqta ➔ Sozlamalar (Настройки) ➔ Chrome brauzeri haqida (О браузере Chrome) boʻlimiga kirsangiz, brauzer oʻzini avtomatik ravishda eng oxirgi versiyaga yangilab oladi.

> [!TIP]
> Dasturdan foydalanishda muammolar yuzaga kelsa yoki qo'shimcha takliflaringiz bo'lsa, loyiha  dasturchisi Tel: +998773423321 ga murojaat qiling.
