# 📊 Facebook Insights SMM Xisobot Generator

Facebook Insights'dan yuklab olingan Excel faylini avtomatik tahlil qilib, chiroyli SMM hisobot tayyorlaydigan Python dastur.

---

## ✅ Nima qiladi?

- Facebook Insights Excel faylini **avtomatik** o'qiydi
- Barcha varaqlarni (sheets) aniqlaydi va tahlil qiladi
- Quyidagi ma'lumotlarni hisoblaydi:
  - 📝 Jami postlar soni
  - 👁️ Jami va o'rtacha Reach / Impressions
  - ❤️ Jami va o'rtacha Engagement (Likes + Comments + Shares)
  - 👥 Follower o'sishi
  - 🏆 Eng yaxshi 5 post (Reach bo'yicha)
  - 📌 Post turlari (rasm, video, link...)
- Chiroyli **Excel xisobot** tayyorlaydi (ranglar, jadvallar, KPI kartochkalar)

---

## 🖥️ O'rnatish

### 1. Python o'rnatilganligini tekshiring
```bash
python --version
```
Python 3.8 yoki undan yuqori versiya kerak.

### 2. Kerakli kutubxonalarni o'rnating
```bash
pip install -r requirements.txt
```

---

## 🚀 Ishlatish

### Usul 1 — Fayl yo'lini dastur so'raydi:
```bash
python main.py
```
Dastur ishga tushgach, fayl yo'lini kiritishingizni so'raydi:
```
Fayl yo'li (masalan: facebook_insights.xlsx): C:\Users\Siz\Downloads\facebook_data.xlsx
```

### Usul 2 — Fayl yo'lini argument sifatida berish:
```bash
python main.py facebook_insights.xlsx
```

---

## 📁 Facebook'dan fayl qanday yuklanadi?

1. Facebook sahifangizga kiring → **Professional Dashboard**
2. **Insights** → **Export Data** tugmasini bosing
3. **Post Data** yoki **Page Data** ni tanlang
4. Davr va format (Excel/CSV) tanlang → **Export** bosing
5. Yuklab olingan faylni dastur papkasiga ko'chiring

---

## 📤 Natija

Dastur ishga tushgandan so'ng quyidagi nom bilan Excel fayl yaratiladi:

```
SMM_Xisobot_20260601_143022.xlsx
```

### Xisobotda quyidagi varaqlar bo'ladi:

| Varaq nomi | Tarkibi |
|---|---|
| 📊 Bosh Sahifa | KPI kartochkalar (Reach, Engagement, Followers) |
| 📈 Umumiy Statistika | Barcha asosiy ko'rsatkichlar jadvali |
| 📝 Post Tahlili | Postlar statistikasi, top 5 post, post turlari |
| 👥 Sahifa Statistikasi | Follower o'sishi, sahifa ko'rishlar |
| 📋 Qo'shimcha | Boshqa barcha ma'lumotlar |

---

## 📂 Fayl strukturasi

```
smm_report/
├── main.py              # Asosiy ishga tushiruvchi fayl
├── analyzer.py          # Excel faylni o'qish va tahlil qilish
├── report_generator.py  # Xisobot yaratish va dizayn
├── requirements.txt     # Kerakli kutubxonalar
└── README.md            # Ushbu qo'llanma
```

---

## ❗ Muammolar va yechimlar

| Muammo | Yechim |
|---|---|
| `ModuleNotFoundError` | `pip install -r requirements.txt` ni qayta ishlating |
| `FileNotFoundError` | Fayl yo'lini to'g'ri kiriting (to'liq yo'l bilan) |
| Bo'sh xisobot | Facebook faylida ma'lumotlar bor-yo'qligini tekshiring |
| Xato ustun nomlari | Facebook faylini yangi yuklab ko'ring |

---

## 💡 Maslahat

Fayl yo'lida **bo'sh joy** bo'lsa, qo'shtirnoq ishlating:
```bash
python main.py "C:\Users\My Name\Downloads\facebook data.xlsx"
```

---

*Tayyorlandi: Kiro AI yordamida* 🤖
