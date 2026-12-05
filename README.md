<div align="center">

# اصلاح‌گر هوشمند راست‌چین ورد، پاورپوینت، اکسل، لیبره‌آفیس و زیرنویس (RTL Fixer)

**راه‌حل سریع، رایگان و بدون نیاز به آفیس برای حل مشکل به‌هم‌ریختگی متن فارسی و عربی، پرانتزهای برعکس، جداول، Justify فاصله‌دار و زیرنویس‌ها**

*Zero-bloat, cross-platform Persian & Arabic RTL/BiDi fixer for **Word (`.docx`)**, **PowerPoint (`.pptx`)**, **Excel (`.xlsx`)**, **LibreOffice (`.odt`/`.odp`/`.ods`)**, and **Subtitles (`.srt`/`.vtt`)**.*

<p align="center">
  <a href="https://github.com/Fadakari/rtl-fixer/actions/workflows/ci.yml"><img src="https://github.com/Fadakari/rtl-fixer/actions/workflows/ci.yml/badge.svg" alt="CI Tests"/></a>
  <a href="https://github.com/Fadakari/rtl-fixer/stargazers"><img src="https://img.shields.io/github/stars/Fadakari/rtl-fixer?style=for-the-badge&color=gold" alt="GitHub Stars"/></a>
  <a href="https://github.com/Fadakari/rtl-fixer/releases"><img src="https://img.shields.io/github/downloads/Fadakari/rtl-fixer/total?style=for-the-badge&color=success" alt="Downloads"/></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white" alt="Python"/></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-yellow.svg?style=for-the-badge" alt="License: MIT"/></a>
  <a href="#نصب-و-اجرا"><img src="https://img.shields.io/badge/OS-Windows%20%7C%20macOS%20%7C%20Linux-555555?style=for-the-badge" alt="Platforms"/></a>
</p>

<p align="center">
  <a href="https://fadakar-dev.ir"><img src="https://img.shields.io/badge/Website-fadakar--dev.ir-0A66C2?style=for-the-badge&logo=google-chrome&logoColor=white" alt="Website"/></a>
  <a href="https://www.youtube.com/@ErfanFadakar-f8m"><img src="https://img.shields.io/badge/YouTube-@ErfanFadakar-FF0000?style=for-the-badge&logo=youtube&logoColor=white" alt="YouTube"/></a>
  <a href="https://t.me/fadakardev"><img src="https://img.shields.io/badge/Telegram%20Channel-@fadakardev-26A5E1?style=for-the-badge&logo=telegram&logoColor=white" alt="Telegram Channel"/></a>
  <a href="https://t.me/fadakargroup"><img src="https://img.shields.io/badge/Support%20Group-@fadakargroup-2CA5E0?style=for-the-badge&logo=telegram&logoColor=white" alt="Telegram Group"/></a>
  <a href="https://instagram.com/fadakardev"><img src="https://img.shields.io/badge/Instagram-@fadakardev-E4405F?style=for-the-badge&logo=instagram&logoColor=white" alt="Instagram"/></a>
</p>

<p align="center">
  ⭐ <b>اگر این ابزار مشکل فایل‌های شما را حل کرد، با زدن دکمه Star در بالای صفحه از توسعه ابزارهای رایگان فارسی حمایت کنید!</b>
</p>

</div>

---

<div align="right">

## پیش‌نمایش محیط برنامه

رابط گرافیکی مدرن و آفلاین این ابزار بدون هیچ خطای نمایشی (جداافتادگی یا برعکس‌شدن حروف فارسی) روی **ویندوز، مک و لینوکس** به‌صورت یکسان و کاملاً راست‌چین اجرا می‌شود.

<p align="center">
  <img src="assets/screenshot.png" alt="RTL Fixer Persian Word Excel PowerPoint Subtitle Web GUI" width="780" />
</p>

---

## این ابزار دقیقاً چه مشکلاتی را حل می‌کند؟

بسیاری از کاربران هنگام **کپی کردن متن از ChatGPT، صفحات وب، مقالات یا خروجی‌های PDF** به داخل Word، PowerPoint، Excel یا دانلود زیرنویس فارسی با این مشکلات روبه‌رو می‌شوند:

| مشکل رایج کاربران | راه‌حل خودکار در RTL Fixer |
| ---: | ---: |
| **برعکس شدن پرانتز، کروشه و گیومه** مثل `)تست(`، `»متن«`، `.1 مقدمه` و `الف(` | اصلاح هوشمند و پشته‌ای علائم بدون آسیب به پرانتزهای سالم مثل `(a)(b)` و اعداد اعشاری (`3.14`) |
| **پریدن نقطه پایان جمله با کلمات انگلیسی** مثل `(How should one live?).` | تفکیک هوشمند بخش‌های XML تا عبارت انگلیسی LTR بماند و نقطه فارسی دقیقاً در سمت چپ قرار بگیرد |
| **فاصله‌های بزرگ بین کلمات در Justify / Distributed / Shift+Enter** | گزینه‌های انتخابی برای راست‌چین کردن متن‌های کشیده (`Distributed`/`Kashida`/خطوط شکسته‌شده) و یا تمام Justifyها |
| **راست‌به‌چین شدن کورکورانه تیترهای وسط‌چین و پاراگراف‌های انگلیسی** | حفظ هوشمند تیترهای `Center` و بخش‌های تماماً انگلیسی |
| **ناخوانا بودن جداول، سرصفحه، پاصفحه، پاورقی و لیست‌های شماره‌دار** | اصلاح `w:bidiVisual` جداول، `header`/`footer`، `footnotes`، `numbering.xml` و آینه‌ای کردن تورفتگی (`ind`) |
| **ستون‌های چپ‌به‌راست در اکسل (`.xlsx` / `.ods`)** | راست‌به‌چین کردن شیت (`rightToLeft="1"`) و تراز فقط سلول‌های فارسی **بدون دست‌کاری فرمول‌ها، اعداد و تاریخ‌ها** |
| **پریدن نقطه و علائم یا حروف ناخوانا در زیرنویس فیلم (`.srt` / `.vtt`)** | تبدیل خودکار انکودینگ `Windows-1256` / `UTF-16` به `UTF-8` سالم + تثبیت جهت BiDi برای VLC، تلویزیون و موبایل |
| **فونت ریز یا کج‌وکوله فارسی در ورد + کاراکترهای مخفی ChatGPT** | حذف کاراکترهای نامرئی (`LRM`/`RLM`) **با حفظ کامل نیم‌فاصله (`U+200C`)** + همگام‌سازی `szCs`/`bCs`/`iCs` و فونت فارسی |

---

## فرمت‌های پشتیبانی‌شده (تشخیص خودکار و بدون نیاز به آفیس)

تشخیص نوع فایل از روی **ساختار داخلی (Magic Bytes)** انجام می‌شود و حتی به نصب بودن Microsoft Office، `python-docx`، `python-pptx` یا `openpyxl` نیازی نیست:

- **اسناد Word (`.docx`):** متن اصلی، جداول، سرصفحه، پاصفحه، پاورقی، حاشیه و لیست‌ها
- **اسلایدهای PowerPoint (`.pptx`):** اسلایدها، جداول، یادداشت سخنران و SmartArt
- **کاربرگ‌های Excel (`.xlsx`):** جهت شیت، استایل سلول‌های متنی فارسی و کامنت‌ها
- **اسناد LibreOffice و Google Docs (`.odt`، `.odp`، `.ods`):** پشتیبانی کامل متن، اسلاید و جدول
- **زیرنویس فیلم و دوره (`.srt` و `.vtt`):** اصلاح کامل جهت‌دهی و انکودینگ

> کل پروژه فقط به **`lxml`** وابسته است؛ سبک، بدون خطای نمایشی فونت در لینوکس و مک، و قابل اجرا به‌صورت فایل مستقل روی هر سه سیستم‌عامل.

---

## نصب و اجرا

### روش ۱: دانلود فایل آماده (بدون نیاز به نصب پایتون)

از بخش **[Releases](https://github.com/Fadakari/rtl-fixer/releases/latest)** نسخه سیستم‌عامل خود را دانلود و مستقیماً اجرا کنید:

- **نسخه ویندوز:** فایل `RTL-Fixer-Windows.exe` (پشتیبانی کامل از Drag & Drop فایل و پوشه)
- **نسخه مک (macOS):** فایل `RTL-Fixer-macOS.zip` را باز کرده و اپلیکیشن `RTL-Fixer.app` را اجرا کنید.
- **نسخه لینوکس:** فایل `RTL-Fixer-Linux` را دانلود کرده و با دستور زیر اجرا کنید:

</div>

```bash
chmod +x RTL-Fixer-Linux && ./RTL-Fixer-Linux
```

<div align="right">

### روش ۲: اجرای تک‌کلیکی پس از Clone (مناسب کاربرانی که با ترمینال راحت نیستند)

</div>

```bash
git clone https://github.com/Fadakari/rtl-fixer.git
cd rtl-fixer
```

<div align="right">

سپس بدون نیاز به ساخت دستی محیط، فایل لانچر سیستم‌عامل خود را اجرا کنید (در اجرای اول به‌صورت خودکار محیط `.venv` را آماده می‌کند):

- **در ویندوز:** دو بار کلیک روی `launchers/Launch_Windows.bat`
- **در مک (macOS):** دو بار کلیک روی `launchers/Launch_macOS.command`
- **در لینوکس:** اجرای `launchers/launch_linux.sh`

### روش ۳: نصب دستی پایتون و استفاده از خط فرمان (CLI)

</div>

```bash
pip install -r requirements.txt

# اجرای رابط گرافیکی کراس‌پلتفرم
python app.py

# راست‌چین کردن یک فایل
python -m rtl_fixer "examples/نمونه فایل.docx"

# پردازش دسته‌ای کل پوشه + تبدیل تمام Justifyها به راست‌چین + فونت وزیرمتن
python -m rtl_fixer ./my_docs -o ./fixed_docs --justify-to-right --font "Vazirmatn"
```

<div align="right">

#### استفاده به‌عنوان کتابخانه در پروژه‌های پایتون

</div>

```python
from rtl_fixer import FixOptions, fix_file

report = fix_file(
    "examples/نمونه فایل.docx",
    options=FixOptions(
        preserve_center=True,
        fix_stretched_justify=True,
        preserve_justify=False,  # تبدیل همه Justifyها به راست‌چین ساده
        persian_font="Vazirmatn",
    ),
)
print(report.summary_persian())
```

<div align="right">

---

## ارتباط با سازنده، آموزش‌ها و دریافت نسخه‌های جدید

این پروژه توسط **عرفان فداکار** توسعه داده شده است. برای دریافت نسخه‌های جدید، آموزش‌های ویدئویی، پروژه‌های رایگان بیشتر و پشتیبانی سریع از راه‌های زیر همراه ما باشید:

| پلتفرم | کاربرد | لینک مستقیم |
| ---: | ---: | ---: |
| 🌐 **وب‌سایت رسمی** | مقالات، ابزارهای رایگان و نمونه‌کارها | [fadakar-dev.ir](https://fadakar-dev.ir) |
| 📺 **کانال یوتیوب** | آموزش‌های ویدئویی برنامه‌نویسی، هوش مصنوعی و معرفی ابزارها | [youtube.com/@ErfanFadakar-f8m](https://www.youtube.com/@ErfanFadakar-f8m) |
| 📣 **کانال تلگرام** | اطلاع‌رسانی آپدیت‌ها، انتشار پروژه‌ها و نکات کاربردی | [t.me/fadakardev](https://t.me/fadakardev) |
| 💬 **گروه پشتیبانی تلگرام** | پرسش‌وپاسخ، گزارش باگ و پیشنهاد قابلیت جدید | [t.me/fadakargroup](https://t.me/fadakargroup) |
| 📷 **اینستاگرام** | ریلزهای آموزشی کوتاه، ترفندها و پشت‌صحنه پروژه‌ها | [instagram.com/fadakardev](https://instagram.com/fadakardev) |

---

## سوالات متداول (FAQ)

<details align="right">
<summary><b>سوال ۱: چطور متن کپی‌شده از ChatGPT یا وب را بدون به‌هم‌ریختن پرانتز در ورد راست‌چین کنیم؟</b></summary>

فایل Word خود را داخل برنامه بکشید (Drag & Drop) و دکمه شروع را بزنید. برنامه تگ‌های `w:bidi` و `w:rtl` را روی پاراگراف‌ها و علائم نگارشی تنظیم کرده، کاراکترهای مخفی وب (LRM/RLM) را با حفظ نیم‌فاصله پاک می‌کند و عبارات انگلیسی وسط متن فارسی را تفکیک می‌کند.

</details>

<details align="right">
<summary><b>سوال ۲: چطور فاصله زیاد بین کلمات در حالت Justify ورد را برطرف کنیم؟</b></summary>

در بخش تنظیمات برنامه دو گزینه مجزا وجود دارد: گزینه اول به‌صورت پیش‌فرض متن‌های کشیده و سطرهای شکسته‌شده با `Shift+Enter` را راست‌چین می‌کند؛ و با فعال کردن گزینه دوم (یا فلگ `--justify-to-right`) تمام پاراگراف‌های Justify معمولی نیز راست‌چین ساده می‌شوند.

</details>

<details align="right">
<summary><b>سوال ۳: آیا در لینوکس و مک هم حروف فارسی کاملاً خوانا و راست‌چین نمایش داده می‌شوند؟</b></summary>

بله! رابط برنامه از موتور بومی مرورگر سیستم‌عامل استفاده می‌کند و هیچ وابستگی به Tkinter ندارد؛ بنابراین تمام حروف، نیم‌فاصله‌ها و علائم در ویندوز، مک و لینوکس بدون جداافتادگی یا برعکس‌شدن نمایش داده می‌شوند.

</details>

<details align="right">
<summary><b>سوال ۴: آیا فایل اصلی من تغییر می‌کند یا خراب می‌شود؟</b></summary>

به‌صورت پیش‌فرض فایل جدید با پسوند `_RTL` ساخته می‌شود تا نسخه اصلی شما کاملاً دست‌نخورده بماند (مگر اینکه در حالت مسیر محلی خودتان تیک ذخیره روی فایل اصلی را بزنید).

</details>

<details align="right">
<summary><b>سوال ۵: چطور مشکل علامت سؤال، نقطه و حروف ناخوانای زیرنویس SRT را حل کنیم؟</b></summary>

کافیست فایل `.srt` یا `.vtt` را به برنامه بدهید. برنامه انکودینگ `Windows-1256` یا `UTF-16` را به‌صورت خودکار به `UTF-8` استاندارد تبدیل کرده و جهت خطوط فارسی را برای نمایش درست در VLC، PotPlayer و تلویزیون تثبیت می‌کند.

</details>

---

## اجرای تست‌ها و ساخت فایل اجرایی (برای توسعه‌دهندگان)

</div>

```bash
# اجرای تمام تست‌های خودکار
python -m unittest discover -s tests -v

# ساخت نسخه اجرایی سیستم‌عامل فعلی
pip install pyinstaller
pyinstaller app.spec --noconfirm
```

---

## English Documentation (Overview & Features)

**RTL Fixer** is an open-source, cross-platform desktop tool and Python CLI/library built with only **one dependency (`lxml`)** to repair **Right-to-Left (RTL / BiDi)** documents and subtitles without requiring Microsoft Office:

- **Microsoft Word (`.docx`) & LibreOffice Writer (`.odt`)**: Sets true OOXML/ODF `w:bidi` / `rl-tb` paragraph & section directionality, repairs table column flow (`w:bidiVisual`), headers, footers, footnotes, and numbering lists, splits mixed English runs (e.g. `(How should one live?).` so sentence punctuation stays on the RTL end), mirrors left/right indents, syncs Complex Script font/size (`szCs`/`bCs`/`iCs`), preserves centered headings & pure-English paragraphs, and optionally converts stretched/justified (`distribute`, `kashida`, `both`) paragraphs to clean right alignment.
- **Microsoft PowerPoint (`.pptx`) & LibreOffice Impress (`.odp`)**: Fixes slide paragraphs, speaker notes, SmartArt diagrams, tables (`rtl="1"`), and indent margins without shifting shape coordinates.
- **Microsoft Excel (`.xlsx`) & LibreOffice Calc (`.ods`)**: Sets worksheet `rightToLeft="1"`, cell `readingOrder="2"`, and right alignment exclusively for RTL text cells (cloning shared styles so formulas, numbers, dates, and English cells remain untouched).
- **Subtitles (`.srt`, `.vtt`)**: Automatically converts broken `CP1256` / `UTF-16` files to `UTF-8`, preserves HTML/ASS/WebVTT tags (`<i>`, `{\an8}`, `STYLE`, `NOTE`), fixes inverted brackets, and wraps RTL lines with Unicode `RLE`/`PDF` so punctuation renders properly in all players.
- **Cross-Platform RTL GUI**: Runs a zero-dependency localhost Web UI opened in standalone app window mode (`--app=`) so Persian/Arabic ligatures and RTL alignment render flawlessly on Windows, macOS, and Linux.

### Quick Start (CLI / Python)
```bash
pip install -r requirements.txt
python -m rtl_fixer "examples/نمونه فایل.docx"
python app.py
```

### Author & Community
Created by **Erfan Fadakar** — [Website](https://fadakar-dev.ir) · [YouTube](https://www.youtube.com/@ErfanFadakar-f8m) · [Telegram Channel](https://t.me/fadakardev) · [Support Group](https://t.me/fadakargroup) · [Instagram](https://instagram.com/fadakardev)

Licensed under the [MIT License](LICENSE).
