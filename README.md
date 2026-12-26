# مستندات پروژهٔ تقویم و تاریخ در Microsoft Access

این پروژه حاوی یک فایل اکسل و کد‌های VBA برای تبدیل تاریخ شمسی، میلادی و قمری است.

همچنین یک فرم انتخاب گر تاریخ نیز به همراه تقویم ساز فارسی و روزهای تعطیل شمسی و قمری نیز در این پروژه ایجاد شده است. 

در ادامه نحوه‌ی استفاده و نحوه‌ی کار پروژه را می‌توانید مشاهده کنید یا این که با دانلود فایل Example.accdb نمونه ها را خودتان مشاهده کنید.

توضیح مختصر این که فرم‌هایی که انتهای نام آنها Demo دارد برای نمونه هستند و هیچ کاربرد دیگری ندارند. ما بقی فرم ها و جدولها و ماژول‌ها ضروری هستند.

**توجه: من نسخه‌ی نهایی این فایل را با استفاده از هوش مصنوعی ویرایش کردم و .... دیچه در جریان باشید که وقت نکردم همه چیزش را چک کنم. از آن جایی که این فایل را نوشتم که کار خودم را راه بندازم در نتیجه وقت زیادی هم روی بررسی همه چیزش نذاشتم. خلاصه در جریان باشید که هیچ گارانتی در هیچ موردی وجود ندارد.** 

---

![Date Picker](./rss/DatePicker.png)

---

## ۱) این پروژه چیست؟

این پروژه یک فایل نمونهٔ Microsoft Access (`.accdb`) است که یک کتابخانهٔ تاریخ و تقویم در VBA را همراه با فرم‌های نمایشی و یک مرکز راهنما (`Usage-Demo`) ارائه می‌کند. هدف پروژه نمایش قابلیت‌ها و فراهم کردن توابع آماده برای استفاده در برنامه‌های واقعی Access است.

سه تقویم پشتیبانی‌شده:

- **میلادی (Gregorian)**
- **شمسی (Jalali / هجری شمسی)**
- **قمری (Hijri / هجری قمری جدولی و حسابى)**

هستهٔ اصلی محاسبات، ماژول `modCalendarConverter` است. همهٔ تبدیل‌ها از یک محور مشترک به نام **عدد روز ژولیوسی (JDN)** عبور می‌کنند؛ به همین دلیل:

- برای هر تقویم فقط یک قانون سال کبیسه و طول ماه وجود دارد.
- تبدیل‌ها رفت‌وبرگشتی (Round-trip) هستند.
- الگوریتم شمسی بر اساس الگوریتم رسمی تقویم ایران (Borkowski / jalaali-js) است، نه تقریب سادهٔ ۳۳ ساله.
- تقویم قمری به‌صورت **جدولی/حسابی** پیاده‌سازی شده و یک آفست اختیاری `-3..+3` روز برای هماهنگی با مرجع رؤیت محلی دارد.

### توانایی‌های اصلی

- تبدیل بین هر سه تقویم با توابع عمومی (`CalConvert`، `ConvertDateStr`، `GregorianToJalali`، `JalaliToHijri` و ...).
- اعتبارسنجی تاریخ، تشخیص سال کبیسه، طول ماه و طول سال.
- خواندن تاریخ از رشته با جداکننده‌های `/`، `-`، `.`، `#` و فرمت فشردهٔ `YYYYMMDD`، همراه با پشتیبانی از ارقام فارسی.
- قالب‌بندی تاریخ با الگوهای سفارشی و نام ماه/روز هفته به فارسی، انگلیسی و عربی.
- محاسبهٔ جمع و تفریق روز، هفته، ماه، سال، ثانیه و همچنین اختلاف روز/هفته/ماه/سال و سن.
- نام ماه‌ها، روزهای هفته، فصل‌ها و مناسبت‌ها.
- تبدیل عدد و تاریخ به حروف فارسی و اعداد ترتیبی.
- توابع Null-safe برای استفاده در Query و کنترل‌های فرم.
- انتخابگر تاریخ شمسی (`frmCal`) با تحویل کد وضعیت.
- تبدیل متن تایپ‌شده با چیدمان کلیدهای انگلیسی به متن فارسی یونیکد.
- موتور تعطیلات سالانه بر اساس سه جدول Access، شامل تولید خودکار، جست‌وجو و ذخیرهٔ آفست قمری.
- آزمون خودکار (`RunAllTests`) و مثال‌های اجرایی (`UsageExamples`).

### نکات مهم و محدوده‌ها

- بازهٔ سال شمسی در `modCalendarConverter` از **`-61` تا `3177`** است. توابعی که خروجی `Date` دارند به محدودهٔ تاریخ خود Access (سال‌های `100` تا `9999`) محدود هستند؛ برای بازهٔ کامل شمسی از توابع عددی/رشته‌ای استفاده کنید.
- تقویم قمری **جدولی** است و ممکن است با تقویم رسمی محلی یک روز اختلاف داشته باشد. از `SetHijriOffset` یا `SaveHijriOffset` برای تنظیم `-3..+3` روز استفاده کنید.
- مقدار آفست قمری در حافظهٔ ماژول نگه داشته می‌شود و با ریست شدن پروژهٔ VBA از بین می‌رود؛ بنابراین باید آن را از جدول `tblCalendarOffsets` بارگذاری کرد. فرم‌های `Usage-Demo` و `frmHol` این کار را با `EnsureCalendarSettings` انجام می‌دهند. در برنامهٔ خودتان نیز این تابع را در شروع برنامه صدا بزنید.
- کد ماژول‌ها ASCII است و متن‌های فارسی با `ChrW` و کدهای یونیکد ساخته می‌شوند تا هنگام ورود/خروج کد دچار به‌هم‌ریختگی Encoding نشوند. کپشن‌های فرم‌ها ممکن است مستقیماً فارسی باشند.
- پنجرهٔ Immediate در Access ممکن است متن فارسی را به‌صورت `?` نشان دهد؛ برای مشاهدهٔ نتیجهٔ فارسی از `MsgBox` یا کنترل‌های فرم استفاده کنید.
- جدول‌ها/فرم‌های این پروژه نمونه هستند و هیچ Query، Macro یا Report سفارشی در فایل وجود ندارد. همهٔ فرم‌ها Unbound هستند و از طریق کد VBA کار می‌کنند.
- پروژه به کتابخانهٔ خارجی یا ActiveX وابسته نیست و از DAO داخلی Access استفاده می‌کند.

---

## ۲) نحوهٔ استفاده از پروژه

### الف) افزودن پروژه به یک فایل Access موجود (Import)

اگر از قبل یک فایل `.accdb` دارید و می‌خواهید قابلیت‌های این پروژه را به آن اضافه کنید، به ترتیب زیر عمل کنید.

> **قبل از شروع از فایل مقصد نسخهٔ پشتیبان بگیرید.** نام جدول‌ها، ماژول‌ها و فرم‌های مقصد نباید با نام‌های این پروژه تداخل داشته باشد.

#### انتخاب اشیای موردنیاز

همهٔ قابلیت‌ها را لازم ندارید؛ فقط اشیای موردنیازتان را وارد کنید:

| قابلیت موردنیاز | ماژول‌ها | فرم‌ها | جدول‌ها |
|---|---|---|---|
| تبدیل تاریخ، قالب‌بندی، محاسبات | `modCalendarConverter` | Demo forms اختیاری‌اند | — |
| انتخابگر تاریخ شمسی | `modCalendarConverter` + `modDatePicker` | `frmCal` (اجباری) و در صورت نیاز `frmPickerDemo` | — |
| تبدیل کیبورد فارسی | `modPersianMapping` | `frmPersianKeyboardDemo` (اختیاری) | — |
| تعطیلات و آفست قمری | `modCalendarConverter` + `modHolidayEngine` | `frmHol`، و برای هایلایت تعطیلات در تقویم `frmCal` | هر سه جدول |
| مرکز راهنمای نمونه | همهٔ ماژول‌ها | `Usage-Demo` و فرم‌های نمایشی | هر سه جدول |

#### گام‌ها

1. **جدول‌ها را وارد کنید** (در صورت نیاز به قابلیت تعطیلات):
   - `tblGeneralHolidays` — قواعد/فهرست مناسبت‌ها
   - `tblCalendarOffsets` — تنظیمات یک‌ردیفی آفست قمری
   - `tblHolidaysInAGivenYear` — تعطیلات تولیدشده برای هر سال شمسی

   در فایل مقصد: **External Data → Access Database → Import Objects** (یا ایجاد جدول‌ها با همان نام‌ها و فیلدها؛ مشخصات فیلدها در بخش ۴ آمده است).

2. **ماژول‌ها را وارد کنید**:
   - در Access به VBE بروید (`Alt+F11`).
   - در صورت استفاده از فایل‌های `.bas` صادرشده: **File → Import File** و انتخاب فایل ماژول.
   - یا از طریق **External Data → Access Database → Import Objects → Modules** ماژول‌ها را از `example.accdb` وارد کنید.

   ترتیب پیشنهادی: ابتدا `modCalendarConverter`، سپس `modDatePicker`، `modPersianMapping` و `modHolidayEngine`.

3. **فرم‌ها را وارد کنید**:
   - فرم‌ها را از `example.accdb` با **Import Objects → Forms** وارد کنید.
   - تمام کد پشت فرم (Code-behind) همراه فرم منتقل می‌شود.
   - حداقل فرم‌های اصلی: `frmCal` (برای انتخابگر تاریخ) و `frmHol` (برای مدیریت تعطیلات). برای مرکز راهنما `Usage-Demo` را هم وارد کنید.
   - فرم‌های نمایشی اختیاری: `frmConvertDemo`، `frmDateMathDemo`، `frmDateInfoDemo`، `frmPersianKeyboardDemo`، `frmPickerDemo`.

4. **نام‌ها و وابستگی‌ها را کنترل کنید**:
   - `modDatePicker` نام فرم `frmCal` را مستقیم صدا می‌زند: `DoCmd.OpenForm "frmCal", acNormal, , , , acDialog, initial`. اگر نام فرم را عوض کردید، این خط را هم تغییر دهید.
   - `modHolidayEngine` نام جدول‌ها را در ثابت‌های `TBL_GENERAL`، `TBL_YEAR` و `TBL_SETTINGS` نگه می‌دارد. اگر نام جدول‌ها را عوض کردید، این سه ثابت را به‌روزرسانی کنید.
   - `Usage-Demo` فرم‌های دیگر را با نام دقیقشان باز می‌کند (`frmConvertDemo`، `frmDateMathDemo`، `frmDateInfoDemo`، `frmPersianKeyboardDemo`، `frmHol`، `frmPickerDemo`). اگر نامی را تغییر دادید، `DoCmd.OpenForm` مربوطه در `Usage-Demo` را اصلاح کنید.
   - اگر در فایل مقصد از قبل متغیرهای عمومی `FORMSIGNAL` یا `STRDATE` در ماژول دیگری (مثلاً `myDate` قدیمی) دارید، تعریف قدیمی را حذف کنید؛ در غیر این صورت Access خطای Duplicate Declaration می‌دهد. این دو متغیر الان در `modDatePicker` تعریف شده‌اند.
   - هیچ Reference اضافه‌ای لازم نیست.

5. **راه‌اندازی و بررسی**:
   - کد را کامپایل کنید (`Debug → Compile` در VBE).
   - در پنجرهٔ Immediate (`Ctrl+G`) اجرا کنید:

     ```vb
     ?RunAllTests(True)
     ?EnsureCalendarSettings()
     ?EnsureHolidaysForYear(1405)
     ```

     خروجی `RunAllTests(True)` باید `True` باشد؛ `EnsureHolidaysForYear(1405)` تعداد تعطیلات سال ۱۴۰۵ را برمی‌گرداند.
   - فرم `Usage-Demo` یا `frmHol` را باز کنید و نتیجه را ببینید.

#### حداقل‌های مفید برای واردکردن

- فقط برای تبدیل و محاسبه: `modCalendarConverter` کافی است.
- برای انتخابگر: `modCalendarConverter` + `modDatePicker` + `frmCal`.
- برای تعطیلات: `modCalendarConverter` + `modHolidayEngine` + هر سه جدول + `frmHol` (و `frmCal` برای نمایش تعطیلات روی تقویم).
- ماژول‌ها و فرم‌ها داخل خود `example.accdb` هستند؛ اگر فایل `.bas` جداگانه می‌خواهید، در VBE روی ماژول راست‌کلیک کرده و **Export File** بزنید.

### ب) استفاده از پروژه به‌عنوان قالب (Template)

1. **کپی فایل**: از `example.accdb` یک کپی با نام پروژهٔ خود بسازید و فایل اصلی و نسخهٔ `example - backup.accdb` را دست‌نخورده نگه دارید.
2. **فرم شروع**: در فایل نمونه، **File → Options → Current Database → Display Form** روی `Usage-Demo` تنظیم شده است؛ پس با باز شدن فایل، این فرم نمایش داده می‌شود. در قالب جدید می‌توانید این تنظیم را تغییر دهید یا آن را حذف کنید.
3. **حفظ یا حذف فرم‌های نمایشی**:
   - فرم‌های اصلی/عملیاتی: `Usage-Demo`، `frmCal`، `frmHol`.
   - فرم‌های نمایشی با پسوند `Demo`: `frmConvertDemo`، `frmDateMathDemo`، `frmDateInfoDemo`، `frmPersianKeyboardDemo`، `frmPickerDemo`.
   - اگر فرم‌های Demo را حذف می‌کنید، دکمه‌ها و کدهای مربوط به آن‌ها را در `Usage-Demo` هم حذف/اصلاح کنید تا خطای بازکردن فرم وجود نداشته باشد.
4. **داده‌های نمونه را با داده‌های خود جایگزین کنید**:
   - قواعد تعطیلات را در `tblGeneralHolidays` ویرایش کنید. مقدار `hCalendar` باید دقیقاً با خروجی `CalendarNameShamsi()` (یعنی «شمسی») یا `CalendarNameGhamari()` (یعنی «قمری») یکسان باشد.
   - جدول `tblHolidaysInAGivenYear` را خالی کنید یا سال‌های قبلی را نگه دارید و برای سال‌های جدید با `GenerateHolidaysForYear` / `EnsureHolidaysForYear` یا دکمهٔ «بازسازی سال» در `frmHol` تعطیلات را تولید کنید.
   - در `tblCalendarOffsets` فقط **یک ردیف** نگه دارید؛ `OffsetDays` را بین `-3` تا `+3` تنظیم کنید و در صورت نیاز `Note` را تغییر دهید.
5. **نام‌ها را در صورت تغییر به‌روزرسانی کنید**: به دلیل ارجاع‌های مستقیم به نام جدول‌ها و فرم‌ها، در صورت تغییر نام `frmCal`، جدول‌ها یا فرم‌های Demo، کدهای مربوطه را هم اصلاح کنید (بخش ۲-الف، گام ۴).
6. **تمیزکاری و استقرار**:
   - `Compact & Repair` را اجرا کنید و کد را کامپایل کنید.
   - در صورت نیاز به فایل اجرایی، نسخهٔ `.accde` بگیرید.
   - اگر برنامه چندکاربره است، جدول‌ها را به یک Backend جدا منتقل و در Frontend لینک کنید؛ ماژول‌ها و فرم‌ها بدون تغییر باقی می‌مانند.
   - در محیط عملیاتی، در شروع برنامه `EnsureCalendarSettings` را صدا بزنید تا آفست ذخیره‌شدهٔ قمری در حافظه بارگذاری شود.

---

## ۳) راهنمای استفاده از قابلیت‌ها و توابع

### ۳.۰ قواعد پایه

- **نوع تقویم (`CalendarKind`)**:

  ```vb
  ckGregorian = 0   ' میلادی
  ckJalali    = 1   ' شمسی
  ckHijri     = 2   ' قمری
  ```

- **قالب تاریخ**: خروجی رشته‌ای توابع تبدیل، معمولاً `YYYY/MM/DD` است (با ارقام لاتین). ورودی‌ها می‌توانند به شکل‌های `YYYY/MM/DD`، `YYYY-MM-DD`، `YYYY.MM.DD`، `#YYYY/M/D#` یا `YYYYMMDD` باشند؛ ارقام فارسی نیز پذیرفته می‌شوند.
- **شمارهٔ روز هفته**: `0` = شنبه، `1` = یکشنبه، ...، `6` = جمعه. در ایران جمعه روز تعطیل آخر هفته در نظر گرفته می‌شود.
- **آفست قمری**: عدد صحیح بین `-3` و `+3` روز. این آفست در تبدیل‌های قمری ↔ میلادی/شمسی و در تولید تعطیلات قمری اعمال می‌شود، ولی روی محاسبات صرفاً قمری (مثل اضافه کردن روز به یک تاریخ قمری) اثری ندارد.
- **خطاها** (از `modCalendarConverter`): `vbObjectError + 1001` (خارج از محدوده)، `+1002` (تاریخ نامعتبر)، `+1010` (خطای تجزیه/Parse)، `+1020` (آرگومان نامعتبر). توابع `...IfValid` و `TryParseYMD` به‌جای خطا مقدار `False` برمی‌گردانند.
- **پنجرهٔ Immediate** ممکن است فارسی را `?` نشان دهد؛ خروجی فارسی را در فرم یا `MsgBox` ببینید.

### ۳.۱ مثال‌های سریع (پنجرهٔ Immediate)

```vb
' اجرای آزمون‌های خودکار
?RunAllTests(True)                              ' آزمون سریع؛ True یعنی موفق
?RunAllTests                                    ' آزمون کامل‌تر (روزبه‌روز ۱۹۰۰ تا ۲۱۰۰)
?UsageExamples                                  ' چاپ مثال‌ها در Immediate

' تبدیل‌ها
?GregorianToJalali(Date)                        ' امروز به شمسی
?TodayJalali()
?GregorianToHijri(Date)
?JalaliToHijri(1405, 7, 11)
?ConvertDateStr(ckGregorian, "2026-10-03", ckJalali)
?ConvertAnyDate(ckGregorian, 20261003, ckJalali, "-")

' اعتبارسنجی و کبیسه
?IsValidJalaliDateStr("1404/12/30")
?IsLeapJalali(1403)
?JalaliMonthLength(1403, 12)

' محاسبات
?JalaliDateAdd("d", 10, "1405/07/11")
?JalaliDateAdd("m", 6, "1404/06/31")            ' روز در ماه مقصد Clamp می‌شود
?JalaliDateDiff("d", "1404/01/01", "1405/01/01")
?CalDiffDays(ckJalali, 1404, 1, 1, 1405, 1, 1)

' نمایش فارسی (در فرم یا MsgBox)
MsgBox FormatJalali("1405/07/11", "dddd d mmmm yyyy")
MsgBox JalaliDateToTextFull(1405, 7, 11)
MsgBox FormatCalDate(ckJalali, 1405, 7, 11, "yyyy/mm/dd", "fa", True)

' استفاده در Query
?ToJalaliNz(DateSerial(2026, 10, 3))
```

### ۳.۲ تبدیل، اعتبارسنجی و قالب‌بندی

- تبدیل مستقیم با `Date` میلادی: `GregorianToJalali(Date)`، `GregorianToHijri(Date)`، `TodayJalali()`، `TodayHijri()`.
- تبدیل شمسی/قمری به میلادی: `JalaliToGregorian(y, m, d)`، `JalaliStrToGregorian("1405/07/11")`، `HijriToGregorian(...)`، `HijriStrToGregorian(...)`.
- تبدیل شمسی ↔ قمری: `JalaliToHijri(...)`، `HijriToJalali(...)`.
- تبدیل عمومی: `CalConvert` (ورودی/خروجی عددی)، `ConvertDateStr` (رشته به رشته)، `ConvertAnyDate` (ورودی Variant/عدد/رشته).
- اعتبارسنجی: `CalIsValid`، `IsValidJalaliDate`، `IsValidJalaliDateStr`، `IsValidHijriDate`، `IsValidHijriDateStr`، `IsValidGregorianDate`، `IsValidDateGeneric`.
- تجزیهٔ ورودی: `TryParseYMD` فقط ساختار رشته را بررسی می‌کند و تاریخ را اعتبارسنجی نمی‌کند؛ برای اعتبارسنجی واقعی بعد از آن `CalIsValid` را صدا بزنید.

#### قالب‌بندی با `FormatCalDate`

```vb
FormatCalDate(ckJalali, 1405, 7, 11, "dddd d mmmm yyyy")
FormatCalDate(ckJalali, 1405, 7, 11, "yyyy/mm/dd", "fa", True)   ' با ارقام فارسی
FormatJalali("1405/07/11", "dddd d mmmm yyyy", "fa")
FormatHijri("1448/04/20", "d mmmm yyyy", "en")
```

الگوهای پشتیبانی‌شده در `FormatCalDate`:

- `y` / `yy`: دو رقم آخر سال؛ `yyy` / `yyyy`: سال چهار رقمی
- `m`: شمارهٔ ماه؛ `mm`: ماه دو رقمی؛ `mmm` یا بیشتر: نام ماه
- `d`: شمارهٔ روز؛ `dd`: روز دو رقمی؛ `ddd` یا بیشتر: نام روز هفته
- `\`: برای درج حرف معمولی (مثلاً `\y`)؛ بقیهٔ کاراکترها عیناً کپی می‌شوند
- پارامتر `lang`: `"fa"` (پیش‌فرض)، `"en"`، `"ar"` (برای نام‌های قمری/عربی)
- پارامتر `persianDigits`: اگر `True` باشد، ارقام خروجی فارسی می‌شوند

> `FormatGregorian` از `Format()` خود VBA استفاده می‌کند و نام ماه/روز آن به زبان ویندوز وابسته است. برای خروجی پایدار و مستقل از Locale از `FormatCalDate(ckGregorian, ...)` استفاده کنید.

### ۳.۳ محاسبات، اختلاف‌ها و سن

- رشته‌ای و عمومی: `JalaliDateAdd(interval, n, "1405/07/11")` و `HijriDateAdd(...)`.
- نوع `interval` برای جمع/تفریق: `"d"` (روز)، `"ww"` (هفته)، `"m"` (ماه)، `"q"` (سه‌ماهه)، `"yyyy"` (سال). `n` منفی یعنی تفریق. در صورت نامعتبر بودن روز در ماه مقصد، روز به آخرین روز همان ماه محدود می‌شود (مثلاً `1404/06/31 + 6 ماه`).
- میلادی با `Date`: `AddDays`، `AddWeeks`، `AddMonthsGregorian`، `AddYearsGregorian`، `AddSeconds`، `AddMinutes`، `AddHours`.
- اختلاف: `JalaliDateDiff("d"|"ww"|"m"|"q"|"yyyy", s1, s2)` و `HijriDateDiff(...)`؛ اگر تاریخ دوم زودتر باشد منفی برمی‌گرداند.
- اختلاف کامل و تجزیه‌شده:
  - `CalDiffDays`، `CalDiffMonths`، `CalDiffYears`: تعداد روز / ماه کامل / سال کامل.
  - `CalDiffYMD`: خروجی سال/ماه/روز (همیشه نامنفی؛ در صورت معکوس بودن ترتیب، دو تاریخ جابه‌جا می‌شوند).
- سن: `CalculateAgeGregorian(birthDate, Optional asOfDate)`، `CalculateAgeJalali(y, m, d)`، `CalculateAgeHijri(y, m, d)` (دو مورد آخر تا امروز).
- تاریخ + ساعت: `CalAddTimeStr`، `AddTimeToJalali`، `AddTimeToHijri`. ورودی می‌تواند `"YYYY/MM/DD HH:NN:SS"` یا کوتاه‌تر (`"HH"`، `"HH:NN"`) باشد.

```vb
?JalaliDateAdd("d", 10, "1405/07/11")
?JalaliDateAdd("ww", 2, "1405/07/11")
?JalaliDateAdd("m", -5, "1405/07/11")
?AddTimeToJalali("1403/12/30 23:59:59", 1)       ' عبور از سال
?JalaliDateDiff("m", "1400/01/31", "1405/07/11") ' ماه‌های کامل
```

### ۳.۴ انتخابگر تاریخ شمسی (`modDatePicker` + `frmCal`)

`PickJalaliDate` فرم `frmCal` را به‌صورت Modal باز می‌کند و پس از انتخاب/لغو/پاک‌کردن، کد وضعیت برمی‌گرداند:

```vb
Public Function PickJalaliDate(ByRef chosen As String, _
                               Optional ByVal initial As String = "") As Long
```

- `chosen`: در صورت انتخاب، تاریخ شمسی به شکل `"YYYY/MM/DD"` (مثلاً `"1405/07/11"`).
- `initial`: تاریخ اولیهٔ نمایش تقویم (مثلاً `"1405/07/11"`).
- کدهای بازگشتی:

  ```vb
  PICK_SELECTED = 0   ' تاریخ انتخاب شد؛ chosen پر است
  PICK_CANCEL   = 1   ' لغو شد (دکمهٔ Cancel، Esc یا بستن پنجره)
  PICK_ERASE    = 2   ' کاربر تاریخ را پاک کرد (Clear date)
  ```

نمونهٔ استفاده در رویداد Double-Click یک TextBox:

```vb
Private Sub txtDate_DblClick(Cancel As Integer)
    Dim s As String
    Dim res As Long

    res = PickJalaliDate(s, Nz(Me.txtDate, ""))
    Select Case res
        Case PICK_SELECTED
            Me.txtDate = s                         ' متن شمسی
            ' برای ذخیره به‌صورت Date واقعی:
            ' Me.dtmBirth = JalaliStrToGregorian(s)
        Case PICK_ERASE
            Me.txtDate = Null
        Case Else
            ' PICK_CANCEL: بدون تغییر
    End Select
End Sub
```

نکات:

- `PickJalaliDate` برای کار کردن به فرم `frmCal` (با همین نام) نیاز دارد و خودِ `frmCal` از `modCalendarConverter` استفاده می‌کند.
- `frmCal` به‌صورت Modal/Popup باز می‌شود و انتخاب روز، دکمهٔ «امروز»، دکمهٔ «پاک کردن تاریخ»، Esc، Cancel یا بستن پنجره را به کد وضعیت تبدیل می‌کند.
- دو متغیر عمومی `FORMSIGNAL` و `STRDATE` در `modDatePicker` تعریف شده‌اند؛ `frmCal` هنگام انتخاب، `STRDATE` را با تاریخ فشردهٔ `YYYYMMDD` پر می‌کند. اگر ماژول قدیمی‌ای با همین نام متغیرها دارید، تعریف‌های تکراری را حذف کنید.

### ۳.۵ کیبورد فارسی (`modPersianMapping`)

هدف این ماژول تبدیل متنی است که کاربر با **موقعیت کلیدهای انگلیسی** تایپ می‌کند (مثلاً `sghl nkdh`) به متن فارسی یونیکد (`سلام دنیا`).

```vb
?EnglishToFarsi2("sghl nkdh")     ' سلام دنیا
?Farsi("sghl nkdh")              ' همان EnglishToFarsi2
?EnglishToFarsi("sghl nkdh")     ' روش قدیمی (فقط کلیدهای بدون Shift)
?GenerateChrWCode("sghl nkdh")   ' رشته‌ای از ChrW(...) & ...
```

نکات:

- `EnglishToFarsi2` چیدمان کامل «Persian (Standard) / ISIRI 9147» را پشتیبانی می‌کند: کلیدهای بدون Shift (سطح ۱) و کلیدهای با Shift (سطح ۲).
- `Farsi` نام مستعار و ساده‌تری است که مستقیماً `EnglishToFarsi2` را صدا می‌زند.
- `EnglishToFarsi` فقط ۳۳ کلید بدون Shift را پوشش می‌دهد و برای سازگاری با کد قدیمی باقی مانده است.
- `Shift+B` در چیدمان فارسی معادل نیم‌فاصله (ZWNJ، کد یونیکد `U+200C`) است و به همان نیم‌فاصله تبدیل می‌شود. `Shift+Space` عمداً تبدیل نمی‌شود چون از کلید فاصلهٔ معمولی قابل تشخیص نیست.
- فاصله، ارقام و نویسه‌های ناشناختهٔ دیگر بدون تغییر عبور می‌کنند.
- `GenerateChrWCode` خروجی متنی شامل دنبالهٔ `ChrW(...)` تولید می‌کند که می‌توانید برای جلوگیری از خرابی یونیکد در کد VBA کپی کنید.
- برای دیدن خروجی فارسی، از فرم `frmPersianKeyboardDemo` یا `MsgBox` استفاده کنید.

### ۳.۶ تعطیلات و آفست قمری (`modHolidayEngine`)

جریان کار تعطیلات:

1. قواعد در `tblGeneralHolidays` (روز و ماه شمسی یا قمری + نام) نگهداری می‌شوند.
2. `GenerateHolidaysForYear(jy)` یا `EnsureHolidaysForYear(jy)` قواعد را به تاریخ‌های واقعی شمسی سال `jy` تبدیل و در `tblHolidaysInAGivenYear` ذخیره می‌کند.
3. `frmHol` برای مرور/تولید مجدد سال و ذخیرهٔ آفست استفاده می‌شود.
4. `frmCal` هنگام رسم هر ماه، تعطیلات همان ماه را از `tblHolidaysInAGivenYear` می‌خواند و با رنگ سبز متمایز می‌کند.
5. `Usage-Demo` امروز را در سه تقویم، تعداد تعطیلات سال جاری و آفست قمری را نمایش می‌دهد؛ پس از انتخاب یک تاریخ، نام تعطیلات آن تاریخ (در صورت وجود) را هم نشان می‌دهد.

نمونه‌ها:

```vb
?EnsureCalendarSettings()               ' بارگذاری آفست از جدول در حافظه
?EnsureHolidaysForYear(1405)            ' اگر سال خالی است، تولید کن
?HolidayCountForYear(1405)              ' تعداد تعطیلات سال
?HolidayNameOn(1405, 10, 16)            ' نام تعطیلات آن روز (در صورت وجود)
?GenerateHolidaysForYear(1405, True)    ' پاک‌کردن و تولید مجدد سال
?FormatHolidayDate(14051016)            ' "1405/10/16"
?HolidayWeekday(14051016)               ' نام روز هفته به فارسی

' ذخیرهٔ آفست (این مقدار در جدول می‌ماند):
?SaveHijriOffset(1, "Local sighting")   ' آفست +1 روز
?LoadHijriOffset()                      ' خواندن مجدد (1)
?SaveHijriOffset(0, "Default (tabular Hijri)")   ' بازگشت به حالت پیش‌فرض
```

نکات مهم:

- بعد از تغییر آفست، تعطیلات قمری سال‌های تولیدشده باید بازسازی شوند؛ `SaveHijriOffset` فقط آفست را ذخیره می‌کند و `frmHol` پس از ذخیره، سال جاری را دوباره تولید می‌کند. برای سال‌های دیگر `GenerateHolidaysForYear(year, True)` را صدا بزنید.
- `GenerateHolidaysForYear` در صورت خطا مقدار `-1` برمی‌گرداند؛ در حالت عادی تعداد ردیف‌های درج‌شده را برمی‌گرداند.
- اگر قاعدهٔ قمری روزی مثل ۳۰ را در ماه ۲۹ روزه داشته باشد، روز به آخرین روز ماه (۲۹) محدود می‌شود.
- `hCalendar` باید دقیقاً «شمسی» یا «قمری» باشد؛ در غیر این صورت آن قاعده در تولید نادیده گرفته می‌شود.
- `Hdate` در جدول تولیدشده همیشه تاریخ **شمسی فشرده** (`YYYYMMDD`) است، حتی اگر قاعده اصلی قمری بوده باشد.

### ۳.۷ استفاده در Query و کنترل‌های فرم

برای استفاده در Queryها، توابع Null-safe در دسترس‌اند:

```sql
SELECT ToJalaliNz([BirthDate]) AS ShamsiBirth,
       ToHijriNz([BirthDate])  AS HijriBirth
FROM People;
```

```sql
UPDATE People
SET BirthDate = FromJalaliNz([ShamsiBirth])
WHERE FromJalaliNz([ShamsiBirth]) Is Not Null;
```

- `ToJalaliNz(v)`، `FromJalaliNz(v)`، `ToHijriNz(v)`، `FromHijriNz(v)` برای `Null`، مقدار خالی یا ورودی نامعتبر مقدار `Null` برمی‌گردانند و خطا نمی‌دهند.
- در کنترل‌های فرم می‌توانید مستقیماً از این توابع به‌عنوان `ControlSource` یا در رویدادها استفاده کنید:

  ```vb
  Me.txtShamsi = ToJalaliNz(Me.BirthDate)
  Me.BirthDate = FromJalaliNz(Me.txtShamsi)
  ```

- در Select/Update Queryهای Access، این توابع عمومی VBA قابل صدا زدن هستند؛ فقط دقت کنید نام کنترل/فیلد با `[ ]` نوشته شود.

### ۳.۸ آزمون خودکار

```vb
?RunAllTests(True)   ' آزمون سریع (بازه‌های کوچک‌تر)
?RunAllTests         ' آزمون کامل
```

- خروجی `True` یعنی همهٔ بررسی‌ها موفق بوده‌اند؛ در غیر این صورت جزئیات `FAIL:` در پنجرهٔ Immediate چاپ می‌شود.
- اجرای کامل شامل پیمایش روزبه‌روز از ۱۹۰۰ تا ۲۱۰۰ (حدود ۷۳٬۰۰۰ روز) است و چند ثانیه طول می‌کشد. حالت `quick` بازه‌های کوچک‌تری (حدود ۱۹۹۰ تا ۲۰۳۰) را بررسی می‌کند.
- در `Usage-Demo` دکمهٔ «خودآزمایی» همین آزمون سریع را اجرا می‌کند.

---

## ۴) ساختار پروژه

### ۴.۱ ساختار پوشه

```text
017-AccessMCP/
├─ example.accdb              ' فایل اصلی پروژه
├─ example - backup.accdb     ' نسخهٔ پشتیبان قدیمی‌تر
└─ README.md                  ' همین مستند
```

ماژول‌ها، فرم‌ها و جدول‌ها همگی داخل `example.accdb` هستند؛ فایل‌های `.bas` جداگانه‌ای در پوشه وجود ندارد.

### ۴.۲ ساختار داخل فایل Access

```text
example.accdb
├─ Tables
│  ├─ tblCalendarOffsets
│  ├─ tblGeneralHolidays
│  └─ tblHolidaysInAGivenYear
├─ Modules
│  ├─ modCalendarConverter      ' هستهٔ تبدیل و محاسبات تقویم (حدود ۲۴۲۲ خط)
│  ├─ modDatePicker             ' پوشش انتخابگر تاریخ برای frmCal
│  ├─ modPersianMapping         ' تبدیل چیدمان کیبورد انگلیسی به فارسی
│  └─ modHolidayEngine          ' تولید تعطیلات و ذخیرهٔ آفست قمری
└─ Forms
   ├─ Usage-Demo                ' مرکز راهنما و ناوبری
   ├─ frmCal                    ' انتخابگر تاریخ شمسی (هسته)
   ├─ frmHol                    ' مدیریت تعطیلات و آفست (هسته)
   ├─ frmConvertDemo            ' نمایشی: تبدیل تاریخ
   ├─ frmDateMathDemo           ' نمایشی: محاسبات تاریخ
   ├─ frmDateInfoDemo           ' نمایشی: اطلاعات تاریخ، نام‌ها و حروف
   ├─ frmPersianKeyboardDemo    ' نمایشی: کیبورد فارسی
   └─ frmPickerDemo             ' نمایشی: انتخابگر و کدهای بازگشتی
```

- Query سفارشی: ندارد (RowSource فرم‌ها در VBA ساخته می‌شود).
- Macro: ندارد.
- Report: ندارد.
- رابطهٔ رسمی (Relationship) بین جدول‌ها: تعریف نشده؛ ارتباط منطقی از طریق کد و بازهٔ `Hdate` برقرار می‌شود.

### ۴.۳ جدول‌ها

#### `tblGeneralHolidays` — قواعد تعطیلات

| فیلد | نوع | توضیح |
|---|---|---|
| `ID` | AutoNumber | شناسهٔ ردیف |
| `hDay` | Long | روز ماه (شمسی یا قمری، بسته به `hCalendar`) |
| `hMonth` | Long | شمارهٔ ماه (۱ تا ۱۲) |
| `hCalendar` | Text(255) | نوع تقویم قاعده: «شمسی» یا «قمری» |
| `hName` | Text(255) | نام مناسبت/تعطیل |

- داده‌های نمونه: **۲۶ قاعده** شامل ۱۰ قاعدهٔ شمسی و ۱۶ قاعدهٔ قمری.
- برای تطبیق دقیق با موتور، `hCalendar` را با `CalendarNameShamsi()` یا `CalendarNameGhamari()` پر کنید، نه با تایپ دستی.

#### `tblHolidaysInAGivenYear` — تعطیلات تولیدشده

| فیلد | نوع | توضیح |
|---|---|---|
| `ID` | AutoNumber | شناسهٔ ردیف |
| `Hdate` | BigInt | تاریخ شمسی فشرده به شکل `YYYYMMDD`؛ مثال: `14051016` |
| `hoffset` | Long | آفست قمری اعمال‌شده (برای قواعد قمری) یا ۰ برای قواعد شمسی |
| `hType` | Text(255) | نوع قاعدهٔ اصلی: «شمسی» یا «قمری» |
| `HDiscription` | Text(255) | نام/توضیح تعطیلات (کپی‌شده از `hName`) |

- داده‌های نمونه: **۸۱ ردیف** برای سال‌های ۱۴۰۴ (۲۸ ردیف)، ۱۴۰۵ (۲۷ ردیف) و ۱۴۰۶ (۲۶ ردیف).
- `Hdate` همیشه تاریخ شمسی است؛ حتی اگر مناسبت در اصل قمری باشد، پس از تبدیل به تاریخ شمسی همان سال ذخیره می‌شود.
- فیلد `Hdate` از نوع `BigInt` است تا با مقادیر `YYYYMMDD` سازگار باشد. در نسخه‌های قدیمی‌تر Access که `BigInt` ندارد می‌توانید آن را به `Long` تغییر دهید؛ این مقادیر در `Long` جا می‌شوند.

#### `tblCalendarOffsets` — تنظیمات آفست قمری

| فیلد | نوع | توضیح |
|---|---|---|
| `ID` | AutoNumber | شناسهٔ ردیف |
| `OffsetDays` | Long | آفست قمری بین `-3` و `+3` روز |
| `Note` | Text(255) | توضیح/یادداشت |

- این جدول باید **فقط یک ردیف** داشته باشد.
- دادهٔ نمونه: `ID = 1`، `OffsetDays = 0`، `Note = "Default (tabular Hijri)"`.
- `EnsureCalendarSettings` در صورت خالی بودن جدول یک ردیف پیش‌فرض می‌سازد؛ اگر مقدار خارج از `-3..+3` باشد آن را ۰ در نظر می‌گیرد.
- `SaveHijriOffset` مقدار را در همین ردیف ذخیره می‌کند و بلافاصله `SetHijriOffset` را هم در حافظه اعمال می‌کند.

### ۴.۴ جریان داده و ارتباط اجزا

```text
tblGeneralHolidays (قواعد)
        │
        ▼
GenerateHolidaysForYear / EnsureHolidaysForYear   (modHolidayEngine)
        │
        ▼
tblHolidaysInAGivenYear (تعطیلات هر سال، Hdate = YYYYMMDD شمسی)
        │
        ├──► frmHol          (نمایش/بازسازی/ویرایش آفست)
        ├──► frmCal          (هایلایت تعطیلات هر ماه)
        └──► Usage-Demo      (تعداد تعطیلات سال، آفست قمری و نام تعطیلات تاریخ انتخاب‌شده)

tblCalendarOffsets.OffsetDays
        │  EnsureCalendarSettings() / LoadHijriOffset()
        ▼
SetHijriOffset → modCalendarConverter (تبدیل‌های قمری و تولید تعطیلات قمری)
```

- `modCalendarConverter` نقطهٔ اتکای همهٔ تبدیل‌هاست: فرم‌ها، `modHolidayEngine` و `modDatePicker` (از طریق `frmCal`) از آن استفاده می‌کنند.
- `modDatePicker` یک لایهٔ نازک روی `frmCal` است؛ خودش تبدیل تاریخ انجام نمی‌دهد و فقط فرم را باز می‌کند و کد وضعیت/رشتهٔ انتخاب‌شده را برمی‌گرداند.
- `frmCal` تاریخ شمسی را نمایش می‌دهد و از `tblHolidaysInAGivenYear` برای رنگ‌آمیزی تعطیلات استفاده می‌کند.
- `modHolidayEngine` تعطیلات را از قواعد می‌سازد و آفست را ذخیره/بارگذاری می‌کند.

### ۴.۵ فرم‌ها

| فرم | دسته | نقش و امکانات |
|---|---|---|
| `Usage-Demo` | هسته / مرکز راهنما | نمایش امروز در سه تقویم، جعبهٔ انتخاب تاریخ با اعتبارسنجی، انتخاب سریع با `PickJalaliDate`، دکمه‌های ناوبری به تمام فرم‌های نمایشی، اجرای خودآزمایی |
| `frmCal` | هسته / انتخابگر | تقویم ماهانهٔ شمسی با ۴۲ خانه، هایلایت جمعه‌ها، تعطیلات و امروز، انتخاب ماه/سال، دکمه‌های امروز/برو به امروز/پاک کردن/لغو، راهنما، برگرداندن کد `PICK_SELECTED`/`PICK_CANCEL`/`PICK_ERASE` |
| `frmHol` | هسته / مدیریت تعطیلات | انتخاب سال شمسی، لیست تعطیلات تولیدشده، بازسازی سال، تنظیم و ذخیرهٔ آفست `-3..+3`، نمایش تعداد و منبع داده |
| `frmConvertDemo` | نمایشی | تبدیل تاریخ از میلادی/شمسی/قمری به هر سه تقویم، دکمهٔ امروز، انتخابگر تاریخ، نمایش جزئیات و کلمات فارسی |
| `frmDateMathDemo` | نمایشی | افزودن/تفریق روز، هفته، ماه، سال به تاریخ مبنا، محاسبهٔ اختلاف دو تاریخ (روز، هفته، ماه، سال، Y/M/D، سن) |
| `frmDateInfoDemo` | نمایشی | نمایش اطلاعات کامل یک تاریخ شمسی: تبدیل‌ها، قالب‌ها، روز هفته، فصل، کلمات، اعداد ترتیبی، کبیسه بودن، طول سال/ماه و ...؛ تبدیل عدد به حروف |
| `frmPersianKeyboardDemo` | نمایشی | تبدیل زندهٔ تایپ با کیبورد انگلیسی به فارسی؛ نمایش خروجی `EnglishToFarsi2`، روش قدیمی `EnglishToFarsi` و `GenerateChrWCode` |
| `frmPickerDemo` | نمایشی | نمایش استفاده از `PickJalaliDate`، کدهای بازگشتی ۰/۱/۲، تبدیل نتیجه به میلادی/قمری و مقدار `Date` واقعی |

#### جزئیات بیشتر فرم‌های کلیدی

- **`Usage-Demo`**:
  - در `Form_Load` ابتدا `EnsureCalendarSettings` و سپس `EnsureHolidaysForYear` برای سال جاری را اجرا می‌کند و امروز را در سه تقویم پر می‌کند.
  - جعبهٔ تاریخ (`txtDate`) با دوبار کلیک یا دکمهٔ «انتخاب سریع» انتخابگر را باز می‌کند؛ با تایپ دستی و فشردن Enter یا خروج از کنترل، تاریخ با `AfterUpdate` اعتبارسنجی و تبدیل می‌شود.
  - بعد از انتخاب، وضعیت شامل تاریخ انتخاب‌شده، معادل میلادی و قمری، نام روز هفته، نام تعطیلات (در صورت وجود) و تاریخ به حروف فارسی است.
  - دکمهٔ «خودآزمایی» `RunAllTests(True)` را اجرا می‌کند و نتیجه را نمایش می‌دهد.

- **`frmCal`**:
  - با `OpenArgs` می‌تواند روی تاریخ اولیه باز شود (مثلاً `"1405/07/11"`)؛ اگر معتبر نباشد روی امروز باز می‌شود.
  - ۴۲ خانهٔ روز (`tgl01` تا `tgl42`) دارد؛ ستون‌ها از شنبه شروع می‌شوند.
  - رنگ‌ها: جمعه‌ها پس‌زمینهٔ قرمز تیره، تعطیلات پس‌زمینهٔ سبز، و امروز پس‌زمینهٔ بنفش با کپشن «امروز».
  - کلیدها: `PageUp`/`PageDown` تغییر ماه؛ `Ctrl+PageUp`/`Ctrl+PageDown` تغییر سال؛ `Esc` لغو؛ `Enter` در جعبهٔ سال اعمال می‌کند؛ سایر کلیدها به‌جز در جعبهٔ سال مسدود هستند. `Tab` مجاز است.
  - دکمهٔ `?` راهنمای کلیدها و کارکردها را نشان می‌دهد. دکمهٔ «لیست تعطیلات» فرم `frmHol` را باز می‌کند.
  - در `CloseWith`: کد ۰ برای انتخاب، ۱ برای لغو و ۲ برای پاک‌کردن تاریخ ثبت می‌شود؛ بستن با X یا Esc به معنی لغو است (چون `PickJalaliDate` مقدار اولیه را `PICK_CANCEL` می‌گذارد).

- **`frmHol`**:
  - سال شمسی به‌صورت پیش‌فرض سال جاری است؛ دکمه‌های «سال قبل»/«سال بعد» و جعبهٔ سال (عدد ۱ تا ۳۰۰۰) آن را تغییر می‌دهند.
  - `RefreshYear` اگر برای سال انتخابی هیچ ردیفی نباشد، به‌طور خودکار `GenerateHolidaysForYear` را صدا می‌زند.
  - لیست با یک Query زمان اجرا پر می‌شود که ستون‌های تاریخ (`FormatHolidayDate`)، روز هفته (`HolidayWeekday`)، نوع و شرح را از `tblHolidaysInAGivenYear` می‌خواند.
  - دکمهٔ «بازسازی سال» تعطیلات همان سال را پاک و دوباره تولید می‌کند (بدون پنجرهٔ تأیید؛ با احتیاط استفاده کنید).
  - دکمهٔ «ذخیره آفست» مقدار را اعتبارسنجی، در جدول ذخیره و سال جاری را بازسازی می‌کند.

- **`frmPickerDemo`**:
  - دو دکمه برای باز کردن انتخابگر با تاریخ اولیه یا خالی، دکمهٔ پاک‌کردن محلی، دکمهٔ بازگشت به `Usage-Demo`.
  - `txtJalali` با دوبار کلیک انتخابگر را باز می‌کند و با تایپ دستی (`AfterUpdate`) اعتبارسنجی و تبدیل می‌شود.
  - کد وضعیت برگشتی و توضیح آن را در `txtStatus` نشان می‌دهد.

### ۴.۶ قاعدهٔ نام‌گذاری فرم‌ها

- فرم‌های **بدون** پسوند `Demo`: بخش‌های اصلی و قابل استفاده در برنامهٔ واقعی:
  - `Usage-Demo` (مرکز راهنما/نمونه)
  - `frmCal` (انتخابگر تاریخ)
  - `frmHol` (مدیریت تعطیلات)
- فرم‌های **دارای** پسوند `Demo`: نمایشی و اختیاری:
  - `frmConvertDemo`
  - `frmDateMathDemo`
  - `frmDateInfoDemo`
  - `frmPersianKeyboardDemo`
  - `frmPickerDemo`

اگر فرم‌های Demo را حذف می‌کنید، دکمه‌های ناوبری مربوطه در `Usage-Demo` (و در صورت وجود، ارجاع‌های دیگر) را هم حذف کنید.

---

## ۵) ماژول‌ها و توابع

### ۵.۱ `modCalendarConverter` — هستهٔ تقویم و تاریخ

**حجم:** حدود ۲۴۲۲ خط؛ **۱۵۶ رویهٔ عمومی** (شامل توابع تست و مثال).  
**نقش:** تبدیل، اعتبارسنجی، قالب‌بندی، محاسبات، اختلاف‌ها، نام‌ها، کلمات فارسی، آفست قمری، توابع Null-safe و آزمون خودکار.

اعلان‌های عمومی مهم:

```vb
Public Enum CalendarKind
    ckGregorian = 0
    ckJalali = 1
    ckHijri = 2
End Enum
```

ثابت‌های خصوصی خطا: `ERR_RANGE = vbObjectError + 1001`، `ERR_BADDATE = +1002`، `ERR_PARSE = +1010`، `ERR_ARG = +1020`.  
بازهٔ سال شمسی: `JALALI_MIN_YEAR = -61` تا `JALALI_MAX_YEAR = 3177`.

#### بخش ۰ — کمک‌تابع‌های سطح پایین (Private)

`Div` (تقسیم صحیح رو به صفر)، `Mod2`، `Pad`، `Fa` و `FAList` (ساخت متن فارسی از کدهای یونیکد)، `IsDigits`، `SameText`، `G2D`/`D2G` (میلادی ↔ JDN)، `JalCal`/`J2D`/`D2J` (شمسی ↔ JDN)، `H2D`/`D2H` (قمری ↔ JDN). این‌ها داخلی هستند و مستقیماً صدا زده نمی‌شوند.

#### بخش ۱ — میلادی ↔ JDN

- `GregorianToJDN(y, m, d)`، `JDNToGregorian(jdn, ByRef y, m, d)` — تبدیل میلادی ↔ عدد روز ژولیوسی.
- `DateToJDN(gDate)`، `JDNToDate(jdn)` — تبدیل با نوع `Date` اکسل/اکسس (سال ۱۰۰ تا ۹۹۹۹).
- `IsLeapGregorian(y)`، `GregorianMonthLength(y, m)`، `IsValidGregorianDate(y, m, d)` — کبیسه، طول ماه و اعتبار تاریخ میلادی.

#### بخش ۲ — شمسی ↔ JDN (الگوریتم Borkowski / jalaali-js)

- `IsLeapJalali(jy)`، `JalaliMonthLength(jy, jm)`، `IsValidJalaliDate(jy, jm, jd)`، `IsValidJalaliDateStr(jDateStr)` — کبیسه، طول ماه (۶ ماه اول ۳۱، ۵ ماه بعد ۳۰، اسفند ۲۹ یا ۳۰) و اعتبارسنجی تاریخ شمسی (عددی و رشته‌ای). بازهٔ سال معتبر `-61..3177` است.

#### بخش ۳ — قمری جدولی ↔ JDN + آفست

- `IsLeapHijri(hy)`، `HijriMonthLength(hy, hm)`، `IsValidHijriDate(hy, hm, hd)`، `IsValidHijriDateStr(hDateStr)` — کبیسه، طول ماه و اعتبار تاریخ قمری جدولی.
- `SetHijriOffset(days)` — تعیین آفست در حافظه؛ فقط `-3..+3` مجاز است.
- `GetHijriOffset()` — خواندن آفست فعلی حافظه.

آفست به این شکل اعمال می‌شود: در تبدیل قمری به میلادی/شمسی، `CalToJDN` برای قمری `H2D - offset` را برمی‌گرداند و در تبدیل میلادی/شمسی به قمری، `CalFromJDN` عدد `D2H` را با `jdn + offset` محاسبه می‌کند. نتیجه: با `offset = +1` تقویم قمری یک روز جلوتر می‌افتد. آفست روی تبدیل‌های صرفاً قمری اثری ندارد.

#### بخش ۴ — API عمومی تقویم (`CalendarKind`)

- `CalIsLeap(cal, y)`، `CalMonthLength(cal, y, m)`، `CalYearLength(cal, y)`، `CalIsValid(cal, y, m, d)` — عملیات مشترک برای هر سه تقویم.
- `CalToJDN(cal, y, m, d)`، `CalFromJDN(cal, jdn, ByRef y, m, d)` — تبدیل به/از JDN.
- `CalConvert(fromCal, y, m, d, toCal, ByRef oy, om, od)` — تبدیل عمومی بین دو تقویم (اعتبار تاریخ ورودی را بررسی و در صورت نامعتبر بودن خطا می‌دهد).
- `CalWeekday(cal, y, m, d, Optional oneBased = False)` — شمارهٔ روز هفته؛ پیش‌فرض شنبه = ۰؛ با `oneBased = True` از ۱ شروع می‌شود.
- `CalAddDays`، `CalAddWeeks`، `CalAddMonths`، `CalAddYears` — جمع/تفریق با `n` (منفی = تفریق) و خروجی از طریق `ByRef`؛ در ماه/سال، روز به ماه مقصد Clamp می‌شود.
- `CalAddSeconds(cal, y, m, d, h, mi, sec, delta, ByRef oy, om, od, oh, omi, osec)` — اضافه کردن ثانیه (اعشاری/منفی) به تاریخ و ساعت.
- `CalDiffDays`، `CalDiffMonths`، `CalDiffYears` — اختلاف روز، ماه‌های کامل و سال‌های کامل (علامت‌دار).
- `CalDiffYMD(cal, y1, m1, d1, y2, m2, d2, ByRef yrs, mths, dys)` — تجزیهٔ اختلاف به سال/ماه/روز (همیشه ≥ ۰؛ در صورت لزوم تاریخ‌ها جابه‌جا می‌شوند).

#### بخش ۵ — تجزیه و قالب‌بندی

- `ToLatinDigits(s)` / `ToPersianDigits(s)` — تبدیل ارقام فارسی/عربی به لاتین و برعکس.
- `TryParseYMD(s, ByRef y, m, d)` — تجزیهٔ `"Y/M/D"`، `"Y-M-D"`، `"Y.M.D"`، `"#Y/M/D#"`، `"YYYYMMDD"` با ارقام فارسی؛ فقط ساختار را بررسی می‌کند و تاریخ را اعتبارسنجی نمی‌کند.
- `ParseYMDString(s)` — همان تجزیه ولی در صورت نامعتبر بودن خطای `ERR_PARSE` می‌دهد و آرایهٔ `(y, m, d)` برمی‌گرداند.
- `ParseAnyDate(v, ByRef y, m, d)` — پذیرش `Date`، رشته یا عدد فشرده (مثل `20261021`)؛ `Date` به‌صورت میلادی خوانده می‌شود.
- `YMDToSlashString(y, m, d)` / `ToSlashString(y, m, d, Optional sep = "/")` — ساخت رشتهٔ تاریخ با صفرهای ابتدایی.
- `ToPackedLong(y, m, d)` — ساخت عدد فشردهٔ `YYYYMMDD`؛ `DateToCompactNumber(dt)` — همان برای `Date`.
- `ParseFlexibleGregorian(v)` — تبدیل ورودی‌های مختلف به `Date` میلادی معتبر (در صورت خطا Exception).
- `IsValidDateGeneric(v)` — اعتبارسنجی ورودی به‌عنوان تاریخ میلادی.
- `FormatGregorian(dt, Optional fmt = "yyyy/mm/dd")` — قالب‌بندی با `Format` VBA (وابسته به Locale ویندوز).
- `FormatCalDate(cal, y, m, d, fmt, Optional lang = "fa", Optional persianDigits = False)` — قالب‌بند اصلی با الگوهای `y/yy/yyy/yyyy`، `m/mm/mmm...`، `d/dd/ddd...`، `\` برای Escape، و زبان‌های `fa/en/ar`.
- `FormatJalali(jDateStr, ...)` / `FormatHijri(hDateStr, ...)` — پوشش سادهٔ `FormatCalDate` برای رشته‌های شمسی/قمری.

#### بخش ۶ — توابع نام‌دار تبدیل

- `ConvertDateStr(fromCal, s, toCal, Optional sep = "/")` — یک‌مرحله‌ای: رشته در یک تقویم → رشته در تقویم دیگر.
- `ConvertAnyDate(fromCal, v, toCal, Optional sep = "/")` — مشابه، با ورودی `Variant` (تاریخ/عدد/رشته)؛ در صورت عدم توانایی در تجزیه، رشتهٔ خالی برمی‌گرداند.
- میلادی → شمسی/قمری: `GregorianToJalali(gDate)`، `GregorianToJalaliYMD(gDate, ByRef jy, jm, jd)`، `GregorianToHijri(gDate)`، `GregorianToHijriYMD(gDate, ByRef hy, hm, hd)`.
- شمسی/قمری → میلادی: `JalaliToGregorian(jy, jm, jd)`، `JalaliStrToGregorian(jDateStr)`، `HijriToGregorian(hy, hm, hd)`، `HijriStrToGregorian(hDateStr)`.
- شمسی ↔ قمری: `JalaliToHijri(jy, jm, jd)`، `HijriToJalali(hy, hm, hd)`.
- استخراج اجزا: `GregorianYear/Month/Day(dt)`، `JalaliYear/Month/Day(jDateStr)`، `HijriYear/Month/Day(hDateStr)`.
- امروز/اکنون: `TodayGregorian()`، `TodayJalali()`، `TodayHijri()`، `NowGregorian()`، `NowJalali()` (شمسی با ساعت `YYYY/MM/DD HH:NN:SS`).

#### بخش ۷ — نام‌ها

- نام ماه‌ها: `JalaliMonthName(m)`، `JalaliMonthNameEN(m)`، `HijriMonthName(m, Optional lang = "fa")`، `GregorianMonthName(m, Optional lang = "en")`، `CalMonthName(cal, m, Optional lang = "fa")`.
- نام روزهای هفته (شنبه = ۰): `WeekdayNameFa(wd)`، `WeekdayNameEn(wd)`، `WeekdayNameAr(wd)`، `CalWeekdayName(cal, y, m, d, Optional lang = "fa")`.
- روز هفته و فصل شمسی: `JalaliWeekdayNumber(jy, jm, jd)`، `JalaliWeekdayName(jy, jm, jd, Optional lang = "fa")`، `JalaliSeason(jm)` (۱=بهار، ۲=تابستان، ۳=پاییز، ۴=زمستان)، `JalaliSeasonName(season)`.
- نام‌های قدیمی مبتنی بر `Date`: `DayOfWeekNumber(gDate)`، `DayOfWeekNameEN(gDate)`، `DayOfWeekNamePersian(gDate)`، `DayOfWeekNameArabic(gDate)`.

#### بخش ۸ — اعداد و تاریخ به حروف فارسی

- `NumberToPersianWords(n)` — عدد به حروف فارسی؛ پشتیبانی از عدد منفی و تا محدودهٔ `Long`؛ هزار به‌صورت «هزار» و نه «یک هزار» بیان می‌شود.
- `NumberToPersianOrdinal(n)` — عدد ترتیبی فارسی (مثلاً یکم، سوم، سی‌ام؛ برای بقیه پسوند «م» اضافه می‌شود).
- `JalaliDateToText(jy, jm, jd, Optional ordinalDay = False)` — تاریخ شمسی به حروف (مثلاً «یازدهم مهر هزار و چهارصد و پنج»). با `ordinalDay = True` روز به‌صورت ترتیبی می‌آید.
- `JalaliDateToTextStr(jDateStr, Optional ordinalDay = False)` — همان با ورودی رشته‌ای.
- `JalaliDateToTextFull(jy, jm, jd, Optional ordinalDay = False)` — نام روز هفته + تاریخ به حروف.
- `HijriDateToText(hy, hm, hd, Optional lang = "fa")` — تاریخ قمری به حروف با نام ماه.
- `DateToWordsFa(cal, y, m, d)` — تاریخ به حروف برای هر تقویم (نام قدیمی حفظ‌شده)؛ برای میلادی از نام ماه فارسی استفاده می‌کند.

#### بخش ۹ — محاسبات تاریخ (جمع و تفریق)

- میلادی با `Date`: `AddDays(gDate, n)`، `AddWeeks(gDate, n)`، `AddMonthsGregorian(gDate, n)`، `AddYearsGregorian(gDate, n)`.
- رشته‌ای عمومی: `JalaliDateAdd(interval, n, jDateStr)`، `HijriDateAdd(interval, n, hDateStr)`؛ `interval`: `"d"`، `"ww"`، `"m"`، `"q"`، `"yyyy"`.
- پوشش‌های نام‌دار شمسی: `AddDaysJalali`، `AddWeeksJalali`، `AddMonthsJalali`، `AddYearsJalali` (ورودی سال/ماه/روز عددی، خروجی رشته).
- پوشش‌های نام‌دار قمری: `AddDaysHijri`، `AddWeeksHijri`، `AddMonthsHijri`، `AddYearsHijri`.
- در همهٔ موارد `n` منفی یعنی تفریق و روز در ماه مقصد Clamp می‌شود.

#### بخش ۱۰ — تاریخ + ساعت

- `AddSeconds(dt, n)`، `AddMinutes(dt, n)`، `AddHours(dt, n)` — روی `Date` میلادی.
- `CalAddTimeStr(cal, dateTimeStr, deltaSeconds)` — افزودن ثانیه به رشتهٔ تاریخ/ساعت در هر تقویم و برگرداندن همان قالب.
- `AddTimeToJalali(jDateTimeStr, seconds, Optional minutes = 0, Optional hours = 0)` — پوشش شمسی.
- `AddTimeToHijri(hDateTimeStr, seconds, Optional minutes = 0, Optional hours = 0)` — پوشش قمری.
- قالب رشتهٔ ورودی/خروجی: `"YYYY/MM/DD HH:NN:SS"`؛ ساعت می‌تواند کوتاه‌تر (`"HH"` یا `"HH:NN"`) هم باشد.

#### بخش ۱۱ — اختلاف‌ها و سن

- `DateDiffDaysGregorian(d1, d2)`، `DateDiffDaysJalali(y1,m1,d1, y2,m2,d2)`، `DateDiffDaysHijri(...)` — اختلاف روز (علامت‌دار).
- `DateDiffDaysJalaliStr(s1, s2)`، `DateDiffDaysHijriStr(s1, s2)` — همان با ورودی رشته‌ای.
- `DateDiffWeeksGeneric(totalDaysDiff)` — تعداد هفته به‌صورت اعشاری (`Double`).
- `DateDiffYearsGregorian(d1, d2)`، `DateDiffYearsJalali(...)`، `DateDiffYearsHijri(...)` — سال‌های کامل.
- `JalaliDateDiff(interval, s1, s2)` / `HijriDateDiff(interval, s1, s2)` — `interval`: `"d"`، `"ww"` (هفتهٔ کامل)، `"m"` (ماه کامل)، `"q"` (سه‌ماههٔ کامل)، `"yyyy"` (سال کامل). اگر تاریخ دوم زودتر باشد منفی است.
- `CalculateAgeGregorian(birthDate, Optional asOfDate)` — سن میلادی در تاریخ مشخص (پیش‌فرض امروز).
- `CalculateAgeJalali(birthY, birthM, birthD)` / `CalculateAgeHijri(birthY, birthM, birthD)` — سن تا امروز.

#### بخش ۱۲ — ویژگی‌های تکمیلی

- `IsToday(dt)` — آیا تاریخ میلادی امروز است؟
- `IsWeekend(cal, y, m, d)` — آیا روز جمعه است؟ (جمعه = آخر هفته)
- مرزهای ماه/سال میلادی: `FirstDayOfMonthGregorian(dt)`، `LastDayOfMonthGregorian(dt)`.
- مرزهای ماه شمسی: `FirstDayOfMonthJalali(jy, jm)`، `LastDayOfMonthJalali(jy, jm)`، `FirstDayOfYearJalali(jy)`، `LastDayOfYearJalali(jy)`.
- مرزهای ماه قمری: `FirstDayOfMonthHijri(hy, hm)`، `LastDayOfMonthHijri(hy, hm)`.
- `GregorianQuarter(dt)`، `GregorianWeekOfYear(dt)` — سه‌ماهه و هفتهٔ سال میلادی.
- `JalaliDayOfYear(jy, jm, jd)` — روز چندم سال شمسی؛ `JalaliFromDayOfYear(jy, dayOfYear)` — تاریخ شمسی از شمارهٔ روز سال.
- `JalaliWeekOfYear(jy, jm, jd)` — شمارهٔ هفتهٔ سال شمسی (هفته‌ها از شنبه شروع می‌شوند و هفتهٔ ۱ شامل ۱ فروردین است).
- `JalaliMonthStartWeekday(jy, jm)` — روز هفتهٔ اولین روز ماه شمسی (شنبه = ۰)؛ مناسب رسم تقویم.
- `NowruzGregorian(jy)` — تاریخ میلادی نوروز (۱ فروردین) سال شمسی.

#### بخش ۱۳ — توابع Null-safe برای Query و فرم

- `ToJalaliNz(v)` — تاریخ میلادی (یا مقدار قابل تبدیل) → رشتهٔ شمسی؛ برای `Null`/خالی/نامعتبر → `Null`.
- `FromJalaliNz(v)` — رشتهٔ شمسی → مقدار `Date` میلادی؛ برای `Null`/خالی/نامعتبر → `Null`.
- `ToHijriNz(v)` — میلادی → رشتهٔ قمری.
- `FromHijriNz(v)` — رشتهٔ قمری → مقدار `Date` میلادی.

این چهار تابع هیچ‌گاه خطا نمی‌دهند و برای استفاده در `SELECT`، `UPDATE` و `ControlSource` طراحی شده‌اند.

#### بخش ۱۴ — آزمون خودکار

- `RunAllTests(Optional quick As Boolean = False) As Boolean` — اجرای مجموعهٔ تست‌ها؛ در صورت موفقیت همهٔ بررسی‌ها `True` برمی‌گرداند. تست‌های خصوصی (`Test_...`) حوزه‌های زیر را پوشش می‌دهند: تاریخ‌های مرجع، API مبتنی بر `Date`، سال‌های کبیسه، سازگاری طول سال، تجزیه، نام‌ها، کلمات، روز هفته، محاسبات، ساعت، اختلاف‌ها، ویژگی‌های تکمیلی، قالب‌بندی، خطاها، آفست قمری، توابع Query و رفت‌وبرگشت‌ها.
- `RunAllTests` (بدون آرگومان یا `quick = False`) بازهٔ کامل ۱۹۰۰ تا ۲۱۰۰ را روزبه‌روز بررسی می‌کند؛ `quick = True` نسخهٔ سریع‌تر است.

#### بخش ۱۵ — مثال‌ها

- `UsageExamples()` — یک Sub عمومی که نمونه‌های تبدیل، اعتبارسنجی، جمع/تفریق، اختلاف، نام‌ها/هفته، قالب‌بندی، Query، آفست و ... را در پنجرهٔ Immediate چاپ می‌کند. برای اجرا: `?UsageExamples` یا `Call UsageExamples`.

---

### ۵.۲ `modDatePicker` — پوشش انتخابگر تاریخ

**حجم:** حدود ۴۸ خط. **پیش‌نیاز:** `frmCal` (و از طریق آن `modCalendarConverter`).

اعلان‌های عمومی:

```vb
Public Const PICK_SELECTED As Long = 0
Public Const PICK_CANCEL As Long = 1
Public Const PICK_ERASE As Long = 2

Public FORMSIGNAL As Long      ' frmCal مقدار می‌دهد: 0 انتخاب، 1 لغو، 2 پاک‌کردن
Public STRDATE As String       ' frmCal مقدار می‌دهد: تاریخ فشرده YYYYMMDD

Public Function PickJalaliDate(ByRef chosen As String, _
                               Optional ByVal initial As String = "") As Long
```

- `PickJalaliDate`:
  1. `FORMSIGNAL = PICK_CANCEL` و `STRDATE = ""` را مقداردهی اولیه می‌کند (تا بستن پنجره با X هم لغو حساب شود).
  2. `frmCal` را با `DoCmd.OpenForm "frmCal", acNormal, , , , acDialog, initial` باز می‌کند و منتظر بسته شدن آن می‌ماند.
  3. اگر `FORMSIGNAL = PICK_SELECTED` و `STRDATE` هشت رقم باشد، `chosen` را به `"YYYY/MM/DD"` تبدیل می‌کند و `PICK_SELECTED` برمی‌گرداند.
  4. اگر `PICK_ERASE` باشد، `PICK_ERASE` برمی‌گرداند؛ در غیر این صورت `PICK_CANCEL`.
- `chosen` در حالت‌های Cancel/Erase مقدار `""` دارد؛ فقط در حالت انتخاب معتبر است.
- اگر بخواهید مقدار انتخاب‌شده را به‌صورت `Date` واقعی ذخیره کنید: `JalaliStrToGregorian(chosen)`.

---

### ۵.۳ `modPersianMapping` — تبدیل کیبورد انگلیسی به فارسی

**حجم:** حدود ۱۸۱ خط.

| تابع | توضیح |
|---|---|
| `EnglishToFarsi(sText)` | روش قدیمی: فقط ۳۳ کلید بدون Shift (`qwertyuiop[]asdfghjkl;'zxcvbnm,./`) را به معادل فارسی تبدیل می‌کند؛ آفست‌ها با `ChrW` ساخته می‌شوند. |
| `EnglishToFarsi2(sText)` | روش کامل: سطح ۱ (بدون Shift) و سطح ۲ (با Shift) چیدمان فارسی استاندارد/ISIRI 9147 را پوشش می‌دهد؛ `Shift+B` → نیم‌فاصله (ZWNJ، `U+200C`). |
| `Farsi(sText)` | نام مستعار ساده برای `EnglishToFarsi2`. |
| `GenerateChrWCode(sText)` | متن ورودی را با `EnglishToFarsi` به فارسی تبدیل و سپس دنباله‌ای مثل `ChrW(1587) & ChrW(1604) & ...` تولید می‌کند تا در کد VBA کپی شود. |
| `FaChr(codePoint)` (Private) | ساخت کاراکتر با `ChrW$` با تبدیل کدهای بالاتر از ۳۲۷۶۷ به مقدار منفی متناظر. |

نکات:

- کاراکترهایی که در چیدمان تعریف نشده‌اند (فاصله، ارقام، برخی نشانه‌ها) بدون تغییر برمی‌گردند.
- `EnglishToFarsi2` حساس به حروف بزرگ/کوچک است (سطح ۲ با حروف بزرگ و نشانه‌های Shift شروع می‌شود)؛ `EnglishToFarsi` ورودی را به حروف کوچک تبدیل می‌کند.
- برای تبدیل زندهٔ متن در فرم، رویداد `txtInput_Change` در `frmPersianKeyboardDemo` از `EnglishToFarsi2`، `EnglishToFarsi` و `GenerateChrWCode` استفاده می‌کند و خروجی‌ها را نمایش می‌دهد.

---

### ۵.۴ `modHolidayEngine` — تعطیلات و آفست قمری

**حجم:** حدود ۲۲۶ خط. **جدول‌ها:** `tblGeneralHolidays`، `tblHolidaysInAGivenYear`، `tblCalendarOffsets`.

ثابت‌های خصوصی نام جدول‌ها:

```vb
Private Const TBL_GENERAL  As String = "tblGeneralHolidays"
Private Const TBL_YEAR     As String = "tblHolidaysInAGivenYear"
Private Const TBL_SETTINGS As String = "tblCalendarOffsets"
```

توابع عمومی:

| تابع | توضیح |
|---|---|
| `CalendarNameShamsi()` | رشتهٔ «شمسی» را از کدهای یونیکد می‌سازد؛ برای تطبیق با ستون `hCalendar`. |
| `CalendarNameGhamari()` | رشتهٔ «قمری» را از کدهای یونیکد می‌سازد؛ برای تطبیق با ستون `hCalendar`. |
| `EnsureCalendarSettings()` | وجود ردیف تنظیمات در `tblCalendarOffsets` را تضمین می‌کند؛ در صورت نبود ردیف، ردیف پیش‌فرض (`OffsetDays=0`، `Note="Default (tabular Hijri)"`) می‌سازد؛ مقدار `OffsetDays` را می‌خواند (اگر خارج از `-3..+3` باشد ۰ می‌گیرد)، `SetHijriOffset` را صدا می‌زند و مقدار نهایی را برمی‌گرداند. در صورت خطا ۰ برمی‌گرداند. |
| `LoadHijriOffset()` | پوشش `EnsureCalendarSettings()`؛ آفست ذخیره‌شده را بارگذاری و برمی‌گرداند. |
| `SaveHijriOffset(days, Optional note = "")` | آفست را اعتبارسنجی (`-3..+3`؛ در غیر این صورت خطای `vbObjectError + 2001`)، در حافظه (`SetHijriOffset`) و در `tblCalendarOffsets` ذخیره می‌کند (در صورت نبود ردیف، ردیف جدید می‌سازد). `note` فقط در صورت طول > ۰ نوشته می‌شود. مقدار `days` را برمی‌گرداند. |
| `HolidayCountForYear(jy)` | تعداد ردیف‌های `tblHolidaysInAGivenYear` در بازهٔ `Hdate` بین `jy*10000+101` و `jy*10000+1231` (یعنی اول فروردین تا ۳۱ اسفند) را با `DCount` برمی‌گرداند. در صورت خطا ۰. |
| `ClearHolidaysForYear(jy)` | همهٔ ردیف‌های تعطیلات سال `jy` را حذف و تعداد حذف‌شده‌ها را برمی‌گرداند. |
| `GenerateHolidaysForYear(jy, Optional clearFirst = True)` | تعطیلات سال `jy` را از `tblGeneralHolidays` تولید می‌کند. اگر `clearFirst = True` باشد ابتدا ردیف‌های همان سال را حذف می‌کند. قواعد «شمسی» مستقیماً (در صورت معتبر بودن تاریخ) درج می‌شوند؛ قواعد «قمری» برای همهٔ سال‌های قمری هم‌پوشان با سال شمسی به تاریخ شمسی تبدیل و فقط اگر داخل بازهٔ سال `jy` باشند درج می‌شوند. روز در ماه‌های کوتاه قمری Clamp می‌شود (مثلاً ۳۰ صفر → ۲۹ صفر). `Hdate` فشردهٔ شمسی، `hType` نوع قاعده، `HDiscription` نام و `hoffset` برای قواعد قمری آفست جاری (برای شمسی ۰) است. تعداد ردیف‌های درج‌شده را برمی‌گرداند و در صورت خطا `-1`. |
| `EnsureHolidaysForYear(jy)` | اگر `HolidayCountForYear(jy) = 0` باشد `GenerateHolidaysForYear(jy)` را صدا می‌زند و در هر صورت تعداد نهایی را برمی‌گرداند. |
| `HolidayNameOn(jy, jm, jd)` | نام تعطیلات (`HDiscription`) را برای تاریخ شمسی مشخص با `DLookup` روی `Hdate` برمی‌گرداند؛ اگر نبود رشتهٔ خالی. |
| `FormatHolidayDate(packed)` | عدد فشردهٔ `Hdate` را به رشتهٔ `"YYYY/MM/DD"` شمسی تبدیل می‌کند (مثلاً `14051016` → `1405/10/16`). |
| `HolidayWeekday(packed)` | نام روز هفتهٔ فارسی را برای `Hdate` برمی‌گرداند. |

نکات عملکردی:

- `GenerateHolidaysForYear` رکوردهای خروجی را با `db.OpenRecordset(TBL_YEAR, dbOpenDynaset)` اضافه می‌کند و قواعد را به ترتیب `hMonth, hDay` می‌خواند؛ ترتیب نهایی ردیف‌ها در جدول لزوماً معادل ترتیب تاریخ نیست (فرم‌ها با `ORDER BY Hdate` نمایش می‌دهند).
- آفست جاری در ابتدای تولید با `GetHijriOffset()` گرفته می‌شود؛ پس قبل از تولید باید `EnsureCalendarSettings()` اجرا شده باشد (یا در همان جلسه `SaveHijriOffset` صدا زده شده باشد).
- `SaveHijriOffset` جداول تعطیلات را خودکار بازسازی نمی‌کند؛ این کار در `frmHol` و پس از ذخیره انجام می‌شود و در کد شما باید پس از تغییر آفست، `GenerateHolidaysForYear(year, True)` را صدا بزنید.
- `tblGeneralHolidays` با نام‌های نامعتبر `hCalendar` یا روز/ماه خارج از بازه نادیده گرفته می‌شود.

---

## ۶) عیب‌یابی و نکات رایج

| مشکل | علت احتمالی و راه‌حل |
|---|---|
| خطای Duplicate Declaration برای `FORMSIGNAL` یا `STRDATE` | این متغیرها قبلاً در ماژول دیگری (مثلاً `myDate` قدیمی) تعریف شده‌اند. تعریف‌های قدیمی را حذف کنید؛ تعریف معتبر در `modDatePicker` است. |
| خطای باز نشدن `frmCal` هنگام صدا زدن `PickJalaliDate` | فرم `frmCal` در فایل وجود ندارد یا نام آن تغییر کرده است؛ نام را برگردانید یا خط `DoCmd.OpenForm "frmCal"` در `modDatePicker` را اصلاح کنید. |
| متن فارسی در Immediate به‌صورت `?` دیده می‌شود | این رفتار طبیعی پنجرهٔ Immediate در برخی نسخه‌های Access است. از `MsgBox`، فرم یا `frmPersianKeyboardDemo` استفاده کنید. |
| فهرست تعطیلات خالی است یا تولید نمی‌شود | جدول‌ها وارد نشده‌اند، `hCalendar` دقیقاً «شمسی»/«قمری» نیست، یا سال هنوز تولید نشده است. `EnsureHolidaysForYear(year)` را اجرا کنید و مقادیر `hCalendar` را با `CalendarNameShamsi()`/`CalendarNameGhamari()` مقایسه کنید. |
| تعطیلات در `frmCal` سبز نمی‌شوند | برای سال و ماه نمایش‌داده‌شده ردیفی در `tblHolidaysInAGivenYear` وجود ندارد. ابتدا در `frmHol` سال را بازسازی کنید یا `EnsureHolidaysForYear` را صدا بزنید. |
| تاریخ قمری یک روز با مرجع محلی اختلاف دارد | تقویم قمری جدولی است؛ آفست `-3..+3` را در `frmHol` یا با `SaveHijriOffset` تنظیم کنید و سپس تعطیلات قمری را بازسازی کنید. |
| بعد از ریست شدن VBA آفست قمری از بین می‌رود | آفست در حافظهٔ ماژول است؛ `EnsureCalendarSettings()` را در شروع برنامه (یا `Form_Load` فرم اصلی) صدا بزنید. |
| `FormatGregorian` در سیستم‌های مختلف خروجی متفاوت می‌دهد | `FormatGregorian` به Locale ویندوز وابسته است؛ از `FormatCalDate(ckGregorian, ...)` استفاده کنید. |
| تاریخ‌های شمسی خارج از بازهٔ `Date` Access | `JalaliToGregorian` خروجی `Date` دارد و به سال‌های ۱۰۰ تا ۹۹۹۹ محدود است؛ برای بازهٔ کامل شمسی از `CalConvert`/`CalToJDN` با خروجی‌های `Long` استفاده کنید. |
| فرم‌های Demo حذف شده‌اند ولی `Usage-Demo` خطا می‌دهد | دکمه‌ها/کدهای `Usage-Demo` که به فرم‌های حذف‌شده ارجاع می‌دهند را حذف یا اصلاح کنید. |
| آزمون کامل کند است | `RunAllTests(True)` نسخهٔ سریع را اجرا می‌کند؛ آزمون کامل روزبه‌روز ۱۹۰۰ تا ۲۱۰۰ را می‌پیماید و چند ثانیه زمان می‌برد. |

---

## ۷) وضعیت نمونهٔ فعلی فایل

- جدول قواعد: `tblGeneralHolidays` با ۲۶ ردیف (۱۰ شمسی + ۱۶ قمری).
- جدول تنظیمات: `tblCalendarOffsets` با یک ردیف؛ `OffsetDays = 0` و یادداشت `Default (tabular Hijri)`.
- جدول تعطیلات تولیدشده: `tblHolidaysInAGivenYear` با ۸۱ ردیف:
  - سال ۱۴۰۴: ۲۸ ردیف
  - سال ۱۴۰۵: ۲۷ ردیف
  - سال ۱۴۰۶: ۲۶ ردیف
- فرم‌ها: ۳ فرم اصلی (`Usage-Demo`، `frmCal`، `frmHol`) و ۵ فرم نمایشی (`frmConvertDemo`، `frmDateMathDemo`، `frmDateInfoDemo`، `frmPersianKeyboardDemo`، `frmPickerDemo`).
- ماژول‌ها: `modCalendarConverter`، `modDatePicker`، `modPersianMapping`، `modHolidayEngine`.
- فرم شروع پیش‌فرض: `Usage-Demo` (از طریق Startup/Display Form فایل تنظیم شده است).

---

**جمع‌بندی:** برای استفادهٔ سریع، `Usage-Demo` را باز کنید تا همهٔ قابلیت‌ها را ببینید؛ برای استفادهٔ برنامه‌نویسی، `modCalendarConverter` را وارد کنید و از `CalConvert`، `FormatCalDate`، `JalaliDateAdd` و `JalaliDateDiff` شروع کنید. برای انتخابگر تاریخ، `modDatePicker` + `frmCal` و برای تعطیلات، `modHolidayEngine` + سه جدول را اضافه کنید.
