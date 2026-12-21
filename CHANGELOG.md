# تغییرات «داده‌نگر — هستهٔ پاک‌سازی»

## v0.3.1 — ادغام بازبینی مستقل (ChatGPT) با v0.3
از بازبینی مستقل پذیرفته شد
- هویت ردیف بر اساس **موقعیت فیزیکی** است نه برچسب؛ با برچسب‌های تکراری حذف، تکراری‌ها و گزارش‌ها دیگر قاطی نمی‌شوند (ستون «موقعیت ردیف» فقط وقتی برچسب‌ها تکراری باشند اضافه می‌شود)
- عدد دارای `/` (مثل 12/5) دیگر حدسی اعشار نمی‌شود؛ وضعیت «مبهم»
- سخت‌کردن ورودی: سقف تعداد برگه و اجزای zip، نسبت فشرده‌سازی، رد HTML، سقف طول سلول CSV، CSV سخت‌گیر
- خنثی‌سازی تزریق فرمول CSV در همهٔ ستون‌های متنی، حتی با فاصله یا کاراکتر کنترلی ابتدایی
- اندازه‌گیری کیفیت قبل/بعد با تابع جدا (`_measure_quality`)؛ نسبت‌ها در بازهٔ ۰ تا ۱؛ شکست R13 دیگر «اعتبار سلول» را کم نمی‌کند (هشدار سطح ردیف)
- سرعت پردازش ۱۰۰ هزار ردیف از ≈۳۵ به ≈۸ ثانیه
افزوده شد برای یکپارچگی
- رنگ‌آمیزی خروجی، لاگ تبدیل‌ها و Pipeline همه بر اساس موقعیت فیزیکی ردیف کار می‌کنند
- `--lenient-csv` (حالت permissive): در نسخهٔ ۰٫۳٫۱ پیاده‌سازی اولیه داشت؛ در ۰٫۳٫۲ با اعتبارسنجی محافظه‌کارانه جایگزین شد و فقط گیومهٔ بسته‌نشده در EOF را با هشدار ترمیم می‌کند.
- CLI نسخهٔ 0.3.1

## v0.3.0
- Pipeline ذخیره‌شده (JSON نسخه‌دار) با اعتبارسنجی ستون‌ها، نگاشت ستون (`--rename`) و پیش‌نمایش (`preview`)
- خروجی Excel رنگی (تغییرکرده / مشکل‌دار / هشدار / تکراری) با توضیح روی سلول و برگهٔ راهنمای رنگ‌ها
- پیشنهاد گروه‌بندی نام‌ها (`suggest`): نام شهرها و املای مشابه؛ فقط پیشنهاد، بدون اعمال خودکار

## v0.2.0
- رفع چهار خطر بحرانی: تزریق فرمول، حذف صفر ابتدایی، فرمول بدون مقدار محاسبه‌شده، تکثیر ردیف در Join
- بازهٔ مجاز عدد/تاریخ، ردیف ناهمخوان CSV، قرارداد JSON برای CLI، ذخیرهٔ تنظیمات


## v0.3.2 — stabilization
- Replaced permissive `csv.reader(strict=False)` behavior with conservative CSV quote validation. Only a single unterminated quoted field at EOF is auto-closed, and the repair is always reported with physical line context; other malformed quote placement is rejected. Strict remains the default.
- Added quality-counter invariants before ratio calculation; removed silent ratio clamping.
- Clarified that quality aggregation is separate while cell classification intentionally shares `clean_cell`.
- Product name: داده‌نگر (Dadenegar); Python package/module identity remains `datanegar_core`.
