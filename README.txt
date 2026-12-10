نسخهٔ ۴ برنامهٔ جست‌وجوی qavanin.ir

این نسخه پس از تشخیص صفحهٔ امنیتی «Transferring to the website...»، جست‌وجو را با Chromium اجرا می‌کند تا جاوااسکریپت و کوکی‌های لازم فرصت اجرا داشته باشند.

فایل‌های داخل بسته:
- app.py: جایگزین فایل هم‌نام در ریشهٔ مخزن برنامه شود.
- templates/index.html: جایگزین فایل هم‌نام در پوشهٔ templates شود.
- requirements-playwright.txt: خط وابستگی Playwright را نشان می‌دهد؛ خط آن را به requirements.txt موجود مخزن اضافه کنید. فایل requirements.txt فعلی را با فایل این بسته جایگزین نکنید.

تنظیم Render:
1) در requirements.txt موجود، این وابستگی را اضافه کنید:
   playwright>=1.45,<2
2) به انتهای Build Command فعلی Render اضافه کنید:
   && python -m playwright install chromium --with-deps
   نمونه، اگر Build Command فعلی «pip install -r requirements.txt» است:
   pip install -r requirements.txt && python -m playwright install chromium --with-deps
3) app.py و templates/index.html را Commit کنید تا Render نسخهٔ جدید را مستقر کند.

در لاگ پس از راه‌اندازی باید APP BUILD 2026-12-10-qavanin-site-filters-4 دیده شود. سپس /api/qavanin/diagnostic را باز کنید. در صورت عبور Chromium از صفحهٔ امنیتی، پاسخ باید عنوان صفحه، تعداد نتیجه‌ها و چند عنوان نمونه داشته باشد. اگر شبکه یا سیاست آروان‌کلاد مرورگر سرور را هم مسدود کند، تشخیص جدید متن خطای مرورگر را نشان می‌دهد؛ در این حالت جست‌وجوی سرور Render از نظر فنی قابل تکمیل نیست و باید جست‌وجو از مرورگر کاربر انجام شود.

این بسته شامل app.py، templates/index.html و همین راهنمای نصب است؛ وابستگی Playwright باید به requirements.txt موجود افزوده شود.
