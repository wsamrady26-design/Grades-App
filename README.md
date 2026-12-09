# برنامج رصد المتوسطات

يحتوي هذا المشروع على كود البرنامج وإعدادات بناء نسخة Windows بصيغة EXE ثم إنشاء ملف تثبيت باستخدام Inno Setup.

## محتويات المشروع

- `excel_average.py`: كود البرنامج الأصلي.
- `.github/workflows/build.yml`: بناء تلقائي على GitHub Actions.
- `setup_script.iss`: إعدادات إنشاء ملف التثبيت واختصار سطح المكتب.

## رفع المشروع إلى GitHub

1. أنشئ مستودعًا جديدًا على GitHub.
2. فك ضغط `Grades_App_Project.zip` على جهازك.
3. ارفع جميع الملفات والمجلدات إلى المستودع، مع الحفاظ على مجلد `.github/workflows/`.
4. تأكد أن الفرع اسمه `main` أو `master`.
5. من تبويب **Actions** شغّل سير العمل **Build Windows Installer** عبر **Run workflow**، أو ادفع Commit جديدًا إلى الفرع.
6. بعد نجاح التنفيذ، افتح تشغيل Workflow ثم قسم **Artifacts** وحمّل `Grades-App-Windows-Installer`.

## البناء محليًا (اختياري)

يتطلب Python على Windows:

```powershell
python -m pip install openpyxl pyinstaller
pyinstaller --noconfirm --clean --onefile --windowed --name excel_average excel_average.py
```

ثم ثبّت Inno Setup 6 وافتح `setup_script.iss` أو شغّل مترجم Inno Setup عليه. سيظهر ملف التثبيت داخل مجلد `Output`.

## ملاحظات

- البرنامج يطلب من المستخدم اختيار ملف Excel عند التشغيل؛ ملف Excel المستخدم للبيانات ليس مضمّنًا داخل ملف التثبيت.
- يعتمد البرنامج على `openpyxl`، ويتم تضمينها ضمن ملف EXE بواسطة PyInstaller.
- ملف التثبيت النهائي يُنشر كـ **Artifact** في GitHub Actions، وليس تلقائيًا كـ GitHub Release.
