# FileForge — محوّل الملفات على جهازك

**حوّل أي ملف لأي صيغة، بدون إنترنت، وبدون رفع أي شيء لأي سيرفر.**

تطبيق يعمل على جهازك ويفتح واجهة في المتصفح على `127.0.0.1` — كل المعالجة داخل جهازك.

---

## التشغيل السريع

### ويندوز (Setup.exe — تثبيت عادي زي أي برنامج)
1. دبل كليك على **`FileForge-Setup.exe`**.
2. التثبيت لمستخدمك بس — **مش محتاج صلاحيات أدمن** ولا UAC.
3. هيعمل اختصار في قائمة ابدأ (واختصار على الديسكتوب لو اخترت)، وبيتسطب في `%LOCALAPPDATA%\Programs\FileForge`، وبيتشال من Settings → Apps عادي.
4. في الآخر بيسألك: لو LibreOffice أو FFmpeg مش موجودين، بيقولك ويقترح ينزّلهم (FFmpeg ينزّله لوحده، LibreOffice بيفتح صفحة التنزيل).
5. أول تشغيل ممكن ياخد 5–10 ثوانٍ (ملف واحد بيتفك في الذاكرة).

- التطبيق غير موقّع رقميًا، فـ Windows SmartScreen هيحذّرك أول مرة: اضغط **More info** → **Run anyway**.
- عايز نسخة من غير تثبيت؟ `FileForge-portable.exe` بيشتغل لوحده من أي فولدر.

### بناء `FileForge-Setup.exe` بنفسك

**الطريقة الأولى — من غير ما يكون عندك ويندوز (GitHub):**
1. اعمل ريبو على GitHub وارفع المشروع.
2. `git tag v1.0.0 && git push origin v1.0.0` (أو من تبويب Actions اضغط Run workflow).
3. استنى 5–10 دقايق، وبعدين نزّل `FileForge-Setup.exe` و`FileForge-portable.exe` من صفحة الـ Release أو من Artifacts في آخر Run.

**الطريقة التانية — على ويندوز عندك:**
1. نزّل [Python 3.10+](https://www.python.org/downloads/) وعلّم على «Add Python to PATH».
2. نزّل [Inno Setup 6](https://jrsoftware.org/isdl.php).
3. دبل كليك على `build\windows\build.bat` واستنى. الناتج: `dist\FileForge.exe` و `build\windows\Output\FileForge-Setup.exe`.

### ماك / لينكس (من المصدر)
```bash
cd FileForge-source
python3 -m venv .venv
source .venv/bin/activate        # ويندوز: .venv\Scripts\activate
pip install -r requirements.txt
python run/run.py
```

---

## الصيغ المدعومة

| العائلة | الصيغ | أمثلة على التحويل |
|---|---|---|
| مستندات | PDF · DOCX · DOC · ODT · RTF · TXT · MD · HTML | PDF↔Word · Word→PDF · TXT→PDF · PDF→صور/نص/HTML |
| جداول | XLSX · XLS · ODS · CSV · TSV | Excel→PDF · Excel→CSV/JSON · CSV→Excel |
| عروض | PPTX · PPT · ODP | PowerPoint→PDF · عرض→صور · عرض→نص |
| صور | JPG · PNG · WebP · BMP · TIFF · GIF · ICO · SVG | أي صيغة لأي صيغة · صور→PDF · SVG→PNG |
| صوت | MP3 · WAV · OGG · FLAC · M4A · AAC · OPUS · WMA | MP3↔WAV · فيديو→MP3 |
| فيديو | MP4 · MKV · AVI · MOV · WebM · FLV · WMV · M4V · MPEG | MP4↔MKV · فيديو→GIF · فيديو→صوت |
| بيانات | JSON · CSV · XLSX · YAML · XML | JSON↔CSV · JSON→Excel · JSON↔YAML/XML |
| أرشيف | ZIP · TAR · GZ · 7Z | ZIP↔TAR↔GZ |

---

## المحرّكات (وكيف تزيد قدرات التطبيق)

التطبيق يستخدم أفضل محرّك متاح، وبيشتغل بالتدريج:

1. **المحرّك الداخلي (مثبّت دائمًا):** PDF، Word، Excel، العروض، الصور، البيانات، الأرشيف.
   يعمل بدون تثبيت أي شيء إضافي.
2. **LibreOffice (مجاني، اختياري لكن مُستحسن):** يفتح لك التحويل المكتبي الكامل مع الحفاظ على التنسيق —
   Word/Excel/PowerPoint → PDF وبين بعضها. نزّله من: <https://www.libreoffice.org/download/download-libreoffice/>
3. **Microsoft Office (ويندوز):** لو عندك Word/Excel/PowerPoint مثبّت، التطبيق يستخدمه تلقائيًا بدل LibreOffice.
4. **FFmpeg (اختياري):** لازم لتحويل الصوت والفيديو. تقدر تنزّله وتثبّته من داخل التطبيق بضغطة زر
   (قسم «المحرّكات»)، أو من <https://ffmpeg.org/download.html>.

> بدون LibreOffice/Office: تحويل المستندات لـ PDF يشتغل بمحرّك مبسّط (النص والتنسيق الأساسي)،
> والتطبيق يخبرك بذلك في نتيجة التحويل.
> بدون FFmpeg: تحويل الصوت/الفيديو ما يشتغل.

---

## خيارات التشغيل (سطر الأوامر)

```
FileForge.exe [--port 8760] [--host 127.0.0.1] [--no-browser]

--port         المنفذ المفضل (لو مشغول يختار اللي بعده تلقائيًا)
--host         0.0.0.0 = تفتح الواجهة لأجهزة الشبكة/الهاتف على نفس الواي فاي
--no-browser   ما يفتحش المتصفح تلقائيًا
```

مثال للاستخدام من الموبايل على نفس الشبكة:
```
FileForge.exe --host 0.0.0.0
```
ثم افتح من الموبايل: `http://IP-جهاز-الكمبيوتر:8760`

---

## الخصوصية

- لا يوجد أي رفع للسيرفرات: التحويل يتم داخل العملية نفسها على جهازك.
- الملفات المؤقتة تُخزَّن في `~/.fileforge/work` وتُحذف تلقائيًا بعد 6 ساعات.
- التطبيق يفتح منفذًا محليًا فقط (127.0.0.1) افتراضيًا.
- الـAPI يرفض أي طلب من موقع آخر (فحص Origin)، وإغلاق التطبيق أو فتح مجلد النتائج يحتاج توكن جلسة يُولَّد مع كل تشغيل.
- حد الرفع الافتراضي 2 GB للملف (يمكن تغييره بـ `FILEFORGE_MAX_UPLOAD_MB`).

---

## حل المشاكل

| المشكلة | الحل |
|---|---|
| المتصفح ما فتحش | افتح `http://127.0.0.1:8760` يدويًا |
| «المنفذ مشغول» | التطبيق يختار منفذًا آخر تلقائيًا — شوف العنوان في نافذة التشغيل |
| تحويل Word→PDF بتنسيق مبسّط | ثبّت LibreOffice وأعد المحاولة |
| الصوت/الفيديو ما يتحوّلش | نزّل FFmpeg من قسم «المحرّكات» في التطبيق |
| ويندوز يمنع التشغيل | اضغط «مزيد من المعلومات» → «تشغيل على أي حال» (التطبيق غير موقّع رقميًا) |

---

# English

**Convert any file to any format — offline, on your own machine.**

## Run

- **Windows:** run `FileForge-Setup.exe`. Per-user install, no admin rights. Start Menu shortcut, optional desktop shortcut, uninstaller in Settings > Apps. It checks for LibreOffice and FFmpeg at the end and offers to download them. `FileForge-portable.exe` runs with no install at all.
- **macOS / Linux (from source):**
  ```bash
  python3 -m venv .venv && source .venv/bin/activate
  pip install -r requirements.txt
  python run/run.py
  ```

## Engines

- **Built-in** (always): PDF, Word, Excel, slides, images, data, archives.
- **LibreOffice** (free, recommended): full-fidelity Office → PDF and Office-to-Office.
- **Microsoft Office** (Windows): used automatically when installed.
- **FFmpeg** (optional): required for audio/video; install from the in-app Engines section.

## CLI

```
run.py [--port 8760] [--host 127.0.0.1] [--no-browser] [--install-ffmpeg]
```

Use `--host 0.0.0.0` to convert from your phone on the same Wi-Fi.

## Build the Windows installer

**Without a Windows machine (GitHub Actions):** push a tag (`git tag v1.0.0 && git push origin v1.0.0`) or run the `Build Windows app` workflow manually. It builds `FileForge-portable.exe` and `FileForge-Setup.exe` and attaches them to the release / the run artifacts.

**On Windows:** install Python 3.10+ and Inno Setup 6, then double-click `build\windows\build.bat`.

Output: `dist\FileForge.exe` (PyInstaller one-file) and `build\windows\Output\FileForge-Setup.exe` (Inno Setup).

The exe is not code-signed, so SmartScreen shows a warning on first run. LibreOffice cannot be bundled (too large); it stays optional and the installer offers to download it.

## Privacy

Nothing is uploaded. Temporary files live in `~/.fileforge/work` and are purged after 6 hours.
The API rejects cross-origin requests (Origin check); shutdown/reveal require a per-run session token. Default upload cap is 2 GB per file (`FILEFORGE_MAX_UPLOAD_MB` overrides).
