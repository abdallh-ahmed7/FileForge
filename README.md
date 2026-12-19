# FileForge — محوّل الملفات على جهازك

**حوّل أي ملف لأي صيغة، بدون إنترنت، وبدون رفع أي شيء لأي سيرفر.**

تطبيق يعمل على جهازك ويفتح واجهة في المتصفح على `127.0.0.1` — كل المعالجة داخل جهازك.

---

## التشغيل السريع

### ويندوز (بدون تثبيت أي شيء — نسخة محمولة)
1. فك ضغط `FileForge-Windows.zip` في أي مكان (مثلاً `C:\FileForge`).
2. دوس دبل كليك على **`Start FileForge.bat`**.
3. المتصفح هيفتح على الواجهة تلقائيًا. لو ما فتحش، روح على `http://127.0.0.1:8760`.

- **لإيقاف التطبيق:** من زر «إيقاف التطبيق» في آخر الصفحة، أو دبل كليك على `Stop FileForge.bat`.
- **لو حصلت مشكلة:** شغّل `Start FileForge (console).bat` — هيعرض رسائل الخطأ في نافذة سوداء.
- أول تشغيل ممكن ياخد 5–10 ثوانٍ.
- التطبيق غير موقّع رقميًا، فممكن Windows SmartScreen يحذّرك: اضغط «More info» → «Run anyway».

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

- **Windows:** unzip `FileForge-Windows.zip`, run `FileForge.exe`. The UI opens at `http://127.0.0.1:8760`.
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
run.py [--port 8760] [--host 127.0.0.1] [--no-browser]
```

Use `--host 0.0.0.0` to convert from your phone on the same Wi-Fi.

## Privacy

Nothing is uploaded. Temporary files live in `~/.fileforge/work` and are purged after 6 hours.
