# عدّاد الكهرباء · Power Meter

<div dir="rtl">

برنامج ويندوز صغير بيحسب كم واط بيسحب جهازك، وكم بيكلّفك كهربا.

<img src="docs/img/meter-ar.png" width="300" alt="نافذة العدّاد بالعربي">

**شو بيعمل**
- السحب بالواط والتكلفة والحرارة، لحظة بلحظة.
- ملخص يومي وشهري مع مقارنة بالشهر الماضي وتصدير PDF.
- تنبيهات لما توصل لحد معيّن.
- عدّاد فوق الألعاب: FPS والواط والحرارة وتكلفة اللعب.
- شريط صغير فوق الشاشة، ووضع توفير بكبسة.
- خيارات للابتوب: الشحن وصحة البطارية.
- عربي وإنجليزي.

**التثبيت:** نزّل `PowerMeter-Setup.exe` من صفحة [Releases](../../releases) وشغّله. بيطلب صلاحية أدمن لقراءة حرارة المعالج. الملف مش موقّع رقمياً، فممكن الويندوز يعرض تحذير.

**الدقة:** سحب المعالج وكرت NVIDIA من حسّاساتهم. باقي القطع وخسارة الباور سبلاي تقدير بتقدر تعدّله.

**الخصوصية:** سجلاتك بتضل على جهازك. البرنامج بيتصل بالإنترنت بس وقت اكتشاف القطع، وبيبعت موديل الشاشة أو اللابتوب لبيانات ENERGY STAR العامة.

</div>

---

A small Windows app that shows how much power your PC draws and what it costs.

<img src="docs/img/meter-en.png" width="300" alt="The meter window in English">

**Features**
- Live watts, cost and temperatures
- Daily and monthly summary, last-month comparison, PDF export
- Alerts when you pass a limit
- Game overlay: FPS, watts, temperatures and the cost of the session
- Desktop bar and a one-click saving mode
- Laptop options: charging and battery health
- Arabic and English

**Install:** download `PowerMeter-Setup.exe` from [Releases](../../releases) and run it. It needs admin rights to read the CPU temperature. The file is not code-signed, so Windows may show a warning.

**Accuracy:** CPU and NVIDIA GPU power come from their sensors. Other parts and power supply loss are estimates you can edit.

**Privacy:** your logs stay on your PC. The app goes online only when it detects parts, and sends the screen or laptop model to the public ENERGY STAR data.

**Build:** put LibreHardwareMonitor in `LHM\`, `PawnIO_setup.exe` in `PawnIO\` and `PresentMon.exe` in `PresentMon\` (links in [THIRD-PARTY.txt](THIRD-PARTY.txt)), then run `installer-src\build.ps1`.

---

© 2026 م. أحمد أبو شقفة · Eng. Ahmed Abo Shaqfa · 0597192134
جميع الحقوق محفوظة · All rights reserved ([LICENSE](LICENSE))