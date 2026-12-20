# Code signing policy · سياسة التوقيع

Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by [SignPath Foundation](https://signpath.org).

## What is signed

Only `PowerMeter-Setup.exe`, the installer published on this repository's [releases page](https://github.com/ahmedaboshaqfa/power-meter/releases).
It is built by [GitHub Actions](.github/workflows/build-setup.yml) from the source code in this repository.
The third-party tools it includes (LibreHardwareMonitor, PawnIO, PresentMon) are downloaded from their official releases and checked against pinned SHA-256 hashes ([fetch-deps.ps1](installer-src/fetch-deps.ps1)). They are not modified and keep their own licenses and signatures ([THIRD-PARTY.txt](THIRD-PARTY.txt)).

## Team roles

- Committers and reviewers: [Ahmed Abo Shaqfa](https://github.com/ahmedaboshaqfa)
- Approvers: [Ahmed Abo Shaqfa](https://github.com/ahmedaboshaqfa)

Every release signing request is approved by hand.

## Privacy policy

This program will not transfer any information to other networked systems unless specifically requested by the user or the person installing or operating it, with these exceptions:

- **Update check:** once a day it reads the latest release information from the GitHub API (`api.github.com`). This can be turned off in ⚙ → About. An update is downloaded only when the user agrees.
- **Part detection:** on first run, and when the user asks to detect parts again, it looks up the power use of the screen or laptop model in the public ENERGY STAR data (`data.energystar.gov`). Only the model name is sent.

All readings, costs and reports stay on the user's computer. No personal data, usage data or analytics are sent anywhere.

<div dir="rtl">

## بالعربي

التوقيع ببلاش من [SignPath.io](https://about.signpath.io)، والشهادة من [SignPath Foundation](https://signpath.org).

- **شو بيتوقّع:** بس ملف التثبيت `PowerMeter-Setup.exe` اللي على صفحة الإصدارات. بينبنى على GitHub Actions من الكود اللي بهالمشروع، والبرامج الجاهزة اللي جوّاه بتنزل من صفحاتها الرسمية وبيتأكد من بصمتها.
- **مين بيوافق:** م. أحمد أبو شقفة بيراجع ويوافق على كل توقيع بنفسه.
- **الخصوصية:** البرنامج ما بيبعت إشي لأي مكان، إلا:
  - مرة باليوم بيسأل GitHub إذا في تحديث جديد. بتقدر توقّف هاد من ⚙ ثم «عن البرنامج».
  - أول تشغيل، أو لما تطلب التعرّف على القطع، بيدوّر على سحب موديل الشاشة أو اللابتوب ببيانات ENERGY STAR العامة. بيبعت اسم الموديل بس.

كل القراءات والتكاليف والتقارير بتضل على جهازك.

</div>
