param([switch]$Tray, [string]$DataDir)
# البرنامج بمجلد محمي (Program Files) والبيانات (السجلات والإعدادات) بمجلد المستخدم
$AppDir = $PSScriptRoot
if (-not $DataDir) { $DataDir = $PSScriptRoot }
# ================== الإعدادات ==================
$DefaultPrice = 30        # سعر الكيلو الافتراضي (بيتعدّل من النافذة وبينحفظ بـ settings.json)
$CsvCurrency  = "شيكل"    # اسم العملة بملفات السجل (ثابت بكل اللغات)
$DefaultRest  = 30        # باقي الجهاز: اللوحة والرامات والهاردات والمراوح وخسارة الباور سبلاي
# القطع اللي إلها سحب ثابت (الشاشة، راوتر، سماعات...) بتنضاف وبتتعدّل من النافذة
# ===============================================

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
$inv = [Globalization.CultureInfo]::InvariantCulture

# ---------- اللغة ----------
# النص الأصلي عربي، و L بترجع ترجمته إذا اللغة إنجليزي. ملفات الـ CSV وأسماء القطع المحفوظة بتضل عربي دايماً
$script:Lang = "ar"
try {
    $sj0 = Join-Path $DataDir "settings.json"; $st0 = ""
    foreach ($sf0 in $sj0, "$sj0.bak") { if (Test-Path -LiteralPath $sf0) { $st0 = [IO.File]::ReadAllText($sf0); if ($st0.TrimStart([char]0xFEFF).TrimStart().StartsWith('{')) { break } } }
    if ($st0 -match '"Lang"\s*:\s*"en"') { $script:Lang = "en" }
} catch {}
$IsRtl = $script:Lang -ne "en"
$RtlFlag = if ($IsRtl) { "Yes" } else { "No" }
$EnText = New-Object 'System.Collections.Generic.Dictionary[string,string]'
if (-not $IsRtl) {
    foreach ($ln in (@'
شيكل => ILS
عدّاد الكهرباء => Power Meter
عداد الكهرباء => Power Meter
العدّاد شغّال أصلاً. تلاقيه جنب الساعة تحت. => Power Meter is already running. Look for it next to the clock.
ما قدرت أشغّل وضع التوفير على هاد الجهاز => Couldn't turn on saving mode on this device
نزل سطوع الشاشة، بس الويندوز ما قبل وضع التوفير => Screen dimmed, but Windows refused saving mode
وضع التوفير شغّال. سطوع الشاشة ضل زي ما هو => Saving mode is on. Brightness was not changed
وضع التوفير شغّال. اكبس كمان مرة ليرجع كل إشي => Saving mode is on. Click again to restore
ما قدرت أرجّع سطوع الشاشة. اكبس كمان مرة => Couldn't restore the brightness. Click again
ما قدرت أوصل للشاشة. ارفع سطوعها من أزرارها => Couldn't reach the screen. Use its own buttons
رجع كل إشي زي ما كان => Everything is back to how it was
وضع التوفير => Saving mode
رجع أداء الجهاز للعبة، بس ما قدرت أرجّع سطوع الشاشة. اكبس وضع التوفير كمان مرة. => Performance is back for your game, but the screen brightness couldn't be restored. Click saving mode again.
انطفى وضع التوفير لأنك فتحت لعبة => Saving mode turned off because you opened a game
خلصت معايرة اللابتوب => Laptop calibration finished
الشاشة وباقي القطع بتسحب حوالي {0:N0} واط على جهازك. بتقدر ترجّع الشاحن. => The screen and other parts draw about {0:N0} W on your laptop. You can plug the charger back in.
الملخص اليومي.html => Daily summary.html
الملخص اليومي.pdf => Daily summary.pdf
الملخص اليومي {0}.pdf => Daily summary {0}.pdf
الملخص اليومي => Daily summary
يناير => January
فبراير => February
مارس => March
أبريل => April
مايو => May
يونيو => June
يوليو => July
أغسطس => August
سبتمبر => September
أكتوبر => October
نوفمبر => November
ديسمبر => December
الأحد => Sunday
الاثنين => Monday
الثلاثاء => Tuesday
الأربعاء => Wednesday
الخميس => Thursday
الجمعة => Friday
السبت => Saturday
ص => AM
م => PM
مقارنة مع الشهر الماضي => Compared with last month
من 1 لـ {0} بكل شهر => Day 1 to {0} of each month
لسا ما في بيانات لشهر {0}. المقارنة بتطلع لما يصير في شهر كامل محسوب. => No data for {0} yet. The comparison appears once there is a full month on record.
التكلفة => Cost
أكثر بـ {0} {1} => {0} {1} more
أقل بـ {0} {1} => {0} {1} less
الاستهلاك (كيلوواط) => Energy (kWh)
التشغيل (ساعة:دقيقة) => Time on (h:mm)
متوسط السحب (واط) => Average draw (W)
أيام اشتغل فيها الجهاز => Days the PC was on
{0} (لحد اليوم) => {0} (so far)
{0} (نفس الفترة) => {0} (same period)
الفرق => Difference
شهر {0} كامل => All of {0}
توقع شهر {0} كامل => Forecast for all of {0}
إذا ضل الاستخدام بنفس المعدل => If usage stays at the same rate
كيلوواط => kWh
ساعة تشغيل => hours on
واط متوسط => W average
اليوم => Today
يوم الأسبوع => Day
آخر 7 أيام => Last 7 days
آخر 10 أيام => Last 10 days
هاد الشهر => This month
الأعلى => Highest
{0} يوم => {0} days
التاريخ => Date
مجموع الشهر => Month total
لسا ما في أيام محسوبة. => No days recorded yet.
آخر تحديث => Updated
سعر الكيلو => Price per kWh
طباعة => Print
التكلفة محسوبة بسعر الكيلو وقت الاستهلاك. الأرقام الكاملة بملف «الملخص اليومي.csv». => Costs use the price per kWh at the time of use. The full numbers are in the file «الملخص اليومي.csv».
ما قدرت أجهّز الملخص => Couldn't prepare the summary
ما لقيت Edge. اطبع الصفحة PDF من المتصفح (Ctrl+P) => Edge not found. Print to PDF from the browser (Ctrl+P)
ما زبط التصدير. افتح الملخص واطبعه PDF (Ctrl+P) => Export failed. Open the summary and print it (Ctrl+P)
تكلفة اليوم فوق الحد ({0} {1}) => Today's cost is over the limit ({0} {1})
تكلفة اليوم => Today's cost
استهلاك اليوم  {0} كيلوواط => Today's energy  {0} kWh
السحب الآن => Power now
من البطارية، باقي{0} => On battery,{0} left
للشحن حوالي {0:N0} واط، وصل{1} => Charging ~{0:N0} W, now{1}
منها {0:N0} واط للشحن، البطارية{1} => {0:N0} W charging, battery{1}
عالشاحن، البطارية{0} => Plugged in, battery{0}
قطع => Parts
واط => W
معالج => CPU
كرت => GPU
باقي => Other
الحرارة => Temperature
كرت °{0:N0} => GPU {0:N0}°
معالج °{0:N0} => CPU {0:N0}°
معالج — => CPU —
هالتشغيلة ({0}س {1}د) => Session ({0}h {1}m)
التكلفة اليومية => Daily cost
{0} {1}    {2} كيلوواط => {0} {1}    {2} kWh
ما في قراءات => No readings
ما قدرت أحفظ. سكّر ملفات السجل من الإكسل. => Couldn't save. Close the log files in Excel.
آخر حفظ {0} => Last saved {0}
إخفاء العدّاد (بيضل يحسب) => Hide the meter (it keeps counting)
تعديل => Edit
تعديل القطع => Edit parts
حفظ => Save
إلغاء => Cancel
صار سعر الكيلو {0} {1}، وبينحسب من هلأ => Price is now {0} {1} per kWh, from this moment on
فتح الملخص اليومي => Open daily summary
تصدير PDF => Export PDF
انحفظ الملخص PDF بمجلد البرنامج => PDF summary saved in the app folder
ما في قطع. ضيف قطعة من تحت. => No parts. Add one below.
حذف => Delete
القطع اللي بتنحسب => Counted parts
كل قطعة إلها سحب ثابت بالواط. بتنضاف للمجموع وللتكلفة من وقت الحفظ. => Each part has a fixed draw in watts. It is added to the total and the cost once you save.
قطعة جديدة => New part
إضافة => Add
اكتب اسم القطعة أول. => Enter the part name first.
سحب إضافي غير محسوب فوق => Extra draw not listed above
كفاءة الشاحن => Charger efficiency
كفاءة الباور سبلاي => Power supply efficiency
الكفاءة عم تنحسب حسب الحمل. بتغيّرها من الإعدادات، الباور سبلاي => Efficiency follows the load. Change it in Settings, Power supply
اكتشاف تلقائي => Auto-detect
لقيت {0} قطع{1}{2}. راجع واكبس حفظ. => Found {0} parts{1}{2}. Review, then Save.
لابتوب => Laptop
، {0} من الإنترنت => , {0} from the web
، بدون إنترنت => , offline
ما قدرت أكتشف القطع. => Couldn't detect the parts.
انحفظت القطع: {0:N0} واط ثابت فوق المعالج والكرت => Parts saved: {0:N0} W on top of the CPU and GPU
تجاوزت حد اليوم => You passed today's limit
تكلفة اليوم وصلت {0} {1}، والحد اللي حاطّه {2} {1}. => Today's cost reached {0} {1}. Your limit is {2} {1}.
تجاوزت حد الشهر => You passed this month's limit
تكلفة هاد الشهر وصلت {0} {1}، والحد اللي حاطّه {2} {1}. => This month's cost reached {0} {1}. Your limit is {2} {1}.
السحب عالي => High power draw
الجهاز بيسحب {0:N0} واط من أكتر من دقيقة، والحد {1:N0} واط. => The PC has drawn {0:N0} W for over a minute. Your limit is {1:N0} W.
البطارية وصلت {0:N0}% => Battery reached {0:N0}%
افصل الشاحن هلأ، الشحن الدائم لـ 100% بيقصّر عمر البطارية. => Unplug the charger now. Always charging to 100% shortens battery life.
التنبيهات => Alerts
بيطلعلك إشعار جنب الساعة لما توصل للحد. إشعار اليوم والشهر بيطلع مرة وحدة بس. => You get a notification when a limit is reached. The daily and monthly ones appear only once.
تكلفة اليوم توصل => Today's cost hits
تكلفة الشهر توصل => Month's cost hits
السحب يضل فوق => Draw stays above
واط لدقيقة => W for 1 min
الشحن يوصل (لابتوب) => Battery charge hits
جرّب الإشعار => Test notification
تجربة إشعار => Test notification
هيك بيطلعلك التنبيه لما توصل للحد. => This is how an alert looks when you reach a limit.
هيك بتطلع إشعارات العدّاد. => This is how Power Meter notifications look.
انحفظت التنبيهات => Alerts saved
تكبير العدّاد => Expand the meter
تصغير العدّاد => Shrink the meter
عدّاد الكهرباء: {0:N0} واط\nاليوم {1} {2} => Power Meter: {0:N0} W\nToday {1} {2}
إظهار العدّاد => Show the meter
تصدير الملخص PDF => Export summary as PDF
فتح سجل التشغيلات => Open the session log
إيقاف العدّاد => Stop the meter
العدّاد بيضل يحسب. دبل كليك عالأيقونة لترجعه. => The meter keeps counting. Double-click the icon to bring it back.
FPS (الفريمات) => FPS
السحب (واط) => Power draw (W)
حرارة الكرت => GPU temperature
استخدام الكرت => GPU usage
حرارة المعالج => CPU temperature
وقت اللعب => Play time
تكلفة اللعب => Game cost
الساعة => Clock
حمل الكرت => GPU load
تخصيص عدّاد اللعب => Customize game overlay
شو بدك يطلع فوق اللعبة => What to show over the game
الشفافية => Opacity
100% يعني مش شفاف أبداً => 100% means not transparent at all
بدون خلفية (الأرقام بس، بحدود سودا) => No background (numbers only, black outline)
ألوان تحذير (الواط والحرارة لما يعلوا) => Warning colors (high watts and temperatures)
الحجم => Size
صغير => Small
عادي => Normal
كبير => Large
المكان => Position
فوق يسار => Top left
فوق يمين => Top right
تحت يسار => Bottom left
تحت يمين => Bottom right
المعاينة ظاهرة على شاشتك هلأ، وأي تغيير بيبيّن فوراً. => The preview is on your screen now and updates live.
خلصت جلسة اللعب => Game session ended
{0}: {1} ساعة، كلّفت {2} {3} => {0}: {1} hours, cost {2} {3}
عدّاد فوق الألعاب => Game overlay
مكانه فوق اللعبة => Overlay position
تخصيص عدّاد اللعب... => Customize game overlay...
الإعدادات => Settings
سعر الكيلو... => Price per kWh...
قطع الجهاز... => PC parts...
التنبيهات... => Alerts...
عدّاد مصغّر => Compact meter
فتح مجلد البرنامج => Open the app folder
اسحبه لأي مكان. دبل كليك بيفتح العدّاد، وكليك يمين للإعدادات. الورقة بتشغّل وضع التوفير وبتطفيه. => Drag it anywhere. Double-click opens the meter, right-click opens settings. The leaf turns saving mode on and off.
شريط فوق الشاشة => Desktop bar
نوع الجهاز => Device type
كمبيوتر مكتبي => Desktop PC
السحب حسب سطوع الشاشة => Adjust draw to screen brightness
السحب حسب سطوع الشاشة، هلأ {0:N0}% => Adjust draw to screen brightness, now {0:N0}%
السحب حسب سطوع الشاشة (ما انقرأ) => Adjust draw to screen brightness (not readable)
مش عارف => Not sure
الكفاءة هلأ ثابتة على {0:N0}%. اكتب القدرة واختار الشهادة لتصير حسب الحمل. => Efficiency is fixed at {0:N0}% now. Enter the wattage and rating to make it follow the load.
قطع الجهاز هلأ بتاخد {0:N0} واط، والكفاءة {1:N0}%. يعني بيضيع بالباور سبلاي حوالي {2:N0} واط. => The parts draw {0:N0} W now at {1:N0}% efficiency, so about {2:N0} W is lost in the power supply.
الباور سبلاي => Power supply
الباور سبلاي... => Power supply...
قدرته => Wattage
الشهادة => 80+ rating
التنتين مكتوبين على ستيكر الباور سبلاي أو على كرتونته. إذا مش عارفهم خليهم زي ما هم. => Both are printed on the power supply's sticker or box. If you don't know them, leave them as they are.
صارت كفاءة الباور سبلاي حسب الحمل => Power supply efficiency now follows the load
كفاءة الباور سبلاي ثابتة => Power supply efficiency is fixed
ما لقيت بطارية على هاد الجهاز، فما في معايرة. => No battery found on this device, so there is nothing to calibrate.
المعايرة جاهزة: الشاشة وباقي القطع بتسحب حوالي {0:N0} واط. بتتحسّن لحالها كل ما تشتغل عالبطارية. => Calibrated: the screen and other parts draw about {0:N0} W. It keeps improving whenever you run on battery.
عم يتعاير هلأ. ضايل حوالي {0} دقايق عالبطارية. => Calibrating now. About {0} more minutes on battery.
لسا ما تعاير. شيل الشاحن حوالي {0} دقايق واشتغل عادي، والعدّاد بيتعاير لحاله. => Not calibrated yet. Unplug the charger for about {0} minutes and work as usual. It calibrates itself.
شاحن اللابتوب => Laptop charger
شاحن اللابتوب... => Laptop charger...
قدرة الشاحن => Charger wattage
مكتوبة على الشاحن (W). إذا مش مكتوبة، اضرب الفولت بالأمبير جنب كلمة Output. إذا مش عارفها خليها 0. => Printed on the charger (W). If it isn't, multiply the volts by the amps next to Output. If you don't know it, leave 0.
المعايرة من البطارية => Battery calibration
عاير من جديد => Calibrate again
صحة البطارية => Battery health
صحة البطارية: {0:N0}% => Battery health: {0:N0}%
صحة البطارية: غير معروفة => Battery health: unknown
البطارية هلأ بتشحن لحد {0} واط ساعة، وهي جديدة كانت {1} واط ساعة. يعني ضايل من سعتها {2:N0}%. => The battery now charges to {0} Wh. When new it held {1} Wh, so {2:N0}% of its capacity is left.
الويندوز ما بيعطي سعة البطارية على هاد الجهاز. => Windows doesn't report the battery capacity on this device.
تعرّفت على قطع جهازك لحالي. شوفها من تعديل القطع => Your parts were detected. See them in Edit parts
شاشة اللابتوب => Laptop screen
شاشة خارجية => External screen
الشاشة => Screen
شاشة => Screen
اللوحة الأم => Motherboard
رامات => RAM
هارد => Drive
المعالج (تقديري) => CPU (estimate)
باقي اللابتوب (من الإنترنت) => Rest of the laptop (from the web)
واي فاي وباقي اللابتوب => Wi-Fi and rest of the laptop
مراوح وتبريد => Fans and cooling
ماوس وكيبورد => Mouse and keyboard
عن البرنامج => About
م. أحمد أبو شقفة => Eng. Ahmed Abo Shaqfa
انقطاعات الكهرباء => Power cuts
آخر 30 يوم: {0} انقطاع، مجموعها {1} (ساعة:دقيقة) => Last 30 days: {0} cuts, {1} (h:mm) in total
انقطعت => Went off
رجع الجهاز => PC back on
المدة (ساعة:دقيقة) => Duration (h:mm)
القراءات محفوظة لحد آخر 10 ثواني قبل كل انقطاع. => Readings are saved up to 10 seconds before each cut.
انقطعت الكهربا => Power cut
الجهاز طفى فجأة الساعة {0} ورجع الساعة {1}. القراءات محفوظة لحد آخر 10 ثواني قبل الانقطاع، والعدّاد كمّل عادي. => The PC shut off suddenly at {0} and came back at {1}. Readings were saved up to 10 seconds before the cut, and the meter carried on.
ملف من السجل خرب وقت الانقطاع، ورجّعته من النسخة الاحتياطية. => A log file was damaged by the cut and was restored from the backup.
رجّعت السجل => Log restored
الكهربا انقطعت {0} ورجعت {1}، والعدّاد كمّل => Power went off at {0}, back at {1}; the meter carried on
الجهاز رجع بسرعة، فكمّلت «هالتشغيلة» من وين وقفت. => The PC came back quickly, so "This session" carried on where it stopped.
المعالج: {0} => CPU: {0}
الكرت: {0} => Graphics: {0}
{0}، من {1} => {0}, from {1}
عدّاد الويندوز => the Windows counter
حسّاس المعالج => the CPU sensor
درايفر NVIDIA => the NVIDIA driver
حسّاس الكرت => the card sensor
{0}، تقديري (من قطع الجهاز) => {0}, estimated (PC parts)
ما انقرأ => no reading
كرت المعالج المدمج => integrated graphics
الشاحن انفصل => Charger unplugged
الجهاز عالبطارية، فوقف حساب الكهربا لحد ما ترجع تشبك الشاحن. => Running on battery, so electricity is not counted until you plug the charger back in.
الشاحن رجع => Charger plugged in
رجع حساب الكهربا. => Electricity counting has resumed.
التحديثات => Updates
البحث عن تحديث => Check for updates
عم يبحث عن تحديث... => Checking for updates...
افحص عن تحديثات كل يوم => Check for updates every day
في إصدار جديد {0} ({1:N1} MB). بدك تنزّله وتثبّته هلأ؟ => Version {0} is available ({1:N1} MB). Download and install it now?
العدّاد بيسكّر شوي وبيرجع لحاله، وبتقدر تختار تخلي تقاريرك أو تحذفها. => The meter closes briefly and comes back by itself. You can keep or delete your reports.
تثبيت التحديث {0}... => Install update {0}...
تثبيت التحديث => Install update
في تحديث جديد {0} => Update {0} is available
من الإعدادات ⚙ اختار «تثبيت التحديث». => Under ⚙, choose "Install update".
ما قدرت أوصل لـ GitHub. تأكد من الإنترنت. => Couldn't reach GitHub. Check your internet connection.
عندك آخر إصدار ({0}). => You have the latest version ({0}).
عم ينزل التحديث... => Downloading the update...
ما زبط تنزيل التحديث. جرّب كمان شوي. => The update didn't download. Try again in a while.
جميع الحقوق محفوظة => All rights reserved
مفتوح المصدر برخصة MIT => Open source under the MIT license
الجوال: {0} => Phone: {0}
الإصدار {0} => Version {0}
بيستعمل LibreHardwareMonitor و PresentMon و PawnIO، وحقوقهم لأصحابهم. => Uses LibreHardwareMonitor, PresentMon and PawnIO, which belong to their owners.
إغلاق => Close
'@).Split("`n")) { $ix = $ln.IndexOf(" => "); if ($ix -gt 0) { $EnText[$ln.Substring(0, $ix)] = $ln.Substring($ix + 4).TrimEnd("`r").Replace('\n', "`n") } }
}
function L([string]$ar) { if ($IsRtl) { return $ar }; $en = ""; if ($EnText.TryGetValue($ar.Replace("`n", '\n'), [ref]$en)) { $en } else { $ar } }
# اسم القطعة للعرض: "شاشة Philips 27" بتصير "Screen Philips 27"
function Get-PartLabel([string]$nm) {
    if ($IsRtl) { return $nm }
    $full = L $nm; if ($full -ne $nm) { return $full }
    $sp = $nm.IndexOf(' '); if ($sp -le 0) { return $nm }
    $hd = $nm.Substring(0, $sp); (L $hd) + $nm.Substring($sp)
}
$Currency = L $CsvCurrency
# صاحب البرنامج والحقوق
$AppVersion = "1.2.1"; $OwnerName = L "م. أحمد أبو شقفة"; $OwnerPhone = "0597192134"; $OwnerYear = "2026"

# نسخة وحدة بس من البرنامج حتى ما ينحسب الاستهلاك مرتين
$created = $false
$mutex = New-Object System.Threading.Mutex($true, "Local\ElectricityPowerMeter", [ref]$created)
if (-not $created) {
    if (-not $Tray) { [System.Windows.Forms.MessageBox]::Show((L "العدّاد شغّال أصلاً. تلاقيه جنب الساعة تحت."), (L "عدّاد الكهرباء")) | Out-Null }
    exit
}

try {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class PMNative {
    [DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
    [DllImport("user32.dll")] public static extern bool ReleaseCapture();
    [DllImport("user32.dll")] public static extern bool DestroyIcon(IntPtr hIcon);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
}
"@
} catch {}

$Dir          = $DataDir
if (-not (Test-Path -LiteralPath $Dir)) { New-Item -ItemType Directory $Dir -Force | Out-Null }
$LogPath      = Join-Path $Dir "سجل الكهرباء.csv"
$DailyPath    = Join-Path $Dir "الملخص اليومي.csv"
$SettingsPath = Join-Path $Dir "settings.json"
$ShowFlag     = Join-Path $Dir "show.flag"   # ملف إشارة: لما ينعمل، النافذة بتطلع
$Header       = "وقت التشغيل,آخر قياس (وقت الإطفاء),ساعات القياس,متوسط السحب (واط),البروسيسور (kWh),كرت الشاشة (kWh),الشاشة والقطع المضافة (kWh),باقي الجهاز (kWh),المجموع (kWh),التكلفة ($CsvCurrency)"
$DailyHeader  = "التاريخ,اليوم,ساعات التشغيل,متوسط السحب (واط),الاستهلاك (kWh),التكلفة ($CsvCurrency)"
$DayNames     = "الأحد", "الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت"
$Utf8Bom      = New-Object Text.UTF8Encoding($true)

# ---------- حفظ آمن: انقطاع الكهربا وقت الكتابة ما بيخرب السجل ----------
# بنكتب على ملف مؤقت وبنتأكد إنه نزل على الهارد، وبعدين بنبدّله مكان القديم.
# النسخة اللي قبلها بتضل .bak، فبأي لحظة بتنقطع الكهربا بيضل عنا نسخة سليمة.
function Write-SafeFile([string]$path, [string]$text) {
    $tmp = "$path.tmp"
    try {
        $fs = New-Object IO.FileStream($tmp, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None, 4096, [IO.FileOptions]::WriteThrough)
        try {
            $pre = $Utf8Bom.GetPreamble(); $fs.Write($pre, 0, $pre.Length)
            $bytes = $Utf8Bom.GetBytes($text); $fs.Write($bytes, 0, $bytes.Length); $fs.Flush($true)
        } finally { $fs.Dispose() }
        if ([IO.File]::Exists($path)) { [IO.File]::Replace($tmp, $path, "$path.bak", $true) } else { [IO.File]::Move($tmp, $path) }
        $true
    } catch {
        try { [IO.File]::Delete($tmp) } catch {}
        $false   # غالباً الملف مفتوح بالإكسل، بنعيد المحاولة بعد شوي
    }
}
# بيقرأ الملف، وإذا خربان (فاضي، أصفار، أو مش بالشكل الصح) بياخد النسخة الاحتياطية
$script:Recovered = @{}
function Read-SafeText([string]$path, [scriptblock]$valid) {
    foreach ($fp in @($path, "$path.bak")) {
        if (-not [IO.File]::Exists($fp)) { continue }
        try { $txt = [IO.File]::ReadAllText($fp, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) } catch { continue }
        if ($txt.Trim() -and $txt.IndexOf([char]0) -lt 0 -and (& $valid $txt)) {
            if ($fp -ne $path) { $script:Recovered[(Split-Path $path -Leaf)] = $true }
            return $txt
        }
        if ($fp -eq $path) { try { Copy-Item -LiteralPath $path "$path.broken" -Force } catch {} }   # بنخلّي نسخة من الخربان للاحتياط
    }
    $null
}
$IsJsonText = { param($x) try { $null = $x | ConvertFrom-Json -ErrorAction Stop; $true } catch { $false } }
function Split-Lines([string]$x) { ,@($x -split "`r?`n") }

# ---------- الإعدادات المحفوظة: السعر، القطع، حجم النافذة ----------
$script:Price   = [double]$DefaultPrice
$script:Compact = $false
$script:RestW   = [double]$DefaultRest
$script:Items   = @([pscustomobject]@{ Name = "الشاشة"; Watts = 22.0; Internal = $false; Auto = $false })   # Philips 27 IPS 165Hz تقريباً
$script:UseOnline = $true   # نجيب تقدير السحب من الإنترنت لما نكتشف القطع
$script:PsuEff  = 100.0     # كفاءة الباور سبلاي/الشاحن بالمية (100 = ما في خسارة محسوبة)
$script:AutoDetected = $false
$script:GameOverlay = $true   # عدّاد صغير فوق الألعاب
$script:OverlayPos = "TL"     # TL / TR / BL / BR
$script:BarOn = $true        # شريط صغير فوق الشاشة
$script:DeviceType = ""      # PC / Laptop (بينختار بالتثبيت)، فاضي = تلقائي
$script:ChargerW = 0.0        # قدرة شاحن اللابتوب بالواط (0 = مش معروفة)
# معايرة اللابتوب: سحب كل إشي غير المعالج والكرت، متعلَّم وهو عالبطارية
$script:BatCal = [pscustomobject]@{ Watts = 0.0; Seconds = 0.0; Gpu = $false; AvgB = -1.0; VarB = 0.0; Cov = 0.0 }
$script:PsuWatts = 0.0        # قدرة الباور سبلاي (0 = مش معروفة، وساعتها الكفاءة ثابتة = PsuEff)
$script:PsuCert = ""          # White / Bronze / Silver / Gold / Platinum / Titanium
$script:BrightOn = $true      # سحب الشاشة بيتغيّر مع سطوعها
# وضع التوفير: الحالة الأصلية اللي لازم نرجعلها (Ext = سطوع الشاشات الخارجية، Panel = شاشة اللابتوب)
$script:Eco = [pscustomobject]@{ On = $false; Ext = ""; Panel = -1; Scheme = ""; ModeAC = ""; ModeDC = "" }
$script:BarPos = ""           # "x,y" أو فاضي = تحت يمين
# شكل عدّاد اللعب: الشفافية، بدون خلفية، الحجم، الأرقام اللي بتطلع، ألوان التحذير
$script:OvCfg = [pscustomobject]@{ Opacity = 88; NoBg = $false; Size = "M"; Items = "F,W,G,C,T,P"; Colors = $true; FpsAdded = $true }
# التنبيهات: حد تكلفة اليوم، حد تكلفة الشهر، وحد السحب (لما يضل فوقه دقيقة)
$script:Alerts  = [pscustomobject]@{ DayOn = $true; DayLimit = 20.0; MonthOn = $false; MonthLimit = 500.0; WattOn = $true; WattLimit = 200.0; BatOn = $true; BatLimit = 80.0; DayNotified = ""; MonthNotified = "" }
# التحديثات: الفحص اليومي، وآخر إصدار طلعله إشعار
$script:UpdCfg = [pscustomobject]@{ On = $true; Seen = "" }
$SetText = Read-SafeText $SettingsPath $IsJsonText
if ($SetText) {
    try {
        $cfg = $SetText | ConvertFrom-Json
        $names = $cfg.PSObject.Properties.Name
        if ($cfg.PricePerKwh -gt 0) { $script:Price = [double]$cfg.PricePerKwh }
        if ($names -contains 'Compact') { $script:Compact = [bool]$cfg.Compact }
        if ($names -contains 'RestWatts') { $script:RestW = [double]$cfg.RestWatts }
        if ($names -contains 'Alerts') {
            foreach ($pn in $script:Alerts.PSObject.Properties.Name) {
                if ($cfg.Alerts.PSObject.Properties.Name -contains $pn) { $script:Alerts.$pn = $cfg.Alerts.$pn }
            }
        }
        if ($names -contains 'Items') { $script:Items = @($cfg.Items | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Name = [string]$_.Name; Watts = [double]$_.Watts; Internal = [bool]$_.Internal; Auto = [bool]$_.Auto } }) }
        if ($names -contains 'PsuEff' -and $cfg.PsuEff -ge 50) { $script:PsuEff = [double]$cfg.PsuEff }
        if ($names -contains 'AutoDetected') { $script:AutoDetected = [bool]$cfg.AutoDetected }
        if ($names -contains 'GameOverlay') { $script:GameOverlay = [bool]$cfg.GameOverlay }
        if ($names -contains 'Overlay' -and $cfg.Overlay) {
            foreach ($k in 'Opacity', 'NoBg', 'Size', 'Items', 'Colors', 'FpsAdded') { if ($cfg.Overlay.PSObject.Properties.Name -contains $k) { $script:OvCfg.$k = $cfg.Overlay.$k } }
            $script:OvCfg.Opacity = [int][math]::Min(100, [math]::Max(25, [int]$script:OvCfg.Opacity))
            if ($script:OvCfg.Size -notin 'S', 'M', 'L') { $script:OvCfg.Size = 'M' }
            $script:OvCfg.Items = ((([string]$script:OvCfg.Items).Split(',') | Where-Object { $_ -notin 'N', 'L' }) -join ',')   # البنق انشال
            if (-not ($cfg.Overlay.PSObject.Properties.Name -contains 'FpsAdded')) { $script:OvCfg | Add-Member -NotePropertyName FpsAdded -NotePropertyValue $true -Force; $script:OvCfg.Items = "F," + $script:OvCfg.Items }
        }
        if ($names -contains 'DeviceType' -and $cfg.DeviceType -in 'PC', 'Laptop') { $script:DeviceType = [string]$cfg.DeviceType }
        if ($names -contains 'ChargerWatts' -and $cfg.ChargerWatts -ge 0) { $script:ChargerW = [double]$cfg.ChargerWatts }
        if ($names -contains 'BatCal' -and $cfg.BatCal) { $script:BatCal = [pscustomobject]@{ Watts = [double]$cfg.BatCal.Watts; Seconds = [double]$cfg.BatCal.Seconds; Gpu = [bool]$cfg.BatCal.Gpu; AvgB = -1.0; VarB = 0.0; Cov = 0.0 }
            if ($cfg.BatCal.PSObject.Properties.Name -contains 'AvgB') { foreach ($bk in 'AvgB', 'VarB', 'Cov') { $script:BatCal.$bk = [double]$cfg.BatCal.$bk } } }
        if ($names -contains 'PsuWatts' -and $cfg.PsuWatts -ge 0) { $script:PsuWatts = [double]$cfg.PsuWatts }
        if ($names -contains 'PsuCert') { $script:PsuCert = [string]$cfg.PsuCert }
        if ($names -contains 'BrightOn') { $script:BrightOn = [bool]$cfg.BrightOn }
        if ($names -contains 'Bar') { $script:BarOn = [bool]$cfg.Bar }
        if ($names -contains 'Eco' -and $cfg.Eco) { foreach ($ek in 'On', 'Ext', 'Panel', 'Scheme', 'ModeAC', 'ModeDC') { if ($cfg.Eco.PSObject.Properties.Name -contains $ek) { $script:Eco.$ek = $cfg.Eco.$ek } } }
        if ($names -contains 'Update' -and $cfg.Update) { foreach ($uk in 'On', 'Seen') { if ($cfg.Update.PSObject.Properties.Name -contains $uk) { $script:UpdCfg.$uk = $cfg.Update.$uk } } }
        if ($names -contains 'BarPos') { $script:BarPos = [string]$cfg.BarPos }
        if ($names -contains 'OverlayPos' -and $cfg.OverlayPos -in 'TL','TR','BL','BR') { $script:OverlayPos = [string]$cfg.OverlayPos }
    } catch {}
}
function Update-ItemsW { $script:ItemsW = 0.0; $script:ItemsInW = 0.0; foreach ($it in $script:Items) { $script:ItemsW += [double]$it.Watts; if ($it.Internal) { $script:ItemsInW += [double]$it.Watts } } }
Update-ItemsW
function Save-Settings {
    $o = [ordered]@{
        Lang        = $script:Lang
        PricePerKwh = $script:Price
        Compact     = $script:Compact
        RestWatts   = $script:RestW
        Items       = @($script:Items | ForEach-Object { [ordered]@{ Name = $_.Name; Watts = $_.Watts; Internal = [bool]$_.Internal; Auto = [bool]$_.Auto } })
        PsuEff      = $script:PsuEff
        AutoDetected = $script:AutoDetected
        GameOverlay = $script:GameOverlay
        OverlayPos  = $script:OverlayPos
        DeviceType  = $script:DeviceType
        ChargerWatts = $script:ChargerW
        BatCal      = $script:BatCal
        BrightOn    = $script:BrightOn
        PsuWatts    = $script:PsuWatts
        PsuCert     = $script:PsuCert
        Bar         = $script:BarOn
        BarPos      = $script:BarPos
        Eco         = $script:Eco
        Overlay     = $script:OvCfg
        Alerts      = $script:Alerts
        Update      = $script:UpdCfg
    }
    [void](Write-SafeFile $SettingsPath (ConvertTo-Json $o -Depth 4))
}

# ---------- مصادر القراءة ----------
# ---------- نوع المعالج والكرت: كل نوع بيتقرا بطريقته وبأسماء حسّاساته بس ----------
$CpuVendor = 'Other'; $CpuName = ''
try {
    $pr0 = @(Get-CimInstance Win32_Processor -ErrorAction Stop)[0]
    $CpuName = (([string]$pr0.Name) -replace '\((R|TM)\)|CPU|Processor|\d+-Core|@.*$|^\s*\d+(st|nd|rd|th) Gen ', '' -replace '\s+', ' ').Trim()
    $CpuVendor = if ([string]$pr0.Manufacturer -match 'Intel') { 'Intel' } elseif ([string]$pr0.Manufacturer -match 'AMD') { 'AMD' } else { 'Other' }
} catch {}
# أسماء حسّاسات LibreHardwareMonitor لكل نوع (بالترتيب). Other = ما بنعرف أسماءه، منكتفي بأعلى حرارة نواة
$CpuSensors = @{
    Intel = @{ Temp = @('CPU Package', 'Core Max', 'Core Average'); Power = @('CPU Package') }
    AMD   = @{ Temp = @('Core (Tdie)', 'Core (Tctl/Tdie)', 'CCDs Max (Tdie)', 'Core (Tctl)'); Power = @('Package') }   # Tdie الحقيقية، Tctl ممكن فيها إزاحة
    Other = @{ Temp = @(); Power = @('Package', 'CPU Package') }
}
$GpuSensors = @{ AMD = @{ Power = @('GPU Package', 'GPU PPT', 'GPU Power'); Temp = @('GPU Core', 'GPU Hot Spot'); Load = @('GPU Core', 'D3D 3D') } }
$script:CpuSrc = ''   # win / sensor / فاضي = ما انقرأ
$cpuCounter = $null
try {
    $cat  = New-Object System.Diagnostics.PerformanceCounterCategory("Energy Meter")
    $inst = $cat.GetInstanceNames() | Where-Object { $_ -match 'PKG' } | Select-Object -First 1
    if ($inst) { $cpuCounter = New-Object System.Diagnostics.PerformanceCounter("Energy Meter", "Power", $inst, $true); [void]$cpuCounter.NextValue() }
} catch { $cpuCounter = $null }

# حرارة المعالج: LibreHardwareMonitor (بدها صلاحيات أدمن + درايفر PawnIO)
# وكمان كروت AMD المنفصلة (سحب وحرارة وحمل)، لأن nvidia-smi لكروت NVIDIA بس
$cpuHw = $null; $lhm = $null; $gpuHw = $null
$AmdGpuRx = 'Radeon.*\b(RX|Pro|VII)\b|FirePro|Instinct'   # منفصل، مش كرت المعالج المدمج
$hasAmdGpu = $false
if (-not (Get-Command nvidia-smi -ErrorAction SilentlyContinue)) { try { $hasAmdGpu = [bool](@(Get-CimInstance Win32_VideoController -ErrorAction Stop | Where-Object { [string]$_.Name -match $AmdGpuRx }).Count) } catch {} }   # مع NVIDIA منقرأ NVIDIA
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) {
    try {
        Add-Type -Path (Join-Path $PSScriptRoot "LHM\LibreHardwareMonitorLib.dll")
        $lhm = New-Object LibreHardwareMonitor.Hardware.Computer
        $lhm.IsCpuEnabled = $true
        $lhm.IsGpuEnabled = $hasAmdGpu
        $lhm.Open()
        $cpuHw = $lhm.Hardware | Where-Object { $_.HardwareType -eq 'Cpu' } | Select-Object -First 1
        $gpuHw = $lhm.Hardware | Where-Object { [string]$_.HardwareType -eq 'GpuAmd' -and [string]$_.Name -match $AmdGpuRx } | Select-Object -First 1
    } catch { if (-not $cpuHw) { $cpuHw = $null } }
}
# أول حسّاس موجود من القائمة (أسماء إنتل وAMD مختلفة)
function Get-HwSensor($hw, [string]$type, [string[]]$names) {
    foreach ($n in $names) {
        $sn = $hw.Sensors | Where-Object { [string]$_.SensorType -eq $type -and $_.Name -eq $n -and $null -ne $_.Value } | Select-Object -First 1
        if ($sn) { return [double]$sn.Value }
    }
    $null
}
function Read-CpuTemp {
    if (-not $cpuHw) { return $null }
    try {
        $cpuHw.Update()
        $v = Get-HwSensor $cpuHw 'Temperature' $CpuSensors[$CpuVendor].Temp
        if ($null -eq $v) {   # ما لقينا أسماء نوعه: أعلى حرارة نواة من نفس المعالج
            $all = @($cpuHw.Sensors | Where-Object { [string]$_.SensorType -eq 'Temperature' -and $null -ne $_.Value -and $_.Name -notmatch 'Distance|TjMax|Average|Min' } | ForEach-Object { [double]$_.Value })
            if ($all.Count) { $v = ($all | Measure-Object -Maximum).Maximum }
        }
        if ($null -ne $v -and $v -gt 0 -and $v -lt 130) { return $v }
    } catch {}
    $null
}

$smi = (Get-Command nvidia-smi -ErrorAction SilentlyContinue).Source
# كرت AMD: السحب الكلي إذا موجود، وإلا سحب الشريحة (PPT)
function Read-GpuAmd {
    if (-not $gpuHw) { return $null }
    try {
        $gpuHw.Update()
        $pw = Get-HwSensor $gpuHw 'Power' $GpuSensors.AMD.Power
        if ($null -eq $pw -or $pw -le 0 -or $pw -gt 1000) { return $null }
        $tp = Get-HwSensor $gpuHw 'Temperature' $GpuSensors.AMD.Temp
        $ld = Get-HwSensor $gpuHw 'Load' $GpuSensors.AMD.Load
        return [pscustomobject]@{ Power = $pw; Temp = $(if ($null -ne $tp) { [math]::Round($tp) } else { $null }); Util = $(if ($null -ne $ld) { [math]::Round($ld) } else { 0 }) }
    } catch {}
    $null
}
# الكرت اللي بنقرأه: NVIDIA من الدرايفر، AMD من حسّاسه، غيرهم تقدير
$GpuVendor = if ($smi) { 'NVIDIA' } elseif ($gpuHw) { 'AMD' } else { '' }
$GpuName = ''
try {
    $vcs = @(Get-CimInstance Win32_VideoController -ErrorAction Stop | ForEach-Object { [string]$_.Name })
    $pick = switch ($GpuVendor) { 'NVIDIA' { $vcs | Where-Object { $_ -match 'NVIDIA' } } 'AMD' { $vcs | Where-Object { $_ -match $AmdGpuRx } } default { $vcs | Where-Object { $_ -match 'NVIDIA|Radeon|Arc' } } }
    $GpuName = ((@($pick) + @($vcs))[0] -replace '\((R|TM)\)|NVIDIA |GeForce |AMD |Intel ', '').Trim()
} catch {}
function Read-Gpu {
    if ($GpuVendor -eq 'AMD') { return (Read-GpuAmd) }
    if ($GpuVendor -ne 'NVIDIA') { return $null }
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $smi
        $psi.Arguments = "--query-gpu=power.draw,temperature.gpu,utilization.gpu --format=csv,noheader,nounits"
        $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.CreateNoWindow = $true
        $proc = [System.Diagnostics.Process]::Start($psi)
        $out = $proc.StandardOutput.ReadToEnd(); $proc.WaitForExit()
        $v = $out.Trim().Split(',') | ForEach-Object { $_.Trim() }
        if ($v.Count -lt 3) { return $null }
        [pscustomobject]@{ Power = [double]::Parse($v[0], $inv); Temp = [double]::Parse($v[1], $inv); Util = $v[2] }
    } catch { $null }
}

# ---------- قراءات إضافية: بطارية اللابتوب، وسحب المعالج من LibreHardwareMonitor ----------
$script:HasBattery = $false
try { $script:HasBattery = [bool](Get-CimInstance Win32_Battery -ErrorAction Stop) } catch {}
# خيارات اللابتوب بتطلع بس إذا الجهاز لابتوب (من التثبيت أو الإعدادات، وإلا تلقائي من البطارية)
$script:IsLaptop = if ($script:DeviceType -eq 'Laptop') { $true } elseif ($script:DeviceType -eq 'PC') { $false } else { $script:HasBattery }
# البطارية: الويندوز بيعطي سحب الجهاز كامل وهو عالبطارية، وقوة الشحن وهو عالشاحن
$script:BatCaps = $null; $script:BatCapsAt = [datetime]::MinValue
function Get-BatteryCaps {
    if (-not ($script:IsLaptop -and $script:HasBattery)) { return $null }
    if ($script:BatCaps -and ((Get-Date) - $script:BatCapsAt).TotalMinutes -lt 10) { return $script:BatCaps }
    $script:BatCapsAt = Get-Date
    try {
        $full = (@(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction Stop) | Measure-Object FullChargedCapacity -Sum).Sum
        $design = $null
        try { $design = (@(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction Stop) | Measure-Object DesignedCapacity -Sum).Sum } catch {}
        $h = if ($design -gt 0 -and $full -gt 0) { [math]::Min(100, 100.0 * $full / $design) } else { $null }
        $script:BatCaps = @{ Full = [double]$full; Design = [double]$design; Health = $h }
    } catch { $script:BatCaps = $null }
    $script:BatCaps
}
# الويندوز بيعرف فوراً إذا الشاحن موصول: Online / Offline / Unknown
function Get-LineStatus { try { [string][System.Windows.Forms.SystemInformation]::PowerStatus.PowerLineStatus } catch { "Unknown" } }
function Get-BatStatusRaw { @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus -ErrorAction Stop) }
# @{ Offline; Discharging; Charging; Online; DisW; ChgW; Pct } أو $null إذا ما في بطارية
# Offline = الشاحن مفصول. ما بنستنى قوة التفريغ، لأن في لابتوبات بتتأخر فيها أو ما بتعطيها
function Read-Battery {
    if (-not ($script:IsLaptop -and $script:HasBattery)) { return $null }
    $line = Get-LineStatus
    try {
        $bs = @(Get-BatStatusRaw)
        if (-not $bs.Count) { throw "no BatteryStatus" }
        $caps = Get-BatteryCaps
        $rem = ($bs | Measure-Object RemainingCapacity -Sum).Sum
        $pct = if ($caps -and $caps.Full -gt 0) { [math]::Min(100, 100.0 * $rem / $caps.Full) } else { $null }
        if ($null -eq $pct) { try { $pct = [double](@(Get-CimInstance Win32_Battery)[0].EstimatedChargeRemaining) } catch {} }
        $dis = @($bs | Where-Object { $_.Discharging -and $_.DischargeRate -gt 0 })
        $chg = @($bs | Where-Object { $_.Charging -and $_.ChargeRate -gt 0 })
        return @{
            Discharging = [bool]$dis.Count
            Charging    = [bool]$chg.Count
            ChgFlag     = [bool](@($bs | Where-Object { $_.Charging }).Count)   # بيشحن، حتى لو الويندوز ما أعطى قوة الشحن
            Online      = $(if ($line -eq 'Online') { $true } elseif ($line -eq 'Offline') { $false } else { [bool](@($bs | Where-Object { $_.PowerOnline }).Count) })
            Offline     = $(if ($line -eq 'Offline') { $true } elseif ($line -eq 'Online') { $false } else { $dis.Count -gt 0 -and -not @($bs | Where-Object { $_.PowerOnline }).Count })
            DisW        = $(if ($dis.Count) { ($dis | Measure-Object DischargeRate -Sum).Sum / 1000.0 } else { 0.0 })
            ChgW        = $(if ($chg.Count) { ($chg | Measure-Object ChargeRate -Sum).Sum / 1000.0 } else { 0.0 })
            Pct         = $pct
        }
    } catch {}
    # لابتوب ما بيعطي BatteryStatus: منكتفي بحالة الشاحن ونسبة البطارية من الويندوز
    if ($line -eq 'Online' -or $line -eq 'Offline') {
        $pw = [System.Windows.Forms.SystemInformation]::PowerStatus
        $pc = if ($pw.BatteryLifePercent -ge 0 -and $pw.BatteryLifePercent -le 1) { 100.0 * $pw.BatteryLifePercent } else { $null }
        $off = ($line -eq 'Offline')
        return @{ Offline = $off; Discharging = $off; Charging = $false; ChgFlag = ((-not $off) -and ([int]$pw.BatteryChargeStatus -band 8)); Online = (-not $off); DisW = 0.0; ChgW = 0.0; Pct = $pc }
    }
    $null
}
# ---------- كفاءة الباور سبلاي حسب الحمل (كمبيوتر بس) ----------
# 20% و50% و100%: حدود شهادة 80 PLUS على 230 فولت. تحت 20% تقدير، لأن الشهادة ما بتحددها
$PsuLoads = 0.02, 0.05, 0.10, 0.20, 0.50, 1.00
$PsuCurves = @{
    White    = 55, 68, 76, 82, 85, 82
    Bronze   = 58, 72, 80, 85, 88, 85
    Silver   = 60, 74, 82, 87, 90, 87
    Gold     = 63, 78, 86, 90, 92, 89
    Platinum = 66, 81, 88, 92, 94, 90
    Titanium = 70, 84, 90, 94, 96, 94
}
function Test-PsuCurve { (-not $script:IsLaptop) -and $script:PsuWatts -gt 0 -and $script:PsuCert -and $PsuCurves.ContainsKey($script:PsuCert) }
# كم واط بتضيع بالباور سبلاي على هالحمل
function Get-PsuLoss([double]$load) {
    if ($load -le 0) { return 0.0 }
    if (-not (Test-PsuCurve)) { return $load * (100.0 / [math]::Max(50.0, $script:PsuEff) - 1) }
    $cv = $PsuCurves[$script:PsuCert]; $fr = $load / $script:PsuWatts; $last = $PsuLoads.Count - 1
    $ls = for ($q = 0; $q -le $last; $q++) { $PsuLoads[$q] * (100.0 / $cv[$q] - 1) }     # الخسارة كنسبة من القدرة
    if ($fr -le $PsuLoads[0]) { return $ls[0] * $script:PsuWatts }
    if ($fr -ge $PsuLoads[$last]) { return $load * (100.0 / $cv[$last] - 1) }
    for ($q = 1; $q -le $last; $q++) {
        if ($fr -le $PsuLoads[$q]) {
            $k0 = ($fr - $PsuLoads[$q - 1]) / ($PsuLoads[$q] - $PsuLoads[$q - 1])
            return ($ls[$q - 1] + $k0 * ($ls[$q] - $ls[$q - 1])) * $script:PsuWatts
        }
    }
}

# ---------- سطوع الشاشة ----------
# الشاشات الخارجية من DDC/CI (بالخلفية، كل 10 ثواني)، وحالة الشاشة (شغّالة/مطفية) من الويندوز
try {
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Threading;
public static class PMScreen {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct PM { public IntPtr h; [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)] public string d; }
    [StructLayout(LayoutKind.Sequential)] struct SUBP { public IntPtr cb; public IntPtr ctx; }
    delegate bool MonCb(IntPtr m, IntPtr dc, IntPtr r, IntPtr l);
    delegate uint PowCb(IntPtr ctx, uint type, IntPtr setting);
    [DllImport("user32.dll")] static extern bool EnumDisplayMonitors(IntPtr a, IntPtr b, MonCb c, IntPtr d);
    [DllImport("dxva2.dll")] static extern bool GetNumberOfPhysicalMonitorsFromHMONITOR(IntPtr m, out uint n);
    [DllImport("dxva2.dll", CharSet = CharSet.Unicode)] static extern bool GetPhysicalMonitorsFromHMONITOR(IntPtr m, uint n, [Out] PM[] a);
    [DllImport("dxva2.dll")] static extern bool GetVCPFeatureAndVCPFeatureReply(IntPtr h, byte c, out uint t, out uint cur, out uint max);
    [DllImport("dxva2.dll")] static extern bool DestroyPhysicalMonitors(uint n, PM[] a);
    [DllImport("powrprof.dll")] static extern uint PowerSettingRegisterNotification(ref Guid g, uint flags, ref SUBP p, out IntPtr h);
    static PowCb pcb; static IntPtr reg; static Thread th;
    public static volatile bool Paused = false;
    public static volatile bool DisplayOff = false;
    public static volatile int Brightness = -1;    // متوسط سطوع الشاشات الخارجية اللي شغّالة، أو -1 إذا ما انقرأ
    public static volatile int OffPercent = 0;     // نسبة الشاشات المطفية من زرها
    public static void Start() {
        if (th != null) return;
        try {
            pcb = new PowCb(OnPower); Guid g = new Guid("6FE69556-704A-47A0-8F24-C28D936FDA47");
            SUBP s = new SUBP(); s.cb = Marshal.GetFunctionPointerForDelegate(pcb);
            PowerSettingRegisterNotification(ref g, 2, ref s, out reg);
        } catch { }
        th = new Thread(Loop); th.IsBackground = true; th.Start();
    }
    static uint OnPower(IntPtr ctx, uint type, IntPtr st) {
        try { if (st != IntPtr.Zero) DisplayOff = Marshal.ReadInt32(st, 20) == 0; } catch { }
        return 0;
    }
    static readonly object gate = new object();     // الشاشة ما بتتحمّل أمرين بنفس الوقت
    static void Loop() { while (true) { if (!Paused && !DisplayOff) { try { Refresh(); } catch { } } Thread.Sleep(10000); } }
    public static void Refresh() { lock (gate) { Read(); } }

    // ---- وضع التوفير: كل شاشة بتنكتب "الجهاز|رقمها|السطوع" وبينهم ;
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct MIEX { public int cb; public int a1, a2, a3, a4, b1, b2, b3, b4; public uint flags; [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string dev; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "GetMonitorInfoW")] static extern bool GetMonitorInfoEx(IntPtr m, ref MIEX mi);
    [DllImport("dxva2.dll")] static extern bool SetVCPFeature(IntPtr h, byte c, uint v);
    delegate void Each(string key, IntPtr h);
    static void ForEach(Each f) {
        EnumDisplayMonitors(IntPtr.Zero, IntPtr.Zero, delegate(IntPtr m, IntPtr dc, IntPtr r, IntPtr l) {
            MIEX mi = new MIEX(); mi.cb = Marshal.SizeOf(typeof(MIEX)); if (!GetMonitorInfoEx(m, ref mi)) return true;
            uint n; if (!GetNumberOfPhysicalMonitorsFromHMONITOR(m, out n) || n == 0) return true;
            PM[] a = new PM[n]; if (!GetPhysicalMonitorsFromHMONITOR(m, n, a)) return true;
            for (int i = 0; i < a.Length; i++) { try { f(mi.dev + "|" + i, a[i].h); } catch { } }
            DestroyPhysicalMonitors(n, a); return true;
        }, IntPtr.Zero);
    }
    static bool Get(IntPtr h, out uint cur, out uint max) {
        uint t; cur = 0; max = 0;
        for (int k = 0; k < 3; k++) { if (GetVCPFeatureAndVCPFeatureReply(h, 0x10, out t, out cur, out max) && max > 0) return true; Thread.Sleep(60); }
        return false;
    }
    // الشاشات اللي سطوعها أعلى من الهدف، مع سطوعها الحالي
    public static string Snapshot(int pct) {
        string o = "";
        lock (gate) { ForEach(delegate(string key, IntPtr h) { uint cur, max; if (Get(h, out cur, out max) && 100.0 * cur / max > pct) o += (o == "" ? "" : ";") + key + "|" + cur; }); }
        return o;
    }
    // pct >= 0: نزّل الشاشات المكتوبة لهالنسبة. pct = -1: رجّعها للسطوع المكتوب. بيرجّع الشاشات اللي ما زبطت
    public static string Apply(string list, int pct) {
        string left = "";
        lock (gate) {
            System.Collections.Generic.Dictionary<string, uint> want = new System.Collections.Generic.Dictionary<string, uint>();
            foreach (string s in (list ?? "").Split(';')) { int c = s.LastIndexOf('|'); uint v; if (c > 0 && uint.TryParse(s.Substring(c + 1), out v)) want[s.Substring(0, c)] = v; }
            System.Collections.Generic.List<string> done = new System.Collections.Generic.List<string>();
            ForEach(delegate(string key, IntPtr h) {
                uint v, cur, max; if (!want.TryGetValue(key, out v) || !Get(h, out cur, out max)) return;
                uint to = pct < 0 ? v : (uint)Math.Round(max * pct / 100.0);
                for (int k = 0; k < 3; k++) { SetVCPFeature(h, 0x10, to); Thread.Sleep(120); if (Get(h, out cur, out max) && cur == to) { done.Add(key); break; } }
            });
            foreach (System.Collections.Generic.KeyValuePair<string, uint> e in want) if (!done.Contains(e.Key)) left += (left == "" ? "" : ";") + e.Key + "|" + e.Value;
            try { Read(); } catch { }
        }
        return left;
    }
    [DllImport("powrprof.dll")] static extern uint PowerGetActiveScheme(IntPtr root, out IntPtr g);
    [DllImport("powrprof.dll")] static extern uint PowerSetActiveScheme(IntPtr root, ref Guid g);
    [DllImport("kernel32.dll")] static extern IntPtr LocalFree(IntPtr p);
    [DllImport("powrprof.dll")] static extern uint PowerGetUserConfiguredACPowerMode(out Guid g);
    [DllImport("powrprof.dll")] static extern uint PowerGetUserConfiguredDCPowerMode(out Guid g);
    [DllImport("powrprof.dll")] static extern uint PowerSetUserConfiguredACPowerMode(ref Guid g);
    [DllImport("powrprof.dll")] static extern uint PowerSetUserConfiguredDCPowerMode(ref Guid g);
    public static string GetScheme() { IntPtr q; if (PowerGetActiveScheme(IntPtr.Zero, out q) != 0) return ""; string s = ((Guid)Marshal.PtrToStructure(q, typeof(Guid))).ToString(); LocalFree(q); return s; }
    public static bool SetScheme(string s) { try { Guid g = new Guid(s); return PowerSetActiveScheme(IntPtr.Zero, ref g) == 0; } catch { return false; } }
    public static string GetMode(bool ac) { try { Guid g; return (ac ? PowerGetUserConfiguredACPowerMode(out g) : PowerGetUserConfiguredDCPowerMode(out g)) == 0 ? g.ToString() : ""; } catch { return ""; } }
    public static bool SetMode(bool ac, string s) { try { Guid g = new Guid(s); return (ac ? PowerSetUserConfiguredACPowerMode(ref g) : PowerSetUserConfiguredDCPowerMode(ref g)) == 0; } catch { return false; } }
    static void Read() {
        int seen = 0, off = 0, on = 0; double sum = 0;
        EnumDisplayMonitors(IntPtr.Zero, IntPtr.Zero, delegate(IntPtr m, IntPtr dc, IntPtr r, IntPtr l) {
            uint n; if (!GetNumberOfPhysicalMonitorsFromHMONITOR(m, out n) || n == 0) return true;
            PM[] a = new PM[n]; if (!GetPhysicalMonitorsFromHMONITOR(m, n, a)) return true;
            foreach (PM p in a) {
                uint t, cur, max;
                if (GetVCPFeatureAndVCPFeatureReply(p.h, 0xD6, out t, out cur, out max) && cur >= 2 && cur <= 5) { seen++; off++; continue; }
                if (GetVCPFeatureAndVCPFeatureReply(p.h, 0x10, out t, out cur, out max) && max > 0) { seen++; on++; sum += 100.0 * cur / max; }
            }
            DestroyPhysicalMonitors(n, a); return true;
        }, IntPtr.Zero);
        if (seen == 0) return;                     // ما ردت هالمرة: بنضل على آخر قراءة
        OffPercent = 100 * off / seen;
        if (on > 0) Brightness = (int)Math.Round(sum / on);
    }
}
"@
[PMScreen]::Start()
} catch {}
$script:PanelB = $null; $script:PanelAt = [datetime]::MinValue
# سطوع شاشة اللابتوب نفسها (0-100)، أو $null
function Get-PanelBrightness {
    if (-not $script:IsLaptop) { return $null }
    if ('PMScreen' -as [type] -and [PMScreen]::DisplayOff) { return 0.0 }
    if (((Get-Date) - $script:PanelAt).TotalSeconds -ge 5) {
        $script:PanelAt = Get-Date
        $script:PanelB = try { $wb = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBrightness -ErrorAction Stop | Where-Object { $_.Active })[0]; if ($wb) { [double]$wb.CurrentBrightness } else { $null } } catch { $null }
    }
    $script:PanelB
}
function Get-ExternalScreen { if ('PMScreen' -as [type]) { @{ B = [PMScreen]::Brightness; Off = [PMScreen]::DisplayOff; OffPct = [PMScreen]::OffPercent } } else { @{ B = -1; Off = $false; OffPct = 0 } } }
# الفرق عن السحب المكتوب للشاشات الخارجية: الرقم المكتوب بيعتبر السطوع حوالي 67%، ونص السحب ثابت مهما نزل السطوع
function Get-MonitorDelta {
    if (-not $script:BrightOn) { return 0.0 }
    $mons = @($script:Items | Where-Object { -not $_.Internal -and (($_.Auto -and $_.Name -like 'شاشة*') -or $_.Name -eq 'الشاشة') })
    if (-not $mons.Count) { return 0.0 }
    $base = [double]($mons | Measure-Object Watts -Sum).Sum
    $idleW = [math]::Min($base, 0.5 * $mons.Count)     # مطفية (Standby)
    $es = Get-ExternalScreen
    if ($es.Off) { return $idleW - $base }
    $onW = if ($es.B -ge 0) { $base * (0.5 + 0.75 * $es.B / 100.0) } else { $base }
    $onW + ($idleW - $onW) * $es.OffPct / 100.0 - $base
}
# كم واط بتزيد شاشة اللابتوب لكل 1% سطوع: متعلَّم من البطارية إذا غيّرت السطوع، وإلا تقدير حسب حجمها
function Get-PanelSlope {
    $pn = $script:Items | Where-Object { $_.Internal -and $_.Name -like 'شاشة*' } | Select-Object -First 1
    $def = $(if ($pn -and $pn.Watts -gt 0) { [double]$pn.Watts } else { 5.0 }) * 0.009
    $cal = $script:BatCal
    if ($cal.VarB -lt 64 -or $cal.Seconds -lt $CalNeed) { return $def }
    [math]::Min($def * 3.0, [math]::Max($def * 0.3, $cal.Cov / $cal.VarB))
}
# سحب باقي اللابتوب على السطوع الحالي
function Get-LaptopInner([bool]$hasCpu, [bool]$hasGpu) {
    $cal = $script:BatCal; $isCal = Test-BatCal $hasCpu $hasGpu
    $iw = if ($isCal) { $cal.Watts } else { $script:ItemsInW + $script:RestW }
    $pb = if ($script:BrightOn) { Get-PanelBrightness } else { $null }
    if ($null -eq $pb) { return $iw }
    $refB = if (-not $isCal) { 50.0 } elseif ($cal.AvgB -ge 0) { $cal.AvgB } else { return $iw }
    [math]::Max([math]::Min($iw, 1.0), $iw + (Get-PanelSlope) * ($pb - $refB))
}

# ---------- وضع التوفير ----------
$EcoBright = 40                                              # سطوع الشاشة وقت التوفير (إذا هي أصلاً أقل ما بنلمسها)
$EcoMode   = "961cc777-2547-4f9d-8174-7d86181b8a7a"          # Best power efficiency
$EcoBalanced = "381b4222-f694-41f0-9685-ff5bb260df2e"; $EcoSaver = "a1841308-3541-4fab-bc81-f71556f20b4a"
function Get-PanelNow { try { $pw = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBrightness -ErrorAction Stop | Where-Object { $_.Active })[0]; if ($pw) { return [int]$pw.CurrentBrightness } } catch {}; -1 }
function Set-PanelNow([int]$lv) {
    try { Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBrightnessMethods -ErrorAction Stop | Where-Object { $_.Active } | Select-Object -First 1 | Invoke-CimMethod -MethodName WmiSetBrightness -Arguments @{ Timeout = [uint32]1; Brightness = [byte]$lv } -ErrorAction Stop | Out-Null; $script:PanelAt = [datetime]::MinValue; $true } catch { $false }
}
# بيرجّع نص النتيجة للمستخدم
function Enable-Eco {
    if ($script:Eco.On) { return "" }
    $ec = $script:Eco
    # أول إشي بنحفظ الحالة الأصلية بالملف، وبعدين بنغيّر: هيك بترجع حتى لو انقطعت الكهربا
    $ec.Ext = [PMScreen]::Snapshot($EcoBright)
    $pl = if ($script:IsLaptop) { Get-PanelNow } else { -1 }
    $ec.Panel = if ($pl -gt $EcoBright) { $pl } else { -1 }
    $ec.Scheme = [PMScreen]::GetScheme(); $ec.ModeAC = [PMScreen]::GetMode($true); $ec.ModeDC = [PMScreen]::GetMode($false)
    $ec.On = $true; Save-Settings
    $okB = $false
    if ($ec.Ext) { $okB = ([PMScreen]::Apply($ec.Ext, $EcoBright) -ne $ec.Ext) }
    if ($ec.Panel -ge 0) { if (Set-PanelNow $EcoBright) { $okB = $true } }
    # وضع الطاقة بيشتغل بس جوّا خطة Balanced. وإذا الويندوز ما بيدعمه: خطة Power saver
    $okP = $true
    if ($ec.Scheme -ne $EcoSaver) {
        $okP = ($ec.Scheme -eq $EcoBalanced) -or [PMScreen]::SetScheme($EcoBalanced)
        if ($okP) { $okP = $ec.ModeAC -and [PMScreen]::SetMode($true, $EcoMode); if ($ec.ModeDC) { [void][PMScreen]::SetMode($false, $EcoMode) } }
        if (-not $okP) { $okP = [PMScreen]::SetScheme($EcoSaver) }
    }
    if (-not $okP -and -not $okB) { [void](Disable-Eco); return (L "ما قدرت أشغّل وضع التوفير على هاد الجهاز") }
    if (-not $okP) { return (L "نزل سطوع الشاشة، بس الويندوز ما قبل وضع التوفير") }
    if (-not $okB) { return (L "وضع التوفير شغّال. سطوع الشاشة ضل زي ما هو") }
    (L "وضع التوفير شغّال. اكبس كمان مرة ليرجع كل إشي")
}
function Disable-Eco {
    if (-not $script:Eco.On) { return "" }
    $ec = $script:Eco
    if ($ec.ModeAC) { [void][PMScreen]::SetMode($true, $ec.ModeAC) }
    if ($ec.ModeDC) { [void][PMScreen]::SetMode($false, $ec.ModeDC) }
    if ($ec.Scheme -and [PMScreen]::GetScheme() -ne $ec.Scheme) { [void][PMScreen]::SetScheme($ec.Scheme) }
    if ($ec.Ext) { $ec.Ext = [PMScreen]::Apply($ec.Ext, -1) }
    if ($ec.Panel -ge 0 -and (Set-PanelNow $ec.Panel)) { $ec.Panel = -1 }
    $lost = [bool]($ec.Ext -or $ec.Panel -ge 0)
    if ($lost -and -not $script:EcoRetry) { $script:EcoRetry = $true; Save-Settings; return (L "ما قدرت أرجّع سطوع الشاشة. اكبس كمان مرة") }   # بنضل حافظين السطوع الأصلي
    $script:EcoRetry = $false; $ec.Ext = ""; $ec.Panel = -1     # ثاني مرة ما زبطت: الشاشة مفصولة، فما بنعلّق الزر
    $ec.On = $false; $ec.Scheme = ""; $ec.ModeAC = ""; $ec.ModeDC = ""; Save-Settings
    if ($lost) { return (L "ما قدرت أوصل للشاشة. ارفع سطوعها من أزرارها") }
    (L "رجع كل إشي زي ما كان")
}
function Switch-Eco {
    if (-not ('PMScreen' -as [type])) { return }
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try { $msg = if ($script:Eco.On) { Disable-Eco } else { Enable-Eco } } finally { $form.Cursor = [System.Windows.Forms.Cursors]::Default }
    $script:Notice = $msg; $script:NoticeUntil = (Get-Date).AddSeconds(8)
    if (-not $form.Visible -and ($msg -like 'ما قدرت*' -or $msg -like "Couldn't*")) { $Notifier.Show(5000, (L "وضع التوفير"), $msg, [System.Windows.Forms.ToolTipIcon]::Warning) }
    Update-Bar; $form.Invalidate()
}

# ---------- معايرة اللابتوب من البطارية ----------
$CalNeed = 300.0      # ثواني قراءة عالبطارية لحد ما نعتمد الرقم
$script:BatSince = $null
$script:CalUnsaved = 0.0
function Reset-BatCal { $script:BatCal = [pscustomobject]@{ Watts = 0.0; Seconds = 0.0; Gpu = $false; AvgB = -1.0; VarB = 0.0; Cov = 0.0 }; $script:CalUnsaved = 0.0 }
# معايرة جاهزة، ومأخوذة بنفس الحسّاسات اللي شغّالة هلأ (وإلا بينحسب الكرت مرتين)
function Test-BatCal([bool]$hasCpu, [bool]$hasGpu) { $hasCpu -and $script:BatCal.Seconds -ge $CalNeed -and $script:BatCal.Gpu -eq $hasGpu }
function Update-BatCal($disW, $measured, [bool]$hasCpu, [bool]$hasGpu, $dt) {
    if (-not $script:BatSince) { $script:BatSince = Get-Date }
    # أول نص دقيقة بعد شيل الشاحن القراءة بتكون لسا مش ثابتة
    if (((Get-Date) - $script:BatSince).TotalSeconds -lt 30 -or -not $hasCpu -or $dt -le 0 -or $dt -ge 15) { return }
    $cal = $script:BatCal
    if ($cal.Gpu -ne $hasGpu) {
        if ($cal.Seconds -gt 0 -and $cal.Gpu) { return }     # الكرت نايم أو ما انقرأ هالمرة
        Reset-BatCal; $cal = $script:BatCal; $cal.Gpu = $hasGpu
    }
    $sample = $disW - $measured
    if ($sample -lt 0.5 -or $sample -gt 80) { return }
    $was = $cal.Seconds
    $cal.Seconds = $was + $dt
    $cw = $dt / [math]::Min($cal.Seconds, 3600.0)       # متوسط آخر ساعة تقريباً
    $ds = $sample - $cal.Watts
    $cal.Watts += $cw * $ds
    # مع كل قراءة بنتعلّم كمان علاقة السحب بالسطوع
    $pb = Get-PanelBrightness
    if ($null -ne $pb) {
        if ($cal.AvgB -lt 0) { $cal.AvgB = [double]$pb }
        $db = $pb - $cal.AvgB
        $cal.AvgB += $cw * $db
        $cal.VarB = (1.0 - $cw) * ($cal.VarB + $cw * $db * $db)
        $cal.Cov  = (1.0 - $cw) * ($cal.Cov + $cw * $db * $ds)
    }
    $script:CalUnsaved += $dt
    $done = ($was -lt $CalNeed -and $cal.Seconds -ge $CalNeed)
    if ($done -or $script:CalUnsaved -ge 60) { $script:CalUnsaved = 0.0; Save-Settings }
    if ($done) { $Notifier.Show(8000, (L "خلصت معايرة اللابتوب"), ((L "الشاشة وباقي القطع بتسحب حوالي {0:N0} واط على جهازك. بتقدر ترجّع الشاحن.") -f $cal.Watts), "Info") }
}
# قوة شحن تقديرية لما الويندوز ما بيعطيها: اللي بيضل من الشاحن، وبحد نص سعة البطارية، وبتخف بعد 80%
function Get-ChargeGuess($load, $pct) {
    if ($script:ChargerW -le 0) { return 0.0 }
    $g0 = [math]::Max(0.0, $script:ChargerW - $load)
    $caps = Get-BatteryCaps
    if ($caps -and $caps.Full -gt 0) { $g0 = [math]::Min($g0, $caps.Full / 2000.0) }
    if ($null -ne $pct -and $pct -gt 80) { $g0 *= [math]::Max(0.0, (100 - $pct) / 20.0) }
    $g0
}
# اللي طالع من الشاحن ما بيزيد عن قدرته، وإذا البطارية عم تساعده بنطرح حصتها. بننقص من الشحن أول وبعدين من القطع المقدّرة
function Limit-ChargerLoad($measured, $inner, $chg, $helpW) {
    $sum = $measured + $inner + $chg
    $lim = $sum - $helpW
    if ($script:ChargerW -gt 0) { $lim = [math]::Min($lim, $script:ChargerW) }
    $cut = [math]::Max(0.0, $sum - $lim)
    $c1 = [math]::Min($cut, $chg); $c2 = [math]::Min($cut - $c1, $inner)
    @{ Chg = $chg - $c1; Inner = $inner - $c2; Cut = $cut }
}
# سحب المعالج حسب نوعه:
# إنتل: عدّاد الويندوز (RAPL) أول، والحسّاس بديل. AMD: الحسّاس أول، لأن عدّاد الويندوز عليه ممكن يكون صفر أو مش موجود
function Read-CpuPower {
    $w = $null; $script:CpuSrc = ''
    $order = if ($CpuVendor -eq 'AMD') { 'sensor', 'win' } else { 'win', 'sensor' }
    foreach ($o in $order) {
        if ($o -eq 'win' -and $cpuCounter) { try { $w = $cpuCounter.NextValue() / 1000.0 } catch { $w = $null }; if ($null -ne $w -and $w -le 0.05) { $w = $null } }
        elseif ($o -eq 'sensor' -and $cpuHw) { $w = Read-CpuPowerLhm }
        if ($null -ne $w) { $script:CpuSrc = $o; return $w }
    }
    $null
}
# من LibreHardwareMonitor
function Read-CpuPowerLhm {
    if (-not $cpuHw) { return $null }
    try {
        $cpuHw.Update()
        $v = Get-HwSensor $cpuHw 'Power' $CpuSensors[$CpuVendor].Power
        if ($null -ne $v -and $v -gt 0 -and $v -lt 1000) { return $v }
    } catch {}
    $null
}
# اللي كانوا تقدير وصاروا بينقاسوا (بعد دعم AMD): بنشيل القطعة التقديرية عشان ما ينحسبوا مرتين
function Remove-MeasuredEstimates {
    $fix = @($script:Items | Where-Object {
        $_.Auto -and (
            ($gpuHw -and -not $smi -and $_.Name -like 'كرت *' -and $_.Name -match 'Radeon|RX|Pro|VII' -and $_.Name -notmatch 'RTX|GTX|Arc') -or
            ($_.Name -eq 'المعالج (تقديري)' -and ($cpuCounter -or $null -ne (Read-CpuPowerLhm))))
    })
    if ($fix.Count) { $script:Items = @($script:Items | Where-Object { $fix -notcontains $_ }); Update-ItemsW; Save-Settings }
    $fix.Count
}
[void](Remove-MeasuredEstimates)

# ---------- تقدير السحب من الإنترنت (قاعدة بيانات ENERGY STAR الرسمية) ----------
function Invoke-EnergyStar($ds, $where, $extra = '') {
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $u = "https://data.energystar.gov/resource/$ds.json?`$where=" + [uri]::EscapeDataString($where) + $extra
        @(Invoke-RestMethod $u -TimeoutSec 8 -ErrorAction Stop)
    } catch { $null }
}
function Get-Median($vals) { $v = @($vals | Where-Object { $_ -gt 0 } | Sort-Object); if (-not $v.Count) { return $null }; $v[[int][math]::Floor($v.Count / 2)] }
function Get-SafeToken($s) { (([string]$s).ToUpper() -replace "[^A-Z0-9\-]", "") }
# الشاشة: الموديل بالزبط، وإذا مش موجود: نفس الماركة والحجم والدقة، وإلا كل الشاشات بنفس الحجم والدقة
function Get-OnlineMonitorWatts($model, $brand, $diag, $res) {
    $m = Get-SafeToken $model
    if ($m.Length -ge 5) {
        $r = Invoke-EnergyStar 'qbg3-d468' "upper(model_number) like '%$m%' OR upper(model_name) like '%$m%'" '&$limit=20'
        if ($null -eq $r) { return $null }   # ما في إنترنت
        $w = Get-Median ($r | ForEach-Object { [double]$_.on_mode_power_watts })
        if ($w) { return @{ Watts = $w; How = "موديلها بالزبط" } }
    }
    if ($diag -le 0) { return $null }
    $lo = [math]::Round($diag - 0.6, 1); $hi = [math]::Round($diag + 0.6, 1)
    $resW = ""
    if ($res) { $resW = " AND (native_resolution_pixels = '$($res[0]) x $($res[1])' OR native_resolution_pixels = '$($res[1]) x $($res[0])')" }
    $b = Get-SafeToken $brand
    if ($b) {
        $r = Invoke-EnergyStar 'qbg3-d468' "upper(brand_name) like '%$b%' AND screen_size_inches between $lo and $hi$resW" '&$select=on_mode_power_watts&$limit=500'
        if ($null -eq $r) { return $null }
        $w = Get-Median ($r | ForEach-Object { [double]$_.on_mode_power_watts })
        if ($w) { return @{ Watts = $w; How = "شاشات $brand بنفس الحجم" } }
    }
    $r = Invoke-EnergyStar 'qbg3-d468' "screen_size_inches between $lo and $hi$resW" '&$select=on_mode_power_watts&$limit=2000'
    $w = Get-Median ($r | ForEach-Object { [double]$_.on_mode_power_watts })
    if ($w) { return @{ Watts = $w; How = "شاشات بنفس الحجم والدقة" } }
    $null
}
# اللابتوب: سحب الجهاز كامل وهو فاضي (Short Idle) حسب الموديل
function Get-OnlineLaptopIdle {
    try { $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop } catch { return $null }
    $brand = Get-SafeToken (([string]$cs.Manufacturer) -split '\s')[0]
    $tokens = @(([string]$cs.Model + " " + [string]$cs.SystemSKUNumber) -split '[\s_/]+' | ForEach-Object { Get-SafeToken $_ } | Where-Object { $_.Length -ge 4 -and $_ -match '\d' -and $_ -match '[A-Z]' } | Sort-Object Length -Descending | Select-Object -Unique)
    foreach ($tk in $tokens | Select-Object -First 3) {
        $r = Invoke-EnergyStar 'rxdj-2c88' "(upper(model_number) like '%$tk%' OR upper(model_name) like '%$tk%') AND upper(brand_name) like '%$brand%'" '&$select=short_idle_watts&$limit=50'
        if ($null -eq $r) { return $null }
        $w = Get-Median ($r | ForEach-Object { [double]$_.short_idle_watts })
        if ($w) { return @{ Watts = $w; Model = $tk } }
    }
    $null
}

# ---------- اكتشاف القطع تلقائياً وتقدير سحبها ----------
function Get-ShortName($s, $n = 24) { $s = ([string]$s).Trim(); if ($s.Length -gt $n) { $s.Substring(0, $n).Trim() } else { $s } }
function Get-DetectedParts {
    $res = [ordered]@{ Items = @(); IsLaptop = $false; PsuEff = 87.0; Online = 0; Offline = $false }
    $laptopTypes = 8, 9, 10, 11, 12, 14, 18, 21, 30, 31, 32
    try { $ct = @((Get-CimInstance Win32_SystemEnclosure -ErrorAction Stop).ChassisTypes) } catch { $ct = @() }
    $lap = if ($script:DeviceType) { $script:IsLaptop } else { $script:HasBattery -or (@($ct | Where-Object { $laptopTypes -contains $_ }).Count -gt 0) }
    $res.IsLaptop = $lap
    if ($lap) { $res.PsuEff = 90.0 }
    $found = New-Object System.Collections.ArrayList
    function Add-Part($name, $pw, $internal) { [void]$found.Add([pscustomobject]@{ Name = (Get-ShortName $name); Watts = [double][math]::Round($pw); Internal = [bool]$internal; Auto = $true }) }

    # الشاشات: الحجم من الويندوز، والسحب تقريباً حسب القياس
    try {
        $ids = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction Stop)
        $prm = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBasicDisplayParams -ErrorAction SilentlyContinue)
        $con = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorConnectionParams -ErrorAction SilentlyContinue)
        foreach ($m in $ids) {
            $nmRaw = -join ($m.UserFriendlyName | Where-Object { $_ } | ForEach-Object { [char]$_ })
            $mf = -join ($m.ManufacturerName | Where-Object { $_ } | ForEach-Object { [char]$_ })
            $brands = @{ PHL = "Philips"; SAM = "Samsung"; DEL = "Dell"; GSM = "LG"; LGD = "LG"; ACR = "Acer"; AUS = "ASUS"; BNQ = "BenQ"; AOC = "AOC"; HPN = "HP"; HWP = "HP"; LEN = "Lenovo"; MSI = "MSI"; GBT = "Gigabyte"; VSC = "ViewSonic"; XMI = "Xiaomi"; HKC = "HKC"; KOS = "KOORUI" }
            $nm = if ($brands.ContainsKey($mf)) { $brands[$mf] } else { $mf }
            $pp = $prm | Where-Object { $_.InstanceName -eq $m.InstanceName } | Select-Object -First 1
            $cc = $con | Where-Object { $_.InstanceName -eq $m.InstanceName } | Select-Object -First 1
            $diag = 0.0
            if ($pp -and $pp.MaxHorizontalImageSize -gt 0) { $diag = [math]::Sqrt([math]::Pow($pp.MaxHorizontalImageSize, 2) + [math]::Pow($pp.MaxVerticalImageSize, 2)) / 2.54 }
            $vot = if ($cc) { [int64]$cc.VideoOutputTechnology } else { -1 }
            $mres = $null
            if ($ids.Count -eq 1) { try { $vc = Get-CimInstance Win32_VideoController -ErrorAction Stop | Where-Object { $_.CurrentHorizontalResolution } | Select-Object -First 1; if ($vc) { $mres = @($vc.CurrentHorizontalResolution, $vc.CurrentVerticalResolution) } } catch {} }
            if ($vot -in 6, 11, 13, 2147483648, -2147483648) {
                Add-Part "شاشة اللابتوب" $(if ($diag -gt 0) { [math]::Max(3, $diag * 0.35) } else { 5 }) $true
            } else {
                $label = "شاشة " + $(if ($nm) { $nm } else { "خارجية" })
                if ($diag -gt 0) { $label += " {0:N0}″" -f $diag }
                $mw = if ($diag -gt 0) { [math]::Min(80, [math]::Max(8, $diag * 0.85)) } else { 22 }
                if ($script:UseOnline) {
                    $on = Get-OnlineMonitorWatts $nmRaw $nm $diag $mres
                    if ($on) { $mw = $on.Watts; $res.Online++ } else { $res.Offline = $true }
                }
                Add-Part $label $mw $false
            }
        }
    } catch {}

    # اللوحة الأم (مع الشبكة والصوت والشيبست)
    $bn = ""; try { $bn = [string](Get-CimInstance Win32_BaseBoard -ErrorAction Stop | Select-Object -First 1).Product } catch {}
    Add-Part "اللوحة الأم" $(if ($lap) { 3 } else { 12 }) $true

    # الرامات
    $ram = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue)
    if ($ram.Count) {
        $gb = [math]::Round(($ram | Measure-Object Capacity -Sum).Sum / 1GB / $ram.Count)
        $tp = switch ([int]$ram[0].SMBIOSMemoryType) { 34 { "DDR5" } 26 { "DDR4" } 24 { "DDR3" } default { "" } }
        $per = if ($lap) { 1.5 } elseif ($tp -eq "DDR5") { 4 } else { 3 }
        Add-Part ("رامات {0}×{1}GB" -f $ram.Count, $gb) ($per * $ram.Count) $true
    }

    # الهاردات (بدون الفلاشات)
    foreach ($dk in @(Get-PhysicalDisk -ErrorAction SilentlyContinue)) {
        $bus = [string]$dk.BusType; $media = [string]$dk.MediaType
        if ($bus -eq 'USB') { continue }
        $pw = if ($media -eq 'HDD') { $(if ($lap) { 2 } else { 6 }) } elseif ($bus -eq 'NVMe') { $(if ($lap) { 2 } else { 3 }) } else { 2 }
        $kind = if ($media -eq 'HDD') { "HDD" } elseif ($bus -eq 'NVMe') { "NVMe" } else { "SSD" }
        $sz = [double]$dk.Size; $szt = if ($sz -ge 1e12 * 0.9) { "{0:N0}TB" -f ($sz / 1e12) } else { "{0:N0}GB" -f ($sz / 1e9) }
        Add-Part ("هارد {0} {1}" -f $kind, $szt) $pw $true
    }

    # كروت الشاشة اللي ما بتنقاس مباشرة (كروت NVIDIA بتنقاس من الدرايفر)
    foreach ($gn in @(Get-CimInstance Win32_VideoController -ErrorAction SilentlyContinue | ForEach-Object { [string]$_.Name })) {
        if ($gn -match 'NVIDIA' -and $smi) { continue }
        if ($gpuHw -and -not $smi -and $gn -match $AmdGpuRx) { continue }   # كرت AMD بينقاس من LHM
        if ($gn -match 'NVIDIA|Radeon RX|Radeon Pro|Arc\(TM\) [AB]|Arc [AB]\d') { Add-Part ("كرت " + (($gn -replace '\(TM\)|\(R\)|NVIDIA |AMD |Intel\(R\) |GeForce ', '').Trim())) $(if ($lap) { 8 } else { 20 }) $true }
    }

    # المعالج إذا ما في طريقة نقيسه فيها
    if (-not $cpuCounter -and $null -eq (Read-CpuPowerLhm)) { Add-Part "المعالج (تقديري)" $(if ($lap) { 6 } else { 15 }) $true }

    if ($lap) {
        $idle = if ($script:UseOnline) { Get-OnlineLaptopIdle } else { $null }
        if ($idle) {
            # سحب اللابتوب وهو فاضي من ENERGY STAR، ناقص اللي حسبناه فوق (المعالج والكرت بينقاسوا لحالهم)
            $sum = 0.0; foreach ($x in $found) { $sum += $x.Watts }
            $cpuIdle = if ($cpuCounter -or $cpuHw) { 2 } else { 0 }
            Add-Part "باقي اللابتوب (من الإنترنت)" ([math]::Max(1, $idle.Watts - $sum - $cpuIdle)) $true
            $res.Online++
        } else { Add-Part "واي فاي وباقي اللابتوب" 2 $true }
    }
    if (-not $lap) { Add-Part "مراوح وتبريد" 5 $true; Add-Part "ماوس وكيبورد" 2 $true }

    $res.Items = @($found)
    $res
}
# بيحط القطع المكتشفة مكان القديمة المكتشفة، وبيخلي القطع اللي ضفتها إنت
function Merge-DetectedParts($current, $detected) {
    $hasMon = @($detected | Where-Object { $_.Name -like 'شاشة*' }).Count -gt 0
    $keep = @($current | Where-Object { $_ -and -not $_.Auto -and -not ($hasMon -and $_.Name -eq 'الشاشة') })
    , (@($detected) + $keep)
}
# أول تشغيل: نتعرّف على الجهاز لحالنا
$script:AutoDetectedNow = $false
if (-not $script:AutoDetected) {
    try {
        $dr = Get-DetectedParts
        $script:Items = Merge-DetectedParts $script:Items $dr.Items
        $script:RestW = 0.0; $script:PsuEff = $dr.PsuEff; $script:AutoDetected = $true
        Update-ItemsW; Save-Settings
        $script:AutoDetectedNow = $true; $script:DetectedOnline = $dr.Online
    } catch {}
}

if ($script:Recovered.ContainsKey('settings.json')) { Save-Settings }   # رجّعناها من النسخة الاحتياطية، فبنصلّح الأصلية

# ---------- سجل التشغيلات ----------
# صيغة 12 ساعة: 7:14 م
function Format-Clock($d) { $d.ToString("h:mm", $inv) + " " + $(if ($d.Hour -lt 12) { "ص" } else { "م" }) }
function Format-ClockUi($d) { $d.ToString("h:mm", $inv) + " " + (L $(if ($d.Hour -lt 12) { "ص" } else { "م" })) }   # للعرض بس
function Format-Time($d)  { $d.ToString("yyyy-MM-dd", $inv) + " " + (Format-Clock $d) }

$Boot    = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
$BootKey = Format-Time $Boot
$script:Energy  = @{ Cpu = 0.0; Gpu = 0.0; Mon = 0.0; Rest = 0.0 }   # واط ساعة
$script:Seconds = 0.0
$script:Cost    = 0.0     # بينحسب بسعر وقت الاستهلاك، فتغيير السعر ما بيغيّر الماضي

function Read-Log {
    $lt = Read-SafeText $LogPath { param($x) $x.StartsWith('وقت التشغيل') }
    if ($lt) { return ,@((Split-Lines $lt) | Select-Object -Skip 1 | Where-Object { $_.Trim() }) }
    return ,@()
}

# إذا انفتح البرنامج مرة تانية بنفس التشغيلة، يكمّل من وين وقف
foreach ($line in (Read-Log)) {
    $c = $line.Split(',')
    if ($c[0] -eq $BootKey -and $c.Count -ge 10) {
        $script:Seconds = [double]::Parse($c[2], $inv) * 3600
        $script:Energy.Cpu  = [double]::Parse($c[4], $inv) * 1000
        $script:Energy.Gpu  = [double]::Parse($c[5], $inv) * 1000
        $script:Energy.Mon  = [double]::Parse($c[6], $inv) * 1000
        $script:Energy.Rest = [double]::Parse($c[7], $inv) * 1000
        $script:Cost = [double]::Parse($c[9], $inv)
    }
}

# ---------- انقطاعات الكهربا ----------
# لما الجهاز ينطفي فجأة، الويندوز بيسجّل Kernel-Power 41 بأول تشغيل بعدها.
# وقت الانقطاع تقريباً = آخر حفظ بالتشغيلة اللي قبل (العدّاد بيحفظ كل 10 ثواني)، والرجوع = وقت تشغيل الجهاز.
$OutagePath   = Join-Path $Dir "انقطاعات الكهرباء.csv"
$OutageHeader = "وقت الانقطاع,وقت الرجوع,المدة (دقيقة),وقت التشغيل,تكملة التشغيلة"
$ResumeMaxMin = 60   # إذا الجهاز رجع خلال ساعة، «هالتشغيلة» بتكمّل على التشغيلة اللي قبل
function ConvertFrom-LogTime([string]$s) {
    if ($s -match '^(\d{4}-\d{2}-\d{2}) (\d{1,2}):(\d{2}) (ص|م)$') {
        $hr = [int]$Matches[2] % 12; if ($Matches[4] -eq 'م') { $hr += 12 }
        return [datetime]::ParseExact($Matches[1], 'yyyy-MM-dd', $inv).AddHours($hr).AddMinutes([int]$Matches[3])
    }
    $null
}
$script:Outages = [Collections.Generic.List[object]]::new()
$ot = Read-SafeText $OutagePath { param($x) $x.StartsWith('وقت الانقطاع') }
if ($ot) {
    foreach ($l in ((Split-Lines $ot) | Select-Object -Skip 1)) {
        $c = $l.Split(','); if ($c.Count -lt 4) { continue }
        $oc = ConvertFrom-LogTime $c[0]; $ob = ConvertFrom-LogTime $c[1]
        if ($oc -and $ob) { $script:Outages.Add([pscustomobject]@{ Cut = $oc; Back = $ob; Min = [double]::Parse($c[2], $inv); Boot = $c[3]; Prev = $(if ($c.Count -ge 5) { $c[4] } else { "" }) }) }
    }
}
function Save-Outages {
    $ls = @($OutageHeader) + @($script:Outages | ForEach-Object { @((Format-Time $_.Cut), (Format-Time $_.Back), $_.Min.ToString("0", $inv), $_.Boot, $_.Prev) -join ',' })
    [void](Write-SafeFile $OutagePath ((([string[]]$ls) -join "`r`n") + "`r`n"))
}
$script:OutageNote = $null
function Test-Outage {
    if ($script:IsLaptop) { return }   # للكمبيوتر بس: اللابتوب عليه بطارية، وإطفاؤه المفاجئ غالباً من خلصان البطارية مش من الكهربا
    if (@($script:Outages | Where-Object { $_.Boot -eq $BootKey }).Count) { return }        # انسجّل من قبل بنفس التشغيلة
    $logRows = Read-Log
    if (@($logRows | Where-Object { $_.Split(',')[0] -eq $BootKey }).Count) { return }      # العدّاد اشتغل من قبل بهالتشغيلة
    try { $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Power'; Id = 41; StartTime = $Boot.AddMinutes(-2) } -MaxEvents 1 -ErrorAction Stop) } catch { return }
    if (-not $ev.Count) { return }
    # آخر حفظ بالتشغيلة اللي قبل
    $cut = $null; $prevKey = ""
    foreach ($l in $logRows) {
        $c = $l.Split(','); if ($c.Count -lt 2) { continue }
        $bt = ConvertFrom-LogTime $c[0]; $ls = ConvertFrom-LogTime $c[1]
        if ($bt -and $ls -and $bt -lt $Boot.AddMinutes(-1) -and $ls -le $Boot -and (-not $cut -or $ls -gt $cut)) { $cut = $ls; $prevKey = $c[0] }
    }
    if (-not $cut -or $cut -lt $Boot.AddDays(-30)) { return }
    $back = $Boot.AddSeconds(-$Boot.Second)
    $mins = [math]::Max(0.0, [math]::Round(($back - $cut).TotalMinutes))
    $prev = if ($mins -le $ResumeMaxMin) { $prevKey } else { "" }
    $script:Outages.Add([pscustomobject]@{ Cut = $cut; Back = $back; Min = $mins; Boot = $BootKey; Prev = $prev })
    Save-Outages
    $txt = (L "الجهاز طفى فجأة الساعة {0} ورجع الساعة {1}. القراءات محفوظة لحد آخر 10 ثواني قبل الانقطاع، والعدّاد كمّل عادي.") -f (Format-ClockUi $cut), (Format-ClockUi $back)
    if ($prev) { $txt += " " + (L "الجهاز رجع بسرعة، فكمّلت «هالتشغيلة» من وين وقفت.") }
    $script:OutageNote = @((L "انقطعت الكهربا"), $txt, ((L "الكهربا انقطعت {0} ورجعت {1}، والعدّاد كمّل") -f (Format-ClockUi $cut), (Format-ClockUi $back)))
}
try { Test-Outage } catch {}

# صف السجل لهالتشغيلة: بعد انقطاع قصير بنكمّل على صف التشغيلة اللي قبل بدل ما نفتح صف جديد
$LogKey = $BootKey
$mo = @($script:Outages | Where-Object { $_.Boot -eq $BootKey -and $_.Prev }) | Select-Object -First 1
if ($mo) {
    $LogKey = $mo.Prev
    foreach ($line in (Read-Log)) {
        $c = $line.Split(',')
        if ($c[0] -eq $LogKey -and $c.Count -ge 10) {
            $script:Seconds = [double]::Parse($c[2], $inv) * 3600
            $script:Energy.Cpu  = [double]::Parse($c[4], $inv) * 1000
            $script:Energy.Gpu  = [double]::Parse($c[5], $inv) * 1000
            $script:Energy.Mon  = [double]::Parse($c[6], $inv) * 1000
            $script:Energy.Rest = [double]::Parse($c[7], $inv) * 1000
            $script:Cost = [double]::Parse($c[9], $inv)
        }
    }
}

function Get-TotalWh { $script:Energy.Cpu + $script:Energy.Gpu + $script:Energy.Mon + $script:Energy.Rest }

function Save-Log {
    $hours = $script:Seconds / 3600
    $kwh   = (Get-TotalWh) / 1000
    $avg   = if ($hours -gt 0) { (Get-TotalWh) / $hours } else { 0 }
    $row = @(
        $LogKey, (Format-Time (Get-Date)),
        $hours.ToString("0.0000", $inv), $avg.ToString("0", $inv),
        ($script:Energy.Cpu/1000).ToString("0.00000", $inv), ($script:Energy.Gpu/1000).ToString("0.00000", $inv),
        ($script:Energy.Mon/1000).ToString("0.00000", $inv), ($script:Energy.Rest/1000).ToString("0.00000", $inv),
        $kwh.ToString("0.00000", $inv), $script:Cost.ToString("0.0000", $inv)
    ) -join ','
    $rows = [Collections.Generic.List[string]]::new()
    $found = $false
    foreach ($l in (Read-Log)) { if ($l.Split(',')[0] -eq $LogKey) { $rows.Add($row); $found = $true } else { $rows.Add($l) } }
    if (-not $found) { $rows.Add($row) }
    Write-SafeFile $LogPath ((([string[]](@($Header) + $rows)) -join "`r`n") + "`r`n")
}

# ---------- الملخص اليومي ----------
# لكل يوم: ثواني التشغيل والاستهلاك والتكلفة. اللي بعد نص الليل بينحسب عاليوم الجديد.
$script:Days = @{}
$DailyText = Read-SafeText $DailyPath { param($x) $x.StartsWith('التاريخ') }
if ($DailyText) {   # إذا الملف والنسخة الاحتياطية خربانين، بنرجع نبنيه من سجل التشغيلات (تحت)
    foreach ($l in ((Split-Lines $DailyText) | Select-Object -Skip 1)) {
        $c = $l.Split(',')
        if ($c.Count -ge 6 -and $c[0] -match '^\d{4}-\d{2}-\d{2}$') {
            $script:Days[$c[0]] = @{ Sec = [double]::Parse($c[2], $inv) * 3600; Wh = [double]::Parse($c[4], $inv) * 1000; Cost = [double]::Parse($c[5], $inv) }
        }
    }
} else {
    foreach ($l in (Read-Log)) {
        $c = $l.Split(',')
        if ($c.Count -ge 10 -and $c[0].Length -ge 10) {
            $k = $c[0].Substring(0, 10)
            if (-not $script:Days.ContainsKey($k)) { $script:Days[$k] = @{ Sec = 0.0; Wh = 0.0; Cost = 0.0 } }
            $script:Days[$k].Sec  += [double]::Parse($c[2], $inv) * 3600
            $script:Days[$k].Wh   += [double]::Parse($c[8], $inv) * 1000
            $script:Days[$k].Cost += [double]::Parse($c[9], $inv)
        }
    }
}

function Get-DayKey($d) { $d.ToString("yyyy-MM-dd", $inv) }

function Add-ToToday($wh, $sec, $cost) {
    $k = Get-DayKey (Get-Date)
    if (-not $script:Days.ContainsKey($k)) { $script:Days[$k] = @{ Sec = 0.0; Wh = 0.0; Cost = 0.0 } }
    $script:Days[$k].Wh += $wh; $script:Days[$k].Sec += $sec; $script:Days[$k].Cost += $cost
}

# مجموع آخر N يوم (مع اليوم)، أو الشهر الحالي
function Get-Period($days) {
    $from = Get-DayKey ((Get-Date).Date.AddDays(-($days - 1)))
    $r = @{ Sec = 0.0; Wh = 0.0; Cost = 0.0 }
    foreach ($k in $script:Days.Keys) { if ($k -ge $from) { $r.Sec += $script:Days[$k].Sec; $r.Wh += $script:Days[$k].Wh; $r.Cost += $script:Days[$k].Cost } }
    $r
}
function Get-Month {
    $mo = (Get-Date).ToString("yyyy-MM", $inv)
    $r = @{ Sec = 0.0; Wh = 0.0; Cost = 0.0 }
    foreach ($k in $script:Days.Keys) { if ($k.StartsWith($mo)) { $r.Sec += $script:Days[$k].Sec; $r.Wh += $script:Days[$k].Wh; $r.Cost += $script:Days[$k].Cost } }
    $r
}

function Format-Row($label, $dayName, $pr) {
    $hh = $pr.Sec / 3600; $kw = $pr.Wh / 1000
    $av = if ($hh -gt 0) { $pr.Wh / $hh } else { 0 }
    @($label, $dayName, $hh.ToString("0.0000", $inv), $av.ToString("0", $inv), $kw.ToString("0.00000", $inv), $pr.Cost.ToString("0.0000", $inv)) -join ','
}

function Save-Daily {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add($DailyHeader)
    foreach ($k in ($script:Days.Keys | Sort-Object)) {
        $dd = [datetime]::ParseExact($k, "yyyy-MM-dd", $inv)
        $lines.Add((Format-Row $k $DayNames[[int]$dd.DayOfWeek] $script:Days[$k]))
    }
    $lines.Add("")
    $lines.Add("الملخص,,ساعات التشغيل,متوسط السحب (واط),الاستهلاك (kWh),التكلفة ($CsvCurrency)")
    $lines.Add((Format-Row "آخر 7 أيام" "" (Get-Period 7)))
    $lines.Add((Format-Row "آخر 10 أيام" "" (Get-Period 10)))
    $lines.Add((Format-Row "هاد الشهر" (Get-Date).ToString("yyyy-MM", $inv) (Get-Month)))
    Write-SafeFile $DailyPath ((([string[]]$lines) -join "`r`n") + "`r`n")
}

# ---------- صفحة الملخص المرتبة (بتنفتح بالمتصفح) ----------
$ReportPath = Join-Path $Dir (L "الملخص اليومي.html")
$MonthNames = (L "يناير"), (L "فبراير"), (L "مارس"), (L "أبريل"), (L "مايو"), (L "يونيو"), (L "يوليو"), (L "أغسطس"), (L "سبتمبر"), (L "أكتوبر"), (L "نوفمبر"), (L "ديسمبر")
function Format-Dur($sec) { $m = [int][math]::Round($sec / 60); "{0}:{1:00}" -f [math]::Floor($m / 60), ($m % 60) }
function Format-Money($v) { $v.ToString("0.00", $inv) }
function Format-K($wh) { ($wh / 1000).ToString($(if ($wh -lt 10000) { "0.00" } else { "0.0" }), $inv) }
function Get-Html($s) { [System.Net.WebUtility]::HtmlEncode([string]$s) }
function Get-Range($fromKey, $toKey) {
    $r = @{ Sec = 0.0; Wh = 0.0; Cost = 0.0; N = 0 }
    foreach ($k in $script:Days.Keys) { if ($k -ge $fromKey -and $k -le $toKey) { $r.Sec += $script:Days[$k].Sec; $r.Wh += $script:Days[$k].Wh; $r.Cost += $script:Days[$k].Cost; $r.N++ } }
    $r
}
# مقارنة هاد الشهر بنفس الفترة من الشهر الماضي (من 1 لنفس اليوم)، وتوقع آخر الشهر
function Get-CompareHtml {
    $now = (Get-Date).Date
    $m0 = New-Object DateTime($now.Year, $now.Month, 1); $p0 = $m0.AddMonths(-1)
    $pDays = [DateTime]::DaysInMonth($p0.Year, $p0.Month); $cDays = [DateTime]::DaysInMonth($now.Year, $now.Month)
    $cur = Get-Range (Get-DayKey $m0) (Get-DayKey $now)
    $prevSame = Get-Range (Get-DayKey $p0) (Get-DayKey $p0.AddDays([math]::Min($now.Day, $pDays) - 1))
    $prevFull = Get-Range (Get-DayKey $p0) (Get-DayKey $m0.AddDays(-1))
    $pName = "$($MonthNames[$p0.Month - 1])"; $cName = "$($MonthNames[$now.Month - 1])"
    $head = "<section class='cmp'><h2>$(L 'مقارنة مع الشهر الماضي')<span>$((L 'من 1 لـ {0} بكل شهر') -f $now.Day)</span></h2>"
    if ($prevFull.N -eq 0) { return $head + "<p class='empty'>$((L 'لسا ما في بيانات لشهر {0}. المقارنة بتطلع لما يصير في شهر كامل محسوب.') -f $pName)</p></section>" }
    $avW = { param($r) if ($r.Sec -gt 0) { $r.Wh / ($r.Sec / 3600) } else { 0 } }
    $diff = {
        param($a, $b, $txt)
        if ($b -le 0) { return "<td class='dd'>—</td>" }
        $pc = 100 * ($a - $b) / $b
        $cls = if ([math]::Abs($pc) -lt 3) { "eq" } elseif ($pc -gt 0) { "up" } else { "down" }
        $arrow = if ($cls -eq "eq") { "≈" } elseif ($cls -eq "up") { "▲" } else { "▼" }
        "<td class='dd $cls'><b>$arrow $([math]::Abs([math]::Round($pc)))%</b> <span>$txt</span></td>"
    }
    $rows = @(
        @("$(L 'التكلفة') ($Currency)", (Format-Money $cur.Cost), (Format-Money $prevSame.Cost), (& $diff $cur.Cost $prevSame.Cost ($(if ($cur.Cost -ge $prevSame.Cost) { L "أكثر بـ {0} {1}" } else { L "أقل بـ {0} {1}" }) -f (Format-Money ([math]::Abs($cur.Cost - $prevSame.Cost))), $Currency))),
        @((L "الاستهلاك (كيلوواط)"), (Format-K $cur.Wh), (Format-K $prevSame.Wh), (& $diff $cur.Wh $prevSame.Wh "")),
        @((L "التشغيل (ساعة:دقيقة)"), (Format-Dur $cur.Sec), (Format-Dur $prevSame.Sec), (& $diff $cur.Sec $prevSame.Sec "")),
        @((L "متوسط السحب (واط)"), ([math]::Round((& $avW $cur))), ([math]::Round((& $avW $prevSame))), (& $diff (& $avW $cur) (& $avW $prevSame) "")),
        @((L "أيام اشتغل فيها الجهاز"), $cur.N, $prevSame.N, "<td class='dd'></td>")
    )
    $tb = ($rows | ForEach-Object { "<tr><td class='lb'>$($_[0])</td><td><b>$($_[1])</b></td><td>$($_[2])</td>$($_[3])</tr>" }) -join ""
    $proj = $cur.Cost / $now.Day * $cDays
    $mx = [math]::Max([math]::Max($cur.Cost, $prevSame.Cost), 0.0001)
    $bars = "<div class='bars'><div><span>$cName</span><i style='width:$([math]::Round(100 * $cur.Cost / $mx))%' class='c1'></i><b>$(Format-Money $cur.Cost)</b></div>" +
            "<div><span>$pName</span><i style='width:$([math]::Round(100 * $prevSame.Cost / $mx))%' class='c2'></i><b>$(Format-Money $prevSame.Cost)</b></div></div>"
    $head + $bars +
    "<table><thead><tr><th></th><th>$((L '{0} (لحد اليوم)') -f $cName)</th><th>$((L '{0} (نفس الفترة)') -f $pName)</th><th>$(L 'الفرق')</th></tr></thead><tbody>$tb</tbody></table>" +
    "<div class='notes'><div>$((L 'شهر {0} كامل') -f $pName)<b>$(Format-Money $prevFull.Cost) $Currency</b><span>$(Format-K $prevFull.Wh) $(L 'كيلوواط')</span></div>" +
    "<div>$((L 'توقع شهر {0} كامل') -f $cName)<b>$(Format-Money $proj) $Currency</b><span>$(L 'إذا ضل الاستخدام بنفس المعدل')</span></div></div></section>"
}
# انقطاعات آخر 30 يوم
function Get-OutageHtml {
    $from = (Get-Date).Date.AddDays(-29)
    $list = @($script:Outages | Where-Object { $_.Cut -ge $from } | Sort-Object Cut -Descending)
    if (-not $list.Count) { return "" }
    $tot = 0.0; foreach ($o in $list) { $tot += $o.Min }
    $rows = ($list | Select-Object -First 20 | ForEach-Object {
        $bk = if ($_.Back.Date -ne $_.Cut.Date) { $_.Back.ToString("dd/MM", $inv) + " " } else { "" }
        "<tr><td class='d'><b>$($_.Cut.ToString("dd/MM/yyyy", $inv))</b></td><td>$(Get-Html (Format-ClockUi $_.Cut))</td><td>$bk$(Get-Html (Format-ClockUi $_.Back))</td><td>$(Format-Dur ($_.Min * 60))</td></tr>"
    }) -join ''
    "<section><h2>$(L 'انقطاعات الكهرباء')<span>$((L 'آخر 30 يوم: {0} انقطاع، مجموعها {1} (ساعة:دقيقة)') -f $list.Count, (Format-Dur ($tot * 60)))</span></h2>" +
    "<table><thead><tr><th>$(L 'التاريخ')</th><th>$(L 'انقطعت')</th><th>$(L 'رجع الجهاز')</th><th>$(L 'المدة (ساعة:دقيقة)')</th></tr></thead><tbody>$rows</tbody></table>" +
    "<footer>$(L 'القراءات محفوظة لحد آخر 10 ثواني قبل كل انقطاع.')</footer></section>"
}
function Export-DailyHtml {
    $today = Get-DayKey (Get-Date)
    $card = {
        param($title, $sub, $pr)
        $av = if ($pr.Sec -gt 0) { [math]::Round($pr.Wh / ($pr.Sec / 3600)) } else { 0 }
        "<div class='card'><div class='ct'>$title<span>$sub</span></div><div class='cost'>$(Format-Money $pr.Cost)<small> $Currency</small></div>" +
        "<div class='meta'><div><b>$(Format-K $pr.Wh)</b>$(L 'كيلوواط')</div><div><b>$(Format-Dur $pr.Sec)</b>$(L 'ساعة تشغيل')</div><div><b>$av</b>$(L 'واط متوسط')</div></div></div>"
    }
    $tp = if ($script:Days.ContainsKey($today)) { $script:Days[$today] } else { @{ Sec = 0.0; Wh = 0.0; Cost = 0.0 } }
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append((& $card (L "اليوم") (Get-Html (L $DayNames[[int](Get-Date).DayOfWeek])) $tp))
    [void]$sb.Append((& $card (L "آخر 7 أيام") "" (Get-Period 7)))
    [void]$sb.Append((& $card (L "آخر 10 أيام") "" (Get-Period 10)))
    [void]$sb.Append((& $card (L "هاد الشهر") $MonthNames[(Get-Date).Month - 1] (Get-Month)))
    $cards = $sb.ToString()

    $maxCost = 0.0; foreach ($k in $script:Days.Keys) { if ($script:Days[$k].Cost -gt $maxCost) { $maxCost = $script:Days[$k].Cost } }
    $months = $script:Days.Keys | Sort-Object -Descending | Group-Object { $_.Substring(0, 7) }
    $tables = New-Object Text.StringBuilder
    foreach ($g in $months) {
        $y = [int]$g.Name.Substring(0, 4); $mo = [int]$g.Name.Substring(5, 2)
        $tot = @{ Sec = 0.0; Wh = 0.0; Cost = 0.0 }
        $rows = New-Object Text.StringBuilder
        foreach ($k in $g.Group) {
            $d = $script:Days[$k]; $dd = [datetime]::ParseExact($k, "yyyy-MM-dd", $inv)
            $tot.Sec += $d.Sec; $tot.Wh += $d.Wh; $tot.Cost += $d.Cost
            $av = if ($d.Sec -gt 0) { [math]::Round($d.Wh / ($d.Sec / 3600)) } else { 0 }
            $pct = if ($maxCost -gt 0) { [math]::Round(100 * $d.Cost / $maxCost) } else { 0 }
            $cls = if ($k -eq $today) { " class='today'" } else { "" }
            $tag = if ($k -eq $today) { "<span class='tag'>$(L 'اليوم')</span>" } elseif ($maxCost -gt 0 -and $d.Cost -eq $maxCost -and $script:Days.Count -gt 1) { "<span class='tag hi'>$(L 'الأعلى')</span>" } else { "" }
            [void]$rows.Append("<tr$cls><td class='d'><b>$($dd.ToString("dd/MM/yyyy", $inv))</b>$tag</td><td class='m'>$(L $DayNames[[int]$dd.DayOfWeek])</td>" +
                "<td>$(Format-Dur $d.Sec)</td><td>$av</td><td>$(Format-K $d.Wh)</td>" +
                "<td><div class='c'><b>$(Format-Money $d.Cost)</b><div class='bar'><i style='width:$pct%'></i></div></div></td></tr>")
        }
        $tav = if ($tot.Sec -gt 0) { [math]::Round($tot.Wh / ($tot.Sec / 3600)) } else { 0 }
        [void]$tables.Append("<section><h2>$($MonthNames[$mo - 1]) <span class='yr'>$y</span> <span class='yr'>($("{0:00}" -f $mo)/$y)</span> <span>$((L '{0} يوم') -f $g.Count)</span></h2><table><thead><tr><th>$(L 'التاريخ')</th><th>$(if ($IsRtl) { 'اليوم' } else { 'Day' })</th><th>$(L 'التشغيل (ساعة:دقيقة)')</th><th>$(L 'متوسط السحب (واط)')</th><th>$(L 'الاستهلاك (كيلوواط)')</th><th>$(L 'التكلفة') ($Currency)</th></tr></thead><tbody>" +
            $rows.ToString() + "</tbody><tfoot><tr><td colspan='2'>$(L 'مجموع الشهر')</td><td>$(Format-Dur $tot.Sec)</td><td>$tav</td><td>$(Format-K $tot.Wh)</td><td><b>$(Format-Money $tot.Cost)</b></td></tr></tfoot></table></section>")
    }
    if (-not $script:Days.Count) { [void]$tables.Append("<p class='empty'>$(L 'لسا ما في أيام محسوبة.')</p>") }
    $now = Get-Date
    $html = @"
<!DOCTYPE html><html lang="$($script:Lang)" dir="$(if ($IsRtl) { 'rtl' } else { 'ltr' })"><head><meta charset="utf-8"><title>$(L 'الملخص اليومي') - $(L 'عداد الكهرباء')</title>
<style>
:root{--bg:#1B2529;--cell:#0F1619;--line:#2E3D43;--text:#E9EDE6;--muted:#8C9EA3;--amber:#E8B04A;--bar:#C98F2C;--red:#B23A2E}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--text);font:15px/1.5 "Segoe UI",Tahoma,sans-serif}
main{max-width:920px;margin:0 auto;padding:32px 24px 48px}
header{display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:8px;border-bottom:1px solid var(--line);padding-bottom:14px;margin-bottom:22px}
h1{margin:0;font-size:26px}header p{margin:0;color:var(--muted);font-size:13px}
.num,.cost,td,tfoot{font-family:Bahnschrift,"Segoe UI",sans-serif;font-variant-numeric:tabular-nums}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px;margin-bottom:30px}
.card{background:var(--cell);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.card:first-child{border-color:var(--amber)}
.ct{color:var(--muted);font-size:13px}.ct span{margin-inline-start:6px;opacity:.75}
.cost{font-size:30px;font-weight:600;margin:2px 0}.cost small{font-size:14px;color:var(--muted);font-family:"Segoe UI"}
.meta{display:flex;gap:14px;color:var(--muted);font-size:11.5px;margin-top:6px}.meta div{display:flex;flex-direction:column;white-space:nowrap}.meta b{color:var(--text);font-weight:600;font-size:14px;font-family:Bahnschrift,"Segoe UI"}
section{margin-bottom:28px}h2{font-size:18px;margin:0 0 10px}h2 span{color:var(--muted);font-size:13px;font-weight:400;margin-inline-start:10px}h2 .yr{color:var(--text);font-size:18px;font-weight:600;margin-inline-start:4px;font-family:Bahnschrift}
table{width:100%;border-collapse:collapse;background:var(--cell);border:1px solid var(--line);border-radius:10px;overflow:hidden}
th{color:var(--muted);font-weight:400;font-size:12.5px;text-align:start;padding:10px 12px;border-bottom:1px solid var(--line)}
td{padding:9px 12px;border-bottom:1px solid #1d282c;white-space:nowrap}tbody tr:hover{background:#162024}
td.d{font-family:"Segoe UI"}td.d b{font-family:Bahnschrift;font-size:15px;direction:ltr;unicode-bidi:isolate}td.m{color:var(--muted);font-family:"Segoe UI"}
.c{display:flex;align-items:center;gap:12px}.c b{min-width:52px}
.bar{width:140px;height:8px;background:#1d282c;border-radius:4px;overflow:hidden}.bar i{display:block;height:100%;background:var(--bar);border-radius:4px}
tr.today{background:#1f2a1f22}tr.today .bar i{background:var(--amber)}
.tag{font-size:11px;background:var(--amber);color:var(--bg);border-radius:4px;padding:1px 6px;margin-inline-start:8px;font-weight:600}.tag.hi{background:var(--red);color:var(--text)}
tfoot td{color:var(--text);font-weight:600;border-top:1px solid var(--line);border-bottom:0;font-family:"Segoe UI"}
.empty{color:var(--muted)}
.cmp table td{font-family:Bahnschrift,"Segoe UI"}.cmp td.lb{font-family:"Segoe UI";color:var(--muted)}
.dd b{font-weight:600}.dd span{color:var(--muted);font-size:12px;margin-inline-start:6px}.dd.up b{color:#E5553F}.dd.down b{color:#8DBF8B}.dd.eq b{color:var(--muted)}
.bars{margin:0 0 12px;display:grid;gap:6px}.bars div{display:grid;grid-template-columns:110px 1fr 70px;align-items:center;gap:10px}.bars span{color:var(--muted);font-size:13px}
.bars i{display:block;height:12px;border-radius:4px;min-width:2px}.bars i.c1{background:var(--amber)}.bars i.c2{background:#5E6E74}.bars b{font-family:Bahnschrift}
.notes{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:12px}.notes div{background:var(--cell);border:1px solid var(--line);border-radius:10px;padding:10px 14px;color:var(--muted);font-size:13px}
.notes b{display:block;color:var(--text);font-size:20px;font-family:Bahnschrift;margin:2px 0}.notes span{font-size:12px}footer{color:var(--muted);font-size:12px;margin-top:10px}
.print{margin-inline-start:14px;background:none;border:1px solid var(--line);color:var(--text);border-radius:6px;padding:4px 12px;font:13px "Segoe UI";cursor:pointer}
@page{size:A4;margin:14mm 12mm}
@media print{.dd.down b{color:#3d7a3a}.cmp{break-inside:avoid}:root{--bg:#fff;--cell:#fff;--line:#cfd6d8;--text:#111;--muted:#5b6b70;--bar:#C98F2C;--amber:#C98F2C}
body{-webkit-print-color-adjust:exact;print-color-adjust:exact;font-size:12.5px}main{padding:0;max-width:none}.print{display:none}
td{border-bottom:1px solid #e6eaeb;padding:6px 10px}tbody tr:hover{background:none}tr.today{background:#fbf3e3}.bar{background:#eef1f2}
section{break-inside:auto}h2{break-after:avoid}tr{break-inside:avoid}thead{display:table-header-group}.cards{grid-template-columns:repeat(2,1fr)}.cost{font-size:24px}table{border-radius:0}}
</style></head><body><main>
<header><h1>$(L 'الملخص اليومي')</h1><p>$(L 'آخر تحديث') $($now.ToString("dd/MM/yyyy", $inv)) $(Get-Html (Format-ClockUi $now)) · $(L 'سعر الكيلو') $(Get-Html $script:Price) $Currency<button class="print" onclick="print()">$(L 'طباعة')</button></p></header>
<div class="cards">$cards</div>
$(Get-CompareHtml)
$(Get-OutageHtml)
$($tables.ToString())
<footer>$(L 'التكلفة محسوبة بسعر الكيلو وقت الاستهلاك. الأرقام الكاملة بملف «الملخص اليومي.csv».')</footer>
<footer>© $OwnerYear $OwnerName · $(L 'مفتوح المصدر برخصة MIT') · <bdi dir="ltr">$OwnerPhone</bdi></footer>
</main></body></html>
"@
    try { [IO.File]::WriteAllText($ReportPath, $html, $Utf8Bom); $true } catch { $false }
}
$PdfPath = Join-Path $Dir (L "الملخص اليومي.pdf")
function Get-BrowserExe {
    foreach ($b in @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
                    "$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe", "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe")) {
        if ($b -and (Test-Path $b)) { return $b }
    }
    $null
}
# العدّاد شغّال بصلاحيات أدمن: الملفات بتنفتح عن طريق explorer عشان البرنامج اللي بيفتحها يشتغل بصلاحيات المستخدم العادية
function Open-AsUser([string]$path) { Start-Process explorer.exe -ArgumentList ('"' + $path + '"') }
# بيطبع صفحة الملخص لملف PDF (عن طريق Edge بدون ما يفتح نافذة) وبيفتحه
function Export-DailyPdf {
    [void](Save-All)
    if (-not (Export-DailyHtml)) { return (L "ما قدرت أجهّز الملخص") }
    $br = Get-BrowserExe
    if (-not $br) { Open-AsUser $ReportPath; return (L "ما لقيت Edge. اطبع الصفحة PDF من المتصفح (Ctrl+P)") }
    $out = $PdfPath
    try { if (Test-Path $out) { Remove-Item $out -Force -ErrorAction Stop } } catch { $out = Join-Path $Dir ((L "الملخص اليومي {0}.pdf") -f (Get-Date).ToString("yyyy-MM-dd HHmmss", $inv)) }
    $tmpOut = Join-Path $env:TEMP "pm_summary.pdf"; Remove-Item $tmpOut -Force -ErrorAction SilentlyContinue
    $prof = Join-Path $env:TEMP "pm_pdf_profile"
    $url = ([Uri]$ReportPath).AbsoluteUri
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $pr = Start-Process $br -ArgumentList "--headless=new", "--disable-gpu", "--no-first-run", "--no-pdf-header-footer", "--user-data-dir=`"$prof`"", "--print-to-pdf=`"$tmpOut`"", $url -PassThru -WindowStyle Hidden
        [void]$pr.WaitForExit(30000)
    } catch {}
    $form.Cursor = [System.Windows.Forms.Cursors]::Default
    if (-not (Test-Path $tmpOut) -or (Get-Item $tmpOut).Length -lt 1000) { return (L "ما زبط التصدير. افتح الملخص واطبعه PDF (Ctrl+P)") }
    Move-Item $tmpOut $out -Force
    Open-AsUser $out
    $null
}

function Open-DailyReport { [void](Save-All); if (Export-DailyHtml) { Open-AsUser $ReportPath } else { Open-AsUser $DailyPath } }

function Save-All {
    if (Get-Command Save-GameSession -ErrorAction SilentlyContinue) { Save-GameSession }
    $a = Save-Log; $b = Save-Daily
    $script:Saved = ($a -and $b)
    if ($script:Saved) { $script:LastSavedAt = Get-Date }
    $script:Saved
}

# =====================================================================
#  الواجهة: عدّاد كهربا. الأرقام على شكل عجلات العدّاد، والقروش بالأحمر
# =====================================================================
function New-Color($hex) { [System.Drawing.ColorTranslator]::FromHtml($hex) }
$C = @{
    Bg     = New-Color "#1B2529"   # جسم العدّاد
    Line   = New-Color "#2E3D43"
    Text   = New-Color "#E9EDE6"
    Muted  = New-Color "#8C9EA3"
    Cell   = New-Color "#0F1619"   # عجلات الأرقام
    Red    = New-Color "#B23A2E"   # عجلة القروش
    Amber  = New-Color "#E8B04A"
    Hot    = New-Color "#E5553F"
    Cpu    = New-Color "#6FA3C7"
    Gpu    = New-Color "#E8B04A"
    Mon    = New-Color "#8DBF8B"
    Rest   = New-Color "#5E6E74"
    Bar    = New-Color "#C98F2C"   # أعمدة الرسم البياني
    BarHi  = New-Color "#E8B04A"
}

$numFamily = if ((New-Object System.Drawing.Text.InstalledFontCollection).Families.Name -contains "Bahnschrift") { "Bahnschrift" } else { "Segoe UI" }
$F = @{
    Title  = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
    Label  = New-Object System.Drawing.Font("Segoe UI", 9.5)
    Small  = New-Object System.Drawing.Font("Segoe UI", 8.5)
    Wheel  = New-Object System.Drawing.Font($numFamily, 22, [System.Drawing.FontStyle]::Bold)
    Big    = New-Object System.Drawing.Font($numFamily, 24, [System.Drawing.FontStyle]::Bold)
    Num    = New-Object System.Drawing.Font($numFamily, 11)
    NumB   = New-Object System.Drawing.Font($numFamily, 11, [System.Drawing.FontStyle]::Bold)
    Tiny   = New-Object System.Drawing.Font($numFamily, 8.5)
}

$W = 340; $W0 = $W; $H = 660; $HFull = 660; $HCompact = 182
$form = New-Object System.Windows.Forms.Form
$form.Text = (L "عدّاد الكهرباء")
$form.FormBorderStyle = "None"
$form.ClientSize = New-Object System.Drawing.Size($W, $H)
$form.StartPosition = "Manual"
$wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$form.Location = New-Object System.Drawing.Point(($wa.Right - $W - 16), ($wa.Bottom - $H - 16))
$form.TopMost = $true
$form.ShowInTaskbar = $false
$form.BackColor = $C.Bg
$form.GetType().GetProperty("DoubleBuffered", [Reflection.BindingFlags]"NonPublic,Instance").SetValue($form, $true, $null)

# الأماكن كلها مكتوبة للعربي، وبالإنجليزي بتنقلب مثل المراية
function Get-Mx([float]$x, [float]$w) { if ($IsRtl) { $x } else { $W0 - $x - $w } }
# كتابة نص من اليمين لليسار داخل مستطيل ("right" = بداية السطر)
function Draw-Text($g, [string]$text, $font, $color, [float]$x, [float]$y, [float]$w, [float]$h, [string]$align = 'right') {
    $sf = New-Object System.Drawing.StringFormat
    $sf.FormatFlags = [System.Drawing.StringFormatFlags]::NoWrap
    if ($IsRtl) { $sf.FormatFlags = $sf.FormatFlags -bor [System.Drawing.StringFormatFlags]::DirectionRightToLeft } else { $x = Get-Mx $x $w }
    $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    $sf.Alignment = switch ($align) { 'left' { [System.Drawing.StringAlignment]::Far } 'center' { [System.Drawing.StringAlignment]::Center } default { [System.Drawing.StringAlignment]::Near } }
    $br = New-Object System.Drawing.SolidBrush($color)
    $g.DrawString($text, $font, $br, (New-Object System.Drawing.RectangleF($x, $y, $w, $h)), $sf)
    $br.Dispose(); $sf.Dispose()
}
function New-RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $gp.AddArc($x, $y, $d, $d, 180, 90); $gp.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $gp.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $gp.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $gp.CloseFigure(); $gp
}
function Fill-Round($g, $color, $x, $y, $w, $h, $r) { $br = New-Object System.Drawing.SolidBrush($color); $gp = New-RoundRect $x $y $w $h $r; $g.FillPath($br, $gp); $gp.Dispose(); $br.Dispose() }
function Draw-Line($g, $y) { $pen = New-Object System.Drawing.Pen($C.Line); $g.DrawLine($pen, 20, $y, $W - 20, $y); $pen.Dispose() }
function Get-TempColor($t) { if ($t -ge 85) { $C.Hot } elseif ($t -ge 70) { $C.Amber } else { $C.Text } }
function Format-Kwh($v) { if ($v -lt 10) { $v.ToString("0.000", $inv) } else { $v.ToString("0.00", $inv) } }

# آخر 10 أيام للرسم: من الأقدم للأحدث
function Get-ChartDays {
    $list = @()
    for ($j = 9; $j -ge 0; $j--) {
        $dd = (Get-Date).Date.AddDays(-$j); $k = Get-DayKey $dd
        $has = $script:Days.ContainsKey($k)
        $list += @{ Date = $dd; Cost = $(if ($has) { $script:Days[$k].Cost } else { 0.0 }); Wh = $(if ($has) { $script:Days[$k].Wh } else { 0.0 }); Has = $has; Today = ($j -eq 0) }
    }
    ,$list
}
# عمود مدوّر من فوق ومربّع عند خط الأساس
function New-TopRoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
    $r = [math]::Min($r, [math]::Min($w / 2, $h))
    if ($r -lt 1) { $gp.AddRectangle((New-Object System.Drawing.RectangleF($x, $y, $w, $h))); return $gp }
    $gp.AddArc($x, $y, $r * 2, $r * 2, 180, 90)
    $gp.AddArc($x + $w - $r * 2, $y, $r * 2, $r * 2, 270, 90)
    $gp.AddLine($x + $w, $y + $r, $x + $w, $y + $h)
    $gp.AddLine($x + $w, $y + $h, $x, $y + $h)
    $gp.CloseFigure(); $gp
}
$ChartTop = 486; $ChartBase = 560; $ChartX = 20; $SlotW = 30
$script:HoverIdx = -1

# آخر قراءة (للرسم)
$script:Now = @{ Cpu = $null; Gpu = $null; Total = 0.0; CpuT = $null; Items = $script:ItemsW; Rest = $script:RestW; FromBattery = $false }
$script:Saved = $true; $script:LastSavedAt = $null
$script:Notice = $null; $script:NoticeUntil = [datetime]::MinValue
$script:EditingPrice = $false

# عجلات العدّاد: تكلفة اليوم (بتنرسم بالوضع الكامل والمصغّر)
function Draw-Register($g, [float]$top) {
    # ---- تكلفة اليوم: عجلات العدّاد ----
    $today = Get-Period 1
    $overDay = $script:Alerts.DayOn -and (Get-Period 1).Cost -ge [double]$script:Alerts.DayLimit
    if ($overDay) { Draw-Text $g ((L "تكلفة اليوم فوق الحد ({0} {1})") -f ([double]$script:Alerts.DayLimit).ToString("0.##", $inv), $Currency) $F.Label $C.Hot 20 $top 300 20 }
    else { Draw-Text $g (L "تكلفة اليوم") $F.Label $C.Muted 20 $top 300 20 }
    $val = [math]::Min($today.Cost, 9999.99)
    $digits = $val.ToString("0000.00", $inv).Replace(".", "")
    $cw = 36; $ch = 52; $gap = 4; $dot = 12
    $total = 6 * $cw + 4 * $gap + $dot
    $xa = $W - 20 - $total; $x0 = Get-Mx $xa $total; $y0 = $top + 24   # العجلات بتنتقل كلها، بس ترتيب الأرقام ما بينقلب
    $leading = $true
    for ($i = 0; $i -lt 6; $i++) {
        $x = $x0 + $i * ($cw + $gap); if ($i -ge 4) { $x += $dot - $gap }
        $isCents = $i -ge 4
        Fill-Round $g $(if ($isCents) { $C.Red } else { $C.Cell }) $x $y0 $cw $ch 5
        # خط العجلة بالنص
        $wp = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(40, 0, 0, 0)); $g.DrawLine($wp, $x + 3, $y0 + $ch / 2, $x + $cw - 3, $y0 + $ch / 2); $wp.Dispose()
        $d = $digits[$i]
        if ($i -lt 3 -and $d -eq '0' -and $leading) { $col = [System.Drawing.Color]::FromArgb(70, $C.Text) } else { $leading = $false; $col = $C.Text }
        Draw-Text $g ([string]$d) $F.Wheel $col (Get-Mx $x $cw) ($y0 + 1) $cw $ch 'center'
        if ($i -eq 3) { $br = New-Object System.Drawing.SolidBrush($C.Muted); $g.FillEllipse($br, $x + $cw + ($dot - 4) / 2, $y0 + $ch - 9, 4, 4); $br.Dispose() }
    }
    Draw-Text $g $Currency $F.Label $C.Muted 20 ($y0 + 14) ($xa - 26) 24 'left'
    Draw-Text $g ((L "استهلاك اليوم  {0} كيلوواط") -f (Format-Kwh ($today.Wh / 1000))) $F.Small $C.Muted 20 ($top + 82) 300 18

}
# عنوان "السحب الآن" مع حالة البطارية للابتوب
function Get-NowLabel {
    $bt = $script:Bat
    if (-not $bt) { return (L "السحب الآن") }
    $lrm = [string][char]0x200E   # بيخلي علامة % يمين الرقم بالنص العربي
    $pc = if ($null -ne $bt.Pct -and -not $IsRtl) { " {0:N0}%" -f $bt.Pct } elseif ($null -ne $bt.Pct) { " " + $lrm + ("{0:N0}%" -f $bt.Pct) + [string][char]0x200F } else { "" }
    if ($script:Now.FromBattery) { return ((L "من البطارية، باقي{0}") -f $pc) }
    if ($script:Now.Charge -ge 0.5) { return ($(if ($script:Now.ChargeGuess) { L "للشحن حوالي {0:N0} واط، وصل{1}" } else { L "منها {0:N0} واط للشحن، البطارية{1}" }) -f $script:Now.Charge, $pc) }
    if ($bt.Online) { return ((L "عالشاحن، البطارية{0}") -f $pc) }
    (L "السحب الآن")
}
function Get-ItemsLabel {
    if ($script:Items.Count -eq 1) { $n = Get-PartLabel $script:Items[0].Name; if ($n.Length -gt 7) { $n.Substring(0, 7) } else { $n } } else { (L "قطع") }
}
# الوضع المصغّر: تكلفة اليوم والسحب بس
function Draw-Compact($g) {
    Draw-Register $g 40
    Draw-Text $g (L "السحب الآن") $F.Label $C.Muted 160 146 160 26
    Draw-Text $g (L "واط") $F.Label $C.Muted 20 146 34 26 'left'
    Draw-Text $g ("{0:N0}" -f $script:Now.Total) $F.NumB $C.Text 54 146 100 26 'left'
}

$form.Add_Paint({    param($sender, $pe)
    $g = $pe.Graphics
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit

    # الإطار
    $pen = New-Object System.Drawing.Pen($C.Line); $g.DrawRectangle($pen, 0, 0, $W - 1, $form.ClientSize.Height - 1); $pen.Dispose()
    Draw-Text $g (L "عدّاد الكهرباء") $F.Title $C.Muted $(if ($IsRtl) { 20 } else { 120 }) 10 200 22
    if ($script:Compact) { Draw-Compact $g; return }

    Draw-Register $g 44

    # ---- سعر الكيلو ----
    Draw-Text $g (L "سعر الكيلو") $F.Label $C.Muted 200 150 120 24
    if (-not $script:EditingPrice) {
        Draw-Text $g ("{0} {1}" -f $script:Price.ToString("0.##", $inv), $Currency) $F.NumB $C.Text 66 150 130 24 'left'
    }
    Draw-Line $g 186

    # ---- السحب الآن ----
    Draw-Text $g (Get-NowLabel) $F.Label $C.Muted 130 194 190 24
    Draw-Text $g (L "واط") $F.Label $C.Muted 20 200 34 36 'left'
    Draw-Text $g ("{0:N0}" -f $script:Now.Total) $F.Big $C.Text 54 194 130 44 'left'

    # شريط توزيع السحب (من اليمين: معالج، كرت، شاشة، باقي)
    $parts = @(
        @{ N = (L "معالج"); V = $(if ($null -ne $script:Now.Cpu) { $script:Now.Cpu } else { 0 }); C = $C.Cpu },
        @{ N = (L "كرت"); V = $(if ($null -ne $script:Now.Gpu) { $script:Now.Gpu } else { 0 }); C = $C.Gpu },
        @{ N = (Get-ItemsLabel); V = $script:Now.Items; C = $C.Mon },
        @{ N = (L "باقي"); V = $script:Now.Rest; C = $C.Rest }
    )
    $sum = ($parts | ForEach-Object { $_.V } | Measure-Object -Sum).Sum
    $bx = 20; $bw = $W - 40; $by = 244
    $g.SetClip((New-RoundRect $bx $by $bw 8 4))
    $xr = $bx + $bw
    foreach ($pt in $parts) {
        $seg = if ($sum -gt 0) { $bw * $pt.V / $sum } else { 0 }
        $br = New-Object System.Drawing.SolidBrush($pt.C); $g.FillRectangle($br, [float](Get-Mx ($xr - $seg) $seg), [float]$by, [float]$seg, [float]8); $br.Dispose()
        $xr -= $seg
    }
    $g.ResetClip()
    $slot = $bw / 4
    for ($i = 0; $i -lt 4; $i++) {
        $pt = $parts[$i]; $sx = $bx + $bw - ($i + 1) * $slot
        $br = New-Object System.Drawing.SolidBrush($pt.C); $g.FillRectangle($br, [float](Get-Mx ($sx + $slot - 8) 8), [float]263, [float]8, [float]8); $br.Dispose()
        Draw-Text $g ("{0} {1:N0}" -f $pt.N, $pt.V) $F.Small $C.Muted $sx 257 ($slot - 12) 20
    }

    # ---- الحرارة ----
    Draw-Text $g (L "الحرارة") $F.Label $C.Muted 200 284 120 24
    $gpuT = if ($script:Now.Gpu) { $script:GpuTemp } else { $null }
    $tx = 20
    if ($null -ne $gpuT) { Draw-Text $g ((L "كرت °{0:N0}") -f $gpuT) $F.Label (Get-TempColor $gpuT) $tx 284 80 24 'left'; $tx += 86 }
    $ct = if ($null -ne $script:Now.CpuT) { (L "معالج °{0:N0}") -f $script:Now.CpuT } else { (L "معالج —") }
    $cc = if ($null -ne $script:Now.CpuT) { Get-TempColor $script:Now.CpuT } else { $C.Muted }
    Draw-Text $g $ct $F.Label $cc $tx 284 90 24 'left'
    Draw-Line $g 318

    # ---- جدول الفترات ----
    $colCost = 20; $colKwh = 104; $cwid = 70
    Draw-Text $g $Currency $F.Small $C.Muted $colCost 326 $cwid 18 'left'
    Draw-Text $g (L "كيلوواط") $F.Small $C.Muted $colKwh 326 $cwid 18 'left'
    $hS = [int][math]::Floor($script:Seconds / 3600); $mS = [int][math]::Floor(($script:Seconds % 3600) / 60)
    $rows = @(
        @{ L = ((L "هالتشغيلة ({0}س {1}د)") -f $hS, $mS); Wh = (Get-TotalWh); Cost = $script:Cost },
        @{ L = (L "آخر 7 أيام"); P = (Get-Period 7) },
        @{ L = (L "آخر 10 أيام"); P = (Get-Period 10) },
        @{ L = (L "هاد الشهر"); P = (Get-Month) }
    )
    $ry = 346
    foreach ($rw in $rows) {
        $wh = if ($rw.P) { $rw.P.Wh } else { $rw.Wh }
        $co = if ($rw.P) { $rw.P.Cost } else { $rw.Cost }
        Draw-Text $g $rw.L $F.Label $C.Text 180 $ry 140 24
        Draw-Text $g (Format-Kwh ($wh / 1000)) $F.Num $C.Muted $colKwh $ry $cwid 24 'left'
        Draw-Text $g $co.ToString("0.00", $inv) $F.NumB $C.Text $colCost $ry $cwid 24 'left'
        $ry += 26
    }

    # ---- الرسم البياني: تكلفة آخر 10 أيام (الأحدث عاليسار) ----
    Draw-Line $g 456
    Draw-Text $g (L "التكلفة اليومية") $F.Small $C.Muted 160 462 160 18
    Draw-Text $g $Currency $F.Small $C.Muted 20 462 80 18 'left'
    $cd = Get-ChartDays
    $mx = ($cd | ForEach-Object { $_.Cost } | Measure-Object -Maximum).Maximum
    $maxIdx = -1; for ($j = 0; $j -lt 10; $j++) { if ($cd[$j].Has -and $cd[$j].Cost -eq $mx -and $mx -gt 0) { $maxIdx = $j } }
    $plotH = $ChartBase - $ChartTop - 16; $bw = 18
    for ($j = 0; $j -lt 10; $j++) {
        $dy = $cd[$j]; $sx = $ChartX + ($W - 40) - ($j + 1) * $SlotW; $bx = $sx + ($SlotW - $bw) / 2
        if ($dy.Has -and $mx -gt 0 -and $dy.Cost -gt 0) {
            $bh = [math]::Max(2, $plotH * $dy.Cost / $mx)
            $col = if ($j -eq $script:HoverIdx) { $C.BarHi } else { $C.Bar }
            $br = New-Object System.Drawing.SolidBrush($col); $gp = New-TopRoundRect (Get-Mx $bx $bw) ($ChartBase - $bh) $bw $bh 4
            $g.FillPath($br, $gp); $gp.Dispose(); $br.Dispose()
            if ($dy.Today -or $j -eq $maxIdx) {
                Draw-Text $g $dy.Cost.ToString("0.00", $inv) $F.Tiny $C.Text ($sx - 6) ($ChartBase - $bh - 16) ($SlotW + 12) 14 'center'
            }
        }
        $lbl = if ($dy.Today) { (L "اليوم") } else { $dy.Date.Day.ToString() }
        Draw-Text $g $lbl $F.Tiny $(if ($dy.Today) { $C.Text } else { $C.Muted }) ($sx - 4) ($ChartBase + 3) ($SlotW + 8) 16 'center'
    }
    $pen = New-Object System.Drawing.Pen($C.Line); $g.DrawLine($pen, $ChartX, $ChartBase, $W - 20, $ChartBase); $pen.Dispose()

    # تلميح عند تمرير الماوس على يوم
    if ($script:HoverIdx -ge 0 -and $script:HoverIdx -lt 10) {
        $dy = $cd[$script:HoverIdx]
        $sx = $ChartX + ($W - 40) - ($script:HoverIdx + 1) * $SlotW
        $tw = 184; $th = 40
        $tx0 = [math]::Max(20, [math]::Min($W - 20 - $tw, $sx + $SlotW / 2 - $tw / 2)); $ty0 = $ChartTop - 22
        $txm = Get-Mx $tx0 $tw
        Fill-Round $g $C.Cell $txm $ty0 $tw $th 6
        $pen = New-Object System.Drawing.Pen($C.Line); $gp = New-RoundRect $txm $ty0 $tw $th 6; $g.DrawPath($pen, $gp); $gp.Dispose(); $pen.Dispose()
        $dn = "{0} {1}/{2}" -f (L $DayNames[[int]$dy.Date.DayOfWeek]), $dy.Date.Day, $dy.Date.Month
        Draw-Text $g $dn $F.Small $C.Muted ($tx0 + 8) ($ty0 + 3) ($tw - 16) 16
        $vt = if ($dy.Has) { (L "{0} {1}    {2} كيلوواط") -f $dy.Cost.ToString("0.00", $inv), $Currency, (Format-Kwh ($dy.Wh / 1000)) } else { (L "ما في قراءات") }
        Draw-Text $g $vt $F.Small $C.Text ($tx0 + 8) ($ty0 + 20) ($tw - 16) 16
    }

    # ---- سطر الحالة ----
    if ($script:Notice -and (Get-Date) -lt $script:NoticeUntil) { Draw-Text $g $script:Notice $F.Small $C.Amber 20 634 300 18 }
    elseif (-not $script:Saved) { Draw-Text $g (L "ما قدرت أحفظ. سكّر ملفات السجل من الإكسل.") $F.Small $C.Hot 20 634 300 18 }
    elseif ($script:LastSavedAt) { Draw-Text $g ((L "آخر حفظ {0}") -f (Format-ClockUi $script:LastSavedAt)) $F.Small $C.Muted 20 634 300 18 }
})

# سحب النافذة من أي مكان فاضي
$form.Add_MouseDown({
    param($sender, $me)
    if ($me.Button -eq [System.Windows.Forms.MouseButtons]::Left) {
        try { [void][PMNative]::ReleaseCapture(); [void][PMNative]::SendMessage($form.Handle, 0xA1, [IntPtr]2, [IntPtr]::Zero) } catch {}
    }
})

# تمرير الماوس على الرسم البياني
$form.Add_MouseMove({
    param($sender, $me)
    $idx = -1
    if ($me.Y -ge ($ChartTop - 4) -and $me.Y -le ($ChartBase + 20) -and $me.X -ge $ChartX -and $me.X -lt ($W - 20)) {
        $idx = [int][math]::Floor(($me.X - $ChartX) / $SlotW); if ($IsRtl) { $idx = 9 - $idx }
    }
    if ($idx -ne $script:HoverIdx) { $script:HoverIdx = $idx; $form.Invalidate() }
})
$form.Add_MouseLeave({ if ($script:HoverIdx -ne -1) { $script:HoverIdx = -1; $form.Invalidate() } })

function Set-FlatButton($b, $fore, $back, $border) {
    $b.FlatStyle = "Flat"; $b.ForeColor = $fore; $b.BackColor = $back
    $b.FlatAppearance.BorderColor = $border
    $b.FlatAppearance.MouseOverBackColor = New-Color "#26343A"
    $b.FlatAppearance.MouseDownBackColor = New-Color "#2E3D43"
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
}

# زر الإخفاء (العد بيضل شغّال)
$btnHide = New-Object System.Windows.Forms.Button
$btnHide.Text = "–"; $btnHide.Font = New-Object System.Drawing.Font("Segoe UI", 11)
$btnHide.Size = New-Object System.Drawing.Size(32, 26); $btnHide.Location = New-Object System.Drawing.Point(10, 8)
Set-FlatButton $btnHide $C.Muted $C.Bg $C.Bg
$form.Controls.Add($btnHide)
$tip = New-Object System.Windows.Forms.ToolTip
$tip.SetToolTip($btnHide, (L "إخفاء العدّاد (بيضل يحسب)"))

# زر التصغير/التكبير
$btnCompact = New-Object System.Windows.Forms.Button
$btnCompact.Font = New-Object System.Drawing.Font("Segoe MDL2 Assets", 9)
$btnCompact.Size = New-Object System.Drawing.Size(32, 26); $btnCompact.Location = New-Object System.Drawing.Point(44, 8)
Set-FlatButton $btnCompact $C.Muted $C.Bg $C.Bg
$form.Controls.Add($btnCompact)

# تعديل سعر الكيلو
$lnkPrice = New-Object System.Windows.Forms.LinkLabel
$lnkPrice.Text = (L "تعديل"); $lnkPrice.Font = $F.Label; $lnkPrice.AutoSize = $true
$lnkPrice.LinkColor = $C.Amber; $lnkPrice.ActiveLinkColor = $C.Text; $lnkPrice.LinkBehavior = "HoverUnderline"
$lnkPrice.BackColor = $C.Bg; $lnkPrice.Location = New-Object System.Drawing.Point(20, 153)
$form.Controls.Add($lnkPrice)

# تعديل القطع (تحت "السحب الآن")
$lnkParts = New-Object System.Windows.Forms.LinkLabel
$lnkParts.Text = (L "تعديل القطع"); $lnkParts.Font = $F.Small; $lnkParts.AutoSize = $true
$lnkParts.LinkColor = $C.Amber; $lnkParts.ActiveLinkColor = $C.Text; $lnkParts.LinkBehavior = "HoverUnderline"
$lnkParts.BackColor = $C.Bg; $lnkParts.RightToLeft = $RtlFlag
$form.Controls.Add($lnkParts)
$lnkParts.Location = New-Object System.Drawing.Point(($W - 20 - $lnkParts.PreferredWidth), 220)

$numPrice = New-Object System.Windows.Forms.NumericUpDown
$numPrice.DecimalPlaces = 2; $numPrice.Minimum = 0.01; $numPrice.Maximum = 10000; $numPrice.Increment = 0.5
$numPrice.Font = $F.NumB; $numPrice.BackColor = $C.Cell; $numPrice.ForeColor = $C.Text; $numPrice.BorderStyle = "FixedSingle"
$numPrice.Size = New-Object System.Drawing.Size(84, 26); $numPrice.Location = New-Object System.Drawing.Point(108, 149); $numPrice.Visible = $false
$form.Controls.Add($numPrice)

$btnSavePrice = New-Object System.Windows.Forms.Button
$btnSavePrice.Text = (L "حفظ"); $btnSavePrice.Font = $F.Label
$btnSavePrice.Size = New-Object System.Drawing.Size(48, 26); $btnSavePrice.Location = New-Object System.Drawing.Point(56, 149); $btnSavePrice.Visible = $false
Set-FlatButton $btnSavePrice $C.Bg $C.Amber $C.Amber
$btnSavePrice.FlatAppearance.MouseOverBackColor = New-Color "#F0C26A"
$form.Controls.Add($btnSavePrice)

$lnkCancel = New-Object System.Windows.Forms.LinkLabel
$lnkCancel.Text = (L "إلغاء"); $lnkCancel.Font = $F.Small; $lnkCancel.AutoSize = $true
$lnkCancel.LinkColor = $C.Muted; $lnkCancel.ActiveLinkColor = $C.Text; $lnkCancel.LinkBehavior = "HoverUnderline"
$lnkCancel.BackColor = $C.Bg; $lnkCancel.Location = New-Object System.Drawing.Point(18, 155); $lnkCancel.Visible = $false
$form.Controls.Add($lnkCancel)

function Set-PriceEditing($on) {
    $script:EditingPrice = $on
    $lnkPrice.Visible = -not $on
    $numPrice.Visible = $on; $btnSavePrice.Visible = $on; $lnkCancel.Visible = $on
    if ($on) { $numPrice.Value = [decimal]$script:Price; $numPrice.Focus(); $numPrice.Select(0, $numPrice.Text.Length) }
    $form.Invalidate()
}
function Save-Price {
    $script:Price = [double]$numPrice.Value
    Save-Settings
    $script:Notice = (L "صار سعر الكيلو {0} {1}، وبينحسب من هلأ") -f $script:Price.ToString("0.##", $inv), $Currency
    $script:NoticeUntil = (Get-Date).AddSeconds(8)
    Set-PriceEditing $false
}
$lnkPrice.Add_LinkClicked({ Set-PriceEditing $true })
$lnkCancel.Add_LinkClicked({ Set-PriceEditing $false })
$btnSavePrice.Add_Click({ Save-Price })
$numPrice.Add_KeyDown({
    param($sender, $ke)
    if ($ke.KeyCode -eq 'Enter') { $ke.SuppressKeyPress = $true; Save-Price }
    elseif ($ke.KeyCode -eq 'Escape') { $ke.SuppressKeyPress = $true; Set-PriceEditing $false }
})

# فتح الملخص اليومي
$btnDaily = New-Object System.Windows.Forms.Button
$btnDaily.Text = (L "فتح الملخص اليومي"); $btnDaily.Font = $F.Title
$btnDaily.Size = New-Object System.Drawing.Size(($W - 40 - 102), 36); $btnDaily.Location = New-Object System.Drawing.Point((20 + 102), 592)
Set-FlatButton $btnDaily $C.Text $C.Bg $C.Line
$btnDaily.Add_Click({ Open-DailyReport })
$form.Controls.Add($btnDaily)
$btnPdf = New-Object System.Windows.Forms.Button
$btnPdf.Text = (L "تصدير PDF"); $btnPdf.Font = $F.Small
$btnPdf.Size = New-Object System.Drawing.Size(94, 36); $btnPdf.Location = New-Object System.Drawing.Point(20, 592)
Set-FlatButton $btnPdf $C.Amber $C.Bg $C.Line
$btnPdf.Add_Click({
    $err = Export-DailyPdf
    if ($err) { $script:Notice = $err } else { $script:Notice = (L "انحفظ الملخص PDF بمجلد البرنامج") }
    $script:NoticeUntil = (Get-Date).AddSeconds(20); $form.Invalidate()
})
$form.Controls.Add($btnPdf)
# ---------- نافذة القطع ----------
$script:EditWork = New-Object System.Collections.ArrayList
function New-DlgLabel($text, $x, $y, $w, $h, $color, $font) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.AutoSize = $false; $l.Size = New-Object System.Drawing.Size($w, $h)
    $l.Location = New-Object System.Drawing.Point($x, $y); $l.ForeColor = $color; $l.Font = $font
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft     # بداية السطر: RightToLeft بيقلبها لليمين بالعربي
    $l.AutoEllipsis = $true
    $l
}
function New-DlgNumber($value, $x, $y) {
    $n = New-Object System.Windows.Forms.NumericUpDown
    $n.DecimalPlaces = 0; $n.Minimum = 0; $n.Maximum = 100000; $n.Increment = 1
    $n.Value = [decimal][math]::Round([double]$value)
    $n.Font = $F.Num; $n.BackColor = $C.Cell; $n.ForeColor = $C.Text; $n.BorderStyle = "FixedSingle"
    $n.Size = New-Object System.Drawing.Size(66, 26); $n.Location = New-Object System.Drawing.Point($x, $y)
    $n
}
function Render-PartRows {
    $script:PartList.SuspendLayout()
    $script:PartList.Controls.Clear()
    if ($script:EditWork.Count -eq 0) {
        $script:PartList.Controls.Add((New-DlgLabel (L "ما في قطع. ضيف قطعة من تحت.") 0 0 290 30 $C.Muted $F.Label))
    }
    foreach ($it in $script:EditWork) {
        $row = New-Object System.Windows.Forms.Panel
        $row.Size = New-Object System.Drawing.Size(290, 32); $row.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 2)
        $row.Controls.Add((New-DlgLabel (Get-PartLabel $it.Name) 0 4 140 24 $C.Text $F.Label))
        $nu = New-DlgNumber $it.Watts 146 3
        $nu.Tag = $it
        $nu.Add_ValueChanged({ $this.Tag.Watts = [double]$this.Value })
        $row.Controls.Add($nu)
        $row.Controls.Add((New-DlgLabel (L "واط") 214 4 30 24 $C.Muted $F.Small))
        $del = New-Object System.Windows.Forms.LinkLabel
        $del.Text = (L "حذف"); $del.Font = $F.Small; $del.AutoSize = $true; $del.Location = New-Object System.Drawing.Point(250, 8)
        $del.LinkColor = $C.Hot; $del.ActiveLinkColor = $C.Text; $del.LinkBehavior = "HoverUnderline"; $del.Tag = $it
        $del.Add_LinkClicked({ [void]$script:EditWork.Remove($this.Tag); Render-PartRows })
        $row.Controls.Add($del)
        $script:PartList.Controls.Add($row)
    }
    $script:PartList.ResumeLayout()
}
function Show-PartsDialog {
    $script:EditWork.Clear()
    foreach ($it in $script:Items) { [void]$script:EditWork.Add([pscustomobject]@{ Name = $it.Name; Watts = [double]$it.Watts; Internal = [bool]$it.Internal; Auto = [bool]$it.Auto }) }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = (L "القطع اللي بتنحسب")
    $dlg.FormBorderStyle = "FixedToolWindow"; $dlg.StartPosition = "Manual"; $dlg.TopMost = $true; $dlg.ShowInTaskbar = $false
    $dlg.BackColor = $C.Bg; $dlg.ForeColor = $C.Text; $dlg.Font = $F.Label
    $dlg.RightToLeft = $RtlFlag; $dlg.RightToLeftLayout = $IsRtl
    $dlg.ClientSize = New-Object System.Drawing.Size(324, 512)
    $dlg.Location = New-Object System.Drawing.Point([math]::Max(0, $form.Left - 334), [math]::Max(0, $form.Bottom - 544))
    $dlg.Add_HandleCreated({ try { $v = 1; [void][PMNative]::DwmSetWindowAttribute($this.Handle, 20, [ref]$v, 4) } catch {} })   # شريط عنوان غامق

    $dlg.Controls.Add((New-DlgLabel (L "كل قطعة إلها سحب ثابت بالواط. بتنضاف للمجموع وللتكلفة من وقت الحفظ.") 16 10 292 40 $C.Muted $F.Small))

    $script:PartList = New-Object System.Windows.Forms.FlowLayoutPanel
    $script:PartList.FlowDirection = "TopDown"; $script:PartList.WrapContents = $false; $script:PartList.AutoScroll = $true
    $script:PartList.Location = New-Object System.Drawing.Point(16, 56); $script:PartList.Size = New-Object System.Drawing.Size(308, 220)
    $script:PartList.BackColor = $C.Bg
    $dlg.Controls.Add($script:PartList)
    Render-PartRows

    # إضافة قطعة جديدة
    $dlg.Controls.Add((New-DlgLabel (L "قطعة جديدة") 16 284 292 22 $C.Muted $F.Small))
    $txtName = New-Object System.Windows.Forms.TextBox
    $txtName.Font = $F.Label; $txtName.BackColor = $C.Cell; $txtName.ForeColor = $C.Text; $txtName.BorderStyle = "FixedSingle"
    $txtName.Size = New-Object System.Drawing.Size(140, 26); $txtName.Location = New-Object System.Drawing.Point(16, 310); $txtName.MaxLength = 20
    $dlg.Controls.Add($txtName)
    $numNew = New-DlgNumber 10 162 310
    $dlg.Controls.Add($numNew)
    $dlg.Controls.Add((New-DlgLabel (L "واط") 230 311 30 24 $C.Muted $F.Small))
    $btnAdd = New-Object System.Windows.Forms.Button
    $btnAdd.Text = (L "إضافة"); $btnAdd.Font = $F.Label; $btnAdd.Size = New-Object System.Drawing.Size(56, 28); $btnAdd.Location = New-Object System.Drawing.Point(264, 309)
    Set-FlatButton $btnAdd $C.Amber $C.Bg $C.Amber
    $dlg.Controls.Add($btnAdd)
    $lblErr = New-DlgLabel "" 16 340 292 20 $C.Hot $F.Small
    $dlg.Controls.Add($lblErr)
    $addPart = {
        $nm = $txtName.Text.Trim().Replace(",", " ")
        if (-not $nm) { $lblErr.Text = (L "اكتب اسم القطعة أول."); $txtName.Focus(); return }
        [void]$script:EditWork.Add([pscustomobject]@{ Name = $nm; Watts = [double]$numNew.Value; Internal = $false; Auto = $false })
        $txtName.Text = ""; $lblErr.Text = ""; Render-PartRows; $txtName.Focus()
    }
    $btnAdd.Add_Click($addPart)
    $txtName.Add_KeyDown({ param($sender, $ke) if ($ke.KeyCode -eq 'Enter') { $ke.SuppressKeyPress = $true; & $addPart } })

    # باقي الجهاز
    $sep = New-Object System.Windows.Forms.Label; $sep.Size = New-Object System.Drawing.Size(292, 1); $sep.Location = New-Object System.Drawing.Point(16, 368); $sep.BackColor = $C.Line
    $dlg.Controls.Add($sep)
    $dlg.Controls.Add((New-DlgLabel (L "سحب إضافي غير محسوب فوق") 16 380 196 24 $C.Text $F.Small))
    $numRest = New-DlgNumber $script:RestW 214 379
    $dlg.Controls.Add($numRest)
    $dlg.Controls.Add((New-DlgLabel (L "واط") 282 380 30 24 $C.Muted $F.Small))

    # كفاءة الباور سبلاي / الشاحن
    $dlg.Controls.Add((New-DlgLabel $(if ($script:IsLaptop) { (L "كفاءة الشاحن") } else { (L "كفاءة الباور سبلاي") }) 16 414 196 24 $C.Text $F.Small))
    $numPsu = New-DlgNumber $script:PsuEff 214 413
    $numPsu.Minimum = 50; $numPsu.Maximum = 100
    if (Test-PsuCurve) { $numPsu.Enabled = $false; $tip.SetToolTip($numPsu, (L "الكفاءة عم تنحسب حسب الحمل. بتغيّرها من الإعدادات، الباور سبلاي")) }
    $dlg.Controls.Add($numPsu)
    $dlg.Controls.Add((New-DlgLabel "%" 282 414 30 24 $C.Muted $F.Small))

    # اكتشاف تلقائي
    $btnDetect = New-Object System.Windows.Forms.Button
    $btnDetect.Text = (L "اكتشاف تلقائي"); $btnDetect.Font = $F.Small; $btnDetect.Size = New-Object System.Drawing.Size(98, 34); $btnDetect.Location = New-Object System.Drawing.Point(222, 462)
    Set-FlatButton $btnDetect $C.Amber $C.Bg $C.Amber
    $btnDetect.Add_Click({
        $dlg.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $dr = Get-DetectedParts
            $merged = Merge-DetectedParts @($script:EditWork) $dr.Items
            $script:EditWork.Clear(); foreach ($it in $merged) { [void]$script:EditWork.Add($it) }
            $numRest.Value = 0; $numPsu.Value = [decimal]$dr.PsuEff
            Render-PartRows
            $lblErr.ForeColor = $C.Amber
            $lblErr.Text = (L "لقيت {0} قطع{1}{2}. راجع واكبس حفظ.") -f $dr.Items.Count, $(if ($dr.IsLaptop) { " ($(L 'لابتوب'))" } else { "" }), $(if ($dr.Online) { (L "، {0} من الإنترنت") -f $dr.Online } elseif ($dr.Offline) { (L "، بدون إنترنت") } else { "" })
        } catch { $lblErr.ForeColor = $C.Hot; $lblErr.Text = (L "ما قدرت أكتشف القطع.") }
        $dlg.Cursor = [System.Windows.Forms.Cursors]::Default
    })
    $dlg.Controls.Add($btnDetect)

    # حفظ / إلغاء
    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = (L "حفظ"); $btnOk.Font = $F.Title; $btnOk.Size = New-Object System.Drawing.Size(110, 34); $btnOk.Location = New-Object System.Drawing.Point(16, 462)
    Set-FlatButton $btnOk $C.Bg $C.Amber $C.Amber
    $btnOk.FlatAppearance.MouseOverBackColor = New-Color "#F0C26A"
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = (L "إلغاء"); $btnCancel.Font = $F.Label; $btnCancel.Size = New-Object System.Drawing.Size(80, 34); $btnCancel.Location = New-Object System.Drawing.Point(134, 462)
    Set-FlatButton $btnCancel $C.Text $C.Bg $C.Line
    $btnOk.Add_Click({
        $script:Items = @($script:EditWork | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Watts = [double]$_.Watts; Internal = [bool]$_.Internal; Auto = [bool]$_.Auto } })
        $script:RestW = [double]$numRest.Value
        $script:PsuEff = [double]$numPsu.Value
        Update-ItemsW; Save-Settings
        $script:Notice = (L "انحفظت القطع: {0:N0} واط ثابت فوق المعالج والكرت") -f ($script:ItemsW + $script:RestW)
        $script:NoticeUntil = (Get-Date).AddSeconds(8)
        $dlg.Close(); $form.Invalidate()
    })
    $btnCancel.Add_Click({ $dlg.Close() })
    $dlg.Controls.Add($btnOk); $dlg.Controls.Add($btnCancel)
    $dlg.AcceptButton = $null; $dlg.CancelButton = $btnCancel
    $script:PartsDialog = $dlg
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose(); $script:PartsDialog = $null
}
$lnkParts.Add_LinkClicked({ Show-PartsDialog })

# ---------- التنبيهات ----------
$script:OverSince = $null; $script:LastWattAlert = [datetime]::MinValue
function Send-Alert($title, $text) {
    try { $Notifier.Show(10000, $title, $text, [System.Windows.Forms.ToolTipIcon]::Warning) } catch {}
    $script:Notice = $title; $script:NoticeUntil = (Get-Date).AddMinutes(1)
}
function Test-Alerts($watts) {
    $al = $script:Alerts
    $dk = Get-DayKey (Get-Date); $mk = (Get-Date).ToString("yyyy-MM", $inv)
    if ($al.DayOn -and $al.DayNotified -ne $dk) {
        $tc = (Get-Period 1).Cost
        if ($tc -ge [double]$al.DayLimit) {
            $al.DayNotified = $dk; Save-Settings
            Send-Alert (L "تجاوزت حد اليوم") ((L "تكلفة اليوم وصلت {0} {1}، والحد اللي حاطّه {2} {1}.") -f $tc.ToString("0.00", $inv), $Currency, ([double]$al.DayLimit).ToString("0.##", $inv))
        }
    }
    if ($al.MonthOn -and $al.MonthNotified -ne $mk) {
        $mc = (Get-Month).Cost
        if ($mc -ge [double]$al.MonthLimit) {
            $al.MonthNotified = $mk; Save-Settings
            Send-Alert (L "تجاوزت حد الشهر") ((L "تكلفة هاد الشهر وصلت {0} {1}، والحد اللي حاطّه {2} {1}.") -f $mc.ToString("0.00", $inv), $Currency, ([double]$al.MonthLimit).ToString("0.##", $inv))
        }
    }
    if ($al.WattOn -and $watts -ge [double]$al.WattLimit) {
        if (-not $script:OverSince) { $script:OverSince = Get-Date }
        elseif (((Get-Date) - $script:OverSince).TotalSeconds -ge 60 -and ((Get-Date) - $script:LastWattAlert).TotalMinutes -ge 15) {
            $script:LastWattAlert = Get-Date
            Send-Alert (L "السحب عالي") ((L "الجهاز بيسحب {0:N0} واط من أكتر من دقيقة، والحد {1:N0} واط.") -f $watts, [double]$al.WattLimit)
        }
    } else { $script:OverSince = $null }
    # لابتوب: الشحن وصل الحد والشاحن لسا موصول
    $bt = $script:Bat
    if ($bt -and $null -ne $bt.Pct) {
        if ($bt.Online -and $al.BatOn -and $bt.Pct -ge [double]$al.BatLimit -and -not $script:BatNotified) {
            $script:BatNotified = $true
            Send-Alert ((L "البطارية وصلت {0:N0}%") -f $bt.Pct) (L "افصل الشاحن هلأ، الشحن الدائم لـ 100% بيقصّر عمر البطارية.")
        }
        if (-not $bt.Online -or $bt.Pct -lt [double]$al.BatLimit - 5) { $script:BatNotified = $false }
    }
}

# زر الجرس بالشريط فوق
$btnAlerts = New-Object System.Windows.Forms.Button
$btnAlerts.Font = New-Object System.Drawing.Font("Segoe MDL2 Assets", 9); $btnAlerts.Text = [string][char]0xEA8F
$btnAlerts.Size = New-Object System.Drawing.Size(32, 26); $btnAlerts.Location = New-Object System.Drawing.Point(78, 8)
Set-FlatButton $btnAlerts $C.Muted $C.Bg $C.Bg
$form.Controls.Add($btnAlerts)
$tip.SetToolTip($btnAlerts, (L "التنبيهات"))

function New-AlertRow($dlg, $y, $text, $on, $value, $unit, $decimals) {
    $cb = New-Object System.Windows.Forms.CheckBox
    $cb.Text = $text; $cb.Checked = [bool]$on; $cb.Font = $F.Label; $cb.ForeColor = $C.Text; $cb.BackColor = $C.Bg
    $cb.AutoSize = $false; $cb.Size = New-Object System.Drawing.Size(150, 26); $cb.Location = New-Object System.Drawing.Point(16, $y)
    $nu = New-DlgNumber $value 170 $y
    $nu.DecimalPlaces = $decimals; $nu.Maximum = 100000; $nu.Value = [decimal][double]$value; $nu.Size = New-Object System.Drawing.Size(76, 26)
    $nu.Enabled = $cb.Checked
    $cb.Tag = $nu; $cb.Add_CheckedChanged({ $this.Tag.Enabled = $this.Checked })
    $dlg.Controls.Add($cb); $dlg.Controls.Add($nu)
    $dlg.Controls.Add((New-DlgLabel $unit 250 ($y + 1) 70 24 $C.Muted $F.Small))
    @{ Check = $cb; Num = $nu }
}
function Show-AlertsDialog {
    $al = $script:Alerts
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = (L "التنبيهات")
    $dlg.FormBorderStyle = "FixedToolWindow"; $dlg.StartPosition = "Manual"; $dlg.TopMost = $true; $dlg.ShowInTaskbar = $false
    $dlg.BackColor = $C.Bg; $dlg.ForeColor = $C.Text; $dlg.Font = $F.Label
    $dlg.RightToLeft = $RtlFlag; $dlg.RightToLeftLayout = $IsRtl
    $dlg.ClientSize = New-Object System.Drawing.Size(336, (262 + $(if ($script:IsLaptop) { 36 } else { 0 })))
    $dlg.Location = New-Object System.Drawing.Point([math]::Max(0, $form.Left - 346), [math]::Max(0, $form.Top))
    $dlg.Add_HandleCreated({ try { $v = 1; [void][PMNative]::DwmSetWindowAttribute($this.Handle, 20, [ref]$v, 4) } catch {} })

    $dlg.Controls.Add((New-DlgLabel (L "بيطلعلك إشعار جنب الساعة لما توصل للحد. إشعار اليوم والشهر بيطلع مرة وحدة بس.") 16 10 304 40 $C.Muted $F.Small))
    $rDay   = New-AlertRow $dlg 60  (L "تكلفة اليوم توصل")  $al.DayOn   $al.DayLimit   $Currency 1
    $rMonth = New-AlertRow $dlg 96  (L "تكلفة الشهر توصل")  $al.MonthOn $al.MonthLimit $Currency 0
    $rWatt  = New-AlertRow $dlg 132 (L "السحب يضل فوق")     $al.WattOn  $al.WattLimit  (L "واط لدقيقة") 0
    $script:RBat = $null; $dy = 0
    if ($script:IsLaptop) { $script:RBat = New-AlertRow $dlg 168 (L "الشحن يوصل (لابتوب)") $al.BatOn $al.BatLimit "%" 0; $script:RBat.Num.Maximum = 100; $dy = 36 }
    $lnkTest = New-Object System.Windows.Forms.LinkLabel
    $lnkTest.Text = (L "جرّب الإشعار"); $lnkTest.Font = $F.Small; $lnkTest.AutoSize = $true; $lnkTest.Location = New-Object System.Drawing.Point(16, (174 + $dy))
    $lnkTest.LinkColor = $C.Amber; $lnkTest.ActiveLinkColor = $C.Text; $lnkTest.LinkBehavior = "HoverUnderline"
    $lnkTest.Add_LinkClicked({ try { $Notifier.Show(6000, (L "تجربة إشعار"), (L "هيك بيطلعلك التنبيه لما توصل للحد."), [System.Windows.Forms.ToolTipIcon]::Info) } catch {} })
    $dlg.Controls.Add($lnkTest)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = (L "حفظ"); $btnOk.Font = $F.Title; $btnOk.Size = New-Object System.Drawing.Size(110, 34); $btnOk.Location = New-Object System.Drawing.Point(16, (212 + $dy))
    Set-FlatButton $btnOk $C.Bg $C.Amber $C.Amber
    $btnOk.FlatAppearance.MouseOverBackColor = New-Color "#F0C26A"
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = (L "إلغاء"); $btnCancel.Font = $F.Label; $btnCancel.Size = New-Object System.Drawing.Size(80, 34); $btnCancel.Location = New-Object System.Drawing.Point(134, (212 + $dy))
    Set-FlatButton $btnCancel $C.Text $C.Bg $C.Line
    $btnOk.Add_Click({
        $al = $script:Alerts
        $nd = [double]$rDay.Num.Value; $nm = [double]$rMonth.Num.Value
        if ($nd -ne [double]$al.DayLimit -or -not $al.DayOn) { $al.DayNotified = "" }      # حد جديد: بينبّه من جديد
        if ($nm -ne [double]$al.MonthLimit -or -not $al.MonthOn) { $al.MonthNotified = "" }
        $al.DayOn = $rDay.Check.Checked; $al.DayLimit = $nd
        $al.MonthOn = $rMonth.Check.Checked; $al.MonthLimit = $nm
        $al.WattOn = $rWatt.Check.Checked; $al.WattLimit = [double]$rWatt.Num.Value
        if ($script:RBat) { $al.BatOn = $script:RBat.Check.Checked; $al.BatLimit = [double]$script:RBat.Num.Value; $script:BatNotified = $false }
        $script:OverSince = $null
        Save-Settings
        $script:Notice = (L "انحفظت التنبيهات"); $script:NoticeUntil = (Get-Date).AddSeconds(6)
        $dlg.Close(); $form.Invalidate()
    })
    $btnCancel.Add_Click({ $dlg.Close() })
    $dlg.Controls.Add($btnOk); $dlg.Controls.Add($btnCancel); $dlg.CancelButton = $btnCancel
    $script:AlertsDialog = $dlg
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose(); $script:AlertsDialog = $null
}
$btnAlerts.Add_Click({ Show-AlertsDialog })

# ---------- الوضع المصغّر ----------
function Set-Compact([bool]$on, [bool]$save = $true) {
    if ($script:EditingPrice) { Set-PriceEditing $false }
    $script:Compact = $on
    $bottom = $form.Bottom
    $nh = if ($on) { $HCompact } else { $HFull }
    $form.ClientSize = New-Object System.Drawing.Size($W, $nh)
    $form.Top = $bottom - $nh
    foreach ($ctl in @($lnkPrice, $btnDaily, $btnPdf, $lnkParts)) { $ctl.Visible = -not $on }
    $btnCompact.Text = if ($on) { [string][char]0xE740 } else { [string][char]0xE73F }
    $tip.SetToolTip($btnCompact, $(if ($on) { (L "تكبير العدّاد") } else { (L "تصغير العدّاد") }))
    $script:HoverIdx = -1
    if ($save) { Save-Settings }
    $form.Invalidate()
}
$btnCompact.Add_Click({ Set-Compact (-not $script:Compact) })
Set-Compact $script:Compact $false

# ---------- أيقونة الساعة: رقم الواط ----------
$script:IconHandle = [IntPtr]::Zero; $script:IconWatts = -1
$iconFamily = @("Bahnschrift Condensed", "Bahnschrift SemiCondensed", "Bahnschrift", "Segoe UI") | Where-Object { (New-Object System.Drawing.Text.InstalledFontCollection).Families.Name -contains $_ } | Select-Object -First 1
function Update-TrayIcon($watts) {
    $wv = [int][math]::Round($watts); if ($wv -gt 999) { $wv = 999 }
    if ($wv -eq $script:IconWatts) { return }
    $script:IconWatts = $wv
    $sz = [System.Windows.Forms.SystemInformation]::SmallIconSize.Width; if ($sz -lt 16) { $sz = 16 }
    $bmp = New-Object System.Drawing.Bitmap($sz, $sz, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $ig = [System.Drawing.Graphics]::FromImage($bmp)
    $ig.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $ig.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $ig.Clear([System.Drawing.Color]::Transparent)
    Fill-Round $ig $C.Cell 0 0 $sz $sz ([math]::Max(2, $sz / 6))
    $txt = [string]$wv
    $col = if ($wv -gt 250) { $C.Hot } elseif ($wv -gt 150) { $C.BarHi } else { $C.Text }
    $sf = [System.Drawing.StringFormat]::GenericTypographic.Clone()
    $sf.Alignment = [System.Drawing.StringAlignment]::Center; $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    $fs = [float]($sz * 0.9)
    do {
        $fnt = New-Object System.Drawing.Font($iconFamily, $fs, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
        $mw = $ig.MeasureString($txt, $fnt, 1000, $sf).Width
        if ($mw -gt ($sz - 1) -and $fs -gt 6) { $fnt.Dispose(); $fs -= 0.5; $fnt = $null }
    } while (-not $fnt)
    $br = New-Object System.Drawing.SolidBrush($col)
    $ig.DrawString($txt, $fnt, $br, (New-Object System.Drawing.RectangleF(0, 1, $sz, $sz)), $sf)
    $br.Dispose(); $fnt.Dispose(); $ig.Dispose()
    $hIcon = $bmp.GetHicon(); $bmp.Dispose()
    $trayIcon.Icon = [System.Drawing.Icon]::FromHandle($hIcon)
    if ($script:IconHandle -ne [IntPtr]::Zero) { try { [void][PMNative]::DestroyIcon($script:IconHandle) } catch {} }
    $script:IconHandle = $hIcon
}
# ويندوز 11 بيخبّي الأيقونات الجديدة بقائمة ^ ؛ هاد بيخليها ظاهرة جنب الساعة دايماً
function Set-TrayIconPromoted {
    $base = 'HKCU:\Control Panel\NotifyIconSettings'
    if (-not (Test-Path $base)) { return $false }
    $done = $false
    foreach ($k in (Get-ChildItem $base -ErrorAction SilentlyContinue)) {
        $ip = Get-ItemProperty $k.PSPath -ErrorAction SilentlyContinue
        if ($ip.ExecutablePath -and $ip.ExecutablePath -like '*powershell.exe') {
            if ($ip.IsPromoted -ne 1) { Set-ItemProperty $k.PSPath -Name IsPromoted -Value 1 -Type DWord -ErrorAction SilentlyContinue }
            $done = $true
        }
    }
    $done
}

# ---------- القياس ----------
$script:Last = [Diagnostics.Stopwatch]::StartNew()
$script:LastSave = [Diagnostics.Stopwatch]::StartNew()
$script:GpuTemp = $null
$script:WasOnBat = $null; $script:ChgNoteAt = [datetime]::MinValue

function Update-Meter {
    $dt = $script:Last.Elapsed.TotalSeconds; $script:Last.Restart()
    $cpu = $null
    $cpu = Read-CpuPower
    $gpu = Read-Gpu
    $measured = 0.0
    if ($null -ne $cpu) { $measured += $cpu }
    if ($gpu) { $measured += $gpu.Power }

    $bat = Read-Battery
    $script:Bat = $bat
    $monD = Get-MonitorDelta
    $onBat = [bool]($bat -and $bat.Offline)   # الشاحن مفصول. (موصول وبيفرّغ = شاحن ضعيف، وبينحسب)
    if ($bat) {
        if ($null -ne $script:WasOnBat -and $onBat -ne $script:WasOnBat -and ((Get-Date) - $script:ChgNoteAt).TotalSeconds -ge 20) {
            $script:ChgNoteAt = Get-Date
            try {
                if ($onBat) { $Notifier.Show(4000, (L "الشاحن انفصل"), (L "الجهاز عالبطارية، فوقف حساب الكهربا لحد ما ترجع تشبك الشاحن."), "Info") }
                else { $Notifier.Show(4000, (L "الشاحن رجع"), (L "رجع حساب الكهربا."), "Info") }
            } catch {}
        }
        $script:WasOnBat = $onBat
    } else { $script:WasOnBat = $null }
    $chgGuess = $false
    if (-not $onBat) { $script:BatSince = $null }
    $chgW = 0.0
    if ($onBat) {
        # لابتوب عالبطارية: السحب مقاس بالزبط، بس ما في كهربا من الحيط هلأ (بتندفع لما تشحن)
        $itemsNow = 0.0
        if ($bat.DisW -gt 0) {
            $restNow = [math]::Max(0.0, $bat.DisW - $measured)
            $nowW = [math]::Max($bat.DisW, $measured)
            Update-BatCal $bat.DisW $measured ($null -ne $cpu) ([bool]$gpu) $dt
        } else {
            # قوة التفريغ لسا ما وصلت (أول ثواني بعد الفصل): السحب تقدير، والتكلفة صفر برضه
            $restNow = Get-LaptopInner ($null -ne $cpu) ([bool]$gpu)
            $nowW = $measured + $restNow
        }
    } elseif ($bat) {
        # لابتوب عالشاحن: (المعالج والكرت + باقي اللابتوب + شحن البطارية) وخسارة الشاحن عليهم
        $inner = Get-LaptopInner ($null -ne $cpu) ([bool]$gpu)
        if ($bat.Charging) { $chgW = $bat.ChgW }
        elseif ($bat.ChgFlag) { $chgW = Get-ChargeGuess ($measured + $inner) $bat.Pct; $chgGuess = $true }
        $lim = Limit-ChargerLoad $measured $inner $chgW $bat.DisW
        $chgW = $lim.Chg; $inner = $lim.Inner
        $loss = ($measured + $inner + $chgW) * (100.0 / [math]::Max(50, $script:PsuEff) - 1)
        $itemsNow = $script:ItemsW - $script:ItemsInW + $monD + $inner
        $restNow = $loss + $chgW
        $nowW = $measured + $itemsNow + $restNow
    } else {
        # خسارة الباور سبلاي/الشاحن بتنحسب عالقطع الداخلية بس (مش عالشاشة الخارجية)
        $internal = $measured + $script:ItemsInW + $script:RestW
        $loss = Get-PsuLoss $internal
        $script:PsuLoad = $internal
        $itemsNow = $script:ItemsW + $monD
        $restNow = $script:RestW + $loss
        $nowW = $measured + $itemsNow + $restNow
    }
    $wallW = if ($onBat) { 0.0 } else { $nowW }
    $script:Now.Items = $itemsNow; $script:Now.Rest = $restNow; $script:Now.FromBattery = [bool]$onBat; $script:Now.Charge = $chgW; $script:Now.ChargeGuess = $chgGuess

    # إذا الجهاز نام (Sleep) ما منحسب الفترة
    if ($dt -gt 0 -and $dt -lt 15) {
        if (-not $onBat) {   # عالبطارية ما في استهلاك من الحيط
            if ($null -ne $cpu) { $script:Energy.Cpu += $cpu * $dt / 3600 }
            if ($gpu)           { $script:Energy.Gpu += $gpu.Power * $dt / 3600 }
            $script:Energy.Mon  += $itemsNow * $dt / 3600
            $script:Energy.Rest += $restNow * $dt / 3600
        }
        $script:Seconds += $dt
        $whStep = $wallW * $dt / 3600
        $costStep = $whStep / 1000 * $script:Price
        $script:Cost += $costStep
        Add-ToToday $whStep $dt $costStep
    }

    $script:Now.Cpu = $cpu
    $script:Now.Gpu = if ($gpu) { $gpu.Power } else { $null }
    $script:GpuTemp = if ($gpu) { $gpu.Temp } else { $null }
    $script:Now.Total = $nowW
    $script:GpuUtil = if ($gpu) { [double]$gpu.Util } else { 0 }
    $script:GpuUtilOk = [bool]$gpu
    Update-Game $nowW $dt $(if ($dt -gt 0 -and $dt -lt 15) { $costStep } else { 0 })
    if (Get-Command Update-Bar -ErrorAction SilentlyContinue) { Update-Bar }
    if ('PMScreen' -as [type]) { [PMScreen]::Paused = [bool]$script:Game }   # ما بنسأل الشاشة وقت اللعب
    if ($form.Visible -or $script:OvShown) { $script:Now.CpuT = Read-CpuTemp }
    Update-TrayIcon $nowW
    Test-Alerts $nowW
    $tdy = Get-Period 1
    $trayIcon.Text = (L "عدّاد الكهرباء: {0:N0} واط`nاليوم {1} {2}") -f $nowW, $tdy.Cost.ToString("0.00", $inv), $Currency

    if ($script:LastSave.Elapsed.TotalSeconds -ge 10) { [void](Save-All); $script:LastSave.Restart() }   # كل 10 ثواني: الانقطاع بيضيّع 10 ثواني بالكتير
    if ($form.Visible) { $form.Invalidate() }
}

# ---------- أيقونة جنب الساعة ----------
# الإشعارات بتطلع باسم "عداد الكهرباء" وأيقونته بدل Windows PowerShell
try {
    Add-Type -TypeDefinition 'using System.Runtime.InteropServices; public static class PMAumid { [DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string id); }'
    $Aumid = "ArabicElectricityMeter"
    $iconPng = Join-Path $AppDir "app-icon.png"
    $launcherExe = Join-Path $AppDir "PowerMeter.exe"
    if (-not (Test-Path $iconPng) -and (Test-Path $launcherExe)) {
        $ico = [System.Drawing.Icon]::ExtractAssociatedIcon($launcherExe); $bmp = $ico.ToBitmap(); $bmp.Save($iconPng, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose(); $ico.Dispose()
    }
    $ak = "HKCU:\Software\Classes\AppUserModelId\$Aumid"
    if (-not (Test-Path $ak)) { New-Item $ak -Force | Out-Null }
    Set-ItemProperty $ak -Name DisplayName -Value (L "عداد الكهرباء")
    if (Test-Path $iconPng) { Set-ItemProperty $ak -Name IconUri -Value $iconPng }
    [void][PMAumid]::SetCurrentProcessExplicitAppUserModelID($Aumid)
} catch {}
$trayIcon = New-Object System.Windows.Forms.NotifyIcon
$trayIcon.Icon = [System.Drawing.SystemIcons]::Information
$trayIcon.Text = (L "عدّاد الكهرباء")
$trayIcon.Visible = $true
# إشعارات بأيقونة البرق (بدل أيقونة "i" تبعت الويندوز)
try {
Add-Type -ReferencedAssemblies System.Windows.Forms -TypeDefinition @"
using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
public static class PMBalloon {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct NOTIFYICONDATA {
        public int cbSize; public IntPtr hWnd; public int uID; public int uFlags; public int uCallbackMessage; public IntPtr hIcon;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)] public string szTip;
        public int dwState; public int dwStateMask;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string szInfo;
        public int uTimeoutOrVersion;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)] public string szInfoTitle;
        public int dwInfoFlags; public Guid guidItem; public IntPtr hBalloonIcon;
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] static extern bool Shell_NotifyIcon(int msg, ref NOTIFYICONDATA d);
    public static bool Show(NotifyIcon ni, string title, string text, int timeout, IntPtr icon) {
        BindingFlags bf = BindingFlags.NonPublic | BindingFlags.Instance;
        FieldInfo fid = typeof(NotifyIcon).GetField("id", bf), fwin = typeof(NotifyIcon).GetField("window", bf);
        if (fid == null || fwin == null) return false;
        NativeWindow win = fwin.GetValue(ni) as NativeWindow;
        if (win == null || win.Handle == IntPtr.Zero) return false;
        NOTIFYICONDATA d = new NOTIFYICONDATA();
        d.cbSize = Marshal.SizeOf(typeof(NOTIFYICONDATA));
        d.hWnd = win.Handle; d.uID = (int)fid.GetValue(ni); d.uFlags = 0x10;   // NIF_INFO
        d.szTip = ""; d.szInfo = text ?? ""; d.szInfoTitle = title ?? ""; d.uTimeoutOrVersion = timeout;
        d.dwInfoFlags = 0x4 | 0x20;   // NIIF_USER | NIIF_LARGE_ICON
        d.hBalloonIcon = icon;
        return Shell_NotifyIcon(1, ref d);   // NIM_MODIFY
    }
}
"@
} catch {}
$script:BalloonIcon = [IntPtr]::Zero
try {
    $balPng = Join-Path $AppDir "app-icon.png"
    if (Test-Path $balPng) {
        $balSrc = [System.Drawing.Image]::FromFile($balPng); $balBmp = New-Object System.Drawing.Bitmap 64, 64
        $balG = [System.Drawing.Graphics]::FromImage($balBmp); $balG.InterpolationMode = 'HighQualityBicubic'; $balG.DrawImage($balSrc, 0, 0, 64, 64); $balG.Dispose(); $balSrc.Dispose()
        $script:BalloonIcon = $balBmp.GetHicon()
    }
} catch {}
# بديل ShowBalloonTip: بيستعمل أيقونة البرق إذا قدر، وإلا الطريقة العادية
$Notifier = New-Object PSObject
$Notifier | Add-Member -MemberType ScriptMethod -Name Show -Value {
    param($ms, $title, $text, $kind)
    $ok = $false
    if ($script:BalloonIcon -ne [IntPtr]::Zero -and ('PMBalloon' -as [type])) { try { $ok = [PMBalloon]::Show($trayIcon, [string]$title, [string]$text, [int]$ms, $script:BalloonIcon) } catch {} }
    if (-not $ok) { $trayIcon.ShowBalloonTip($ms, $title, $text, $kind) }
}
$menu = New-Object System.Windows.Forms.ContextMenuStrip
$menu.RightToLeft = $RtlFlag
$miShow  = $menu.Items.Add((L "إظهار العدّاد"))
$miDaily = $menu.Items.Add((L "فتح الملخص اليومي"))
$miPdf   = $menu.Items.Add((L "تصدير الملخص PDF"))
$miLog   = $menu.Items.Add((L "فتح سجل التشغيلات"))
$miExit  = $menu.Items.Add((L "إيقاف العدّاد"))
$trayIcon.ContextMenuStrip = $menu
$script:Exiting = $false
$script:Ticks = 0
function Show-Meter { $form.Show(); $form.WindowState = "Normal"; $form.Activate(); $form.Invalidate() }
function Hide-Meter {
    if ($script:EditingPrice) { Set-PriceEditing $false }
    $form.Hide()
    $Notifier.Show(2000, (L "عدّاد الكهرباء"), (L "العدّاد بيضل يحسب. دبل كليك عالأيقونة لترجعه."), "Info")
}
$btnHide.Add_Click({ Hide-Meter })
$trayIcon.Add_DoubleClick({ Show-Meter })
$miShow.Add_Click({ Show-Meter })
$miDaily.Add_Click({ Open-DailyReport })
$miPdf.Add_Click({ $err = Export-DailyPdf; if ($err) { $Notifier.Show(5000, (L "عدّاد الكهرباء"), $err, [System.Windows.Forms.ToolTipIcon]::Warning) } })
$miLog.Add_Click({ [void](Save-All); Open-AsUser $LogPath })
$miExit.Add_Click({ if ($script:Eco.On) { [void](Disable-Eco) }; $script:Exiting = $true; $form.Close() })   # بدون العدّاد ما في زر يرجّع التوفير

$form.Add_FormClosing({
    param($sender, $ev)
    if ($ev.CloseReason -eq [System.Windows.Forms.CloseReason]::UserClosing -and -not $script:Exiting) {
        $ev.Cancel = $true; Hide-Meter; return
    }
    try { if ($script:FpsReader) { $script:FpsReader.Stop() } } catch {}
    [void](Save-All)                              # إطفاء الجهاز أو إيقاف العدّاد
    $trayIcon.Visible = $false
    if ($script:IconHandle -ne [IntPtr]::Zero) { try { [void][PMNative]::DestroyIcon($script:IconHandle) } catch {} }
    if ($lhm) { try { $lhm.Close() } catch {} }
})

# =====================================================================
#  وضع الألعاب: لما تشتغل لعبة على الشاشة كاملة، بيطلع شريط صغير فوقها
# =====================================================================
try {
Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class PMGame {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] struct MONITORINFO { public int cb; public RECT rcMonitor; public RECT rcWork; public uint dwFlags; }
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern IntPtr MonitorFromWindow(IntPtr h, uint flags);
    [DllImport("user32.dll")] static extern bool GetMonitorInfo(IntPtr m, ref MONITORINFO mi);
    [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr h, int i);
    [DllImport("user32.dll")] public static extern int SetWindowLong(IntPtr h, int i, int v);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
    public static RECT Monitor;
    // رقم برنامج النافذة اللي مالية الشاشة كلها (لعبة أو فيديو)، أو 0
    public static uint FullscreenPid() {
        IntPtr h = GetForegroundWindow();
        if (h == IntPtr.Zero) return 0;
        StringBuilder sb = new StringBuilder(256); GetClassName(h, sb, 256);
        string c = sb.ToString();
        if (c == "Progman" || c == "WorkerW" || c == "Shell_TrayWnd" || c == "Shell_SecondaryTrayWnd") return 0;
        RECT r; if (!GetWindowRect(h, out r)) return 0;
        MONITORINFO mi = new MONITORINFO(); mi.cb = Marshal.SizeOf(typeof(MONITORINFO));
        if (!GetMonitorInfo(MonitorFromWindow(h, 2), ref mi)) return 0;
        Monitor = mi.rcMonitor;
        if (r.L > mi.rcMonitor.L || r.T > mi.rcMonitor.T || r.R < mi.rcMonitor.R || r.B < mi.rcMonitor.B) return 0;
        uint pid; GetWindowThreadProcessId(h, out pid); return pid;
    }
}
"@
} catch {}

# برامج بتفتح شاشة كاملة بس مش ألعاب (متصفحات وفيديو)
$NotGames = 'msedge', 'chrome', 'firefox', 'opera', 'opera_gx', 'brave', 'vivaldi', 'vlc', 'mpc-hc64', 'mpc-hc', 'mpc-be64', 'PotPlayerMini64', 'PotPlayer64', 'wmplayer', 'Video.UI', 'Microsoft.Media.Player', 'ApplicationFrameHost', 'explorer', 'powerpnt', 'POWERPNT', 'Teams', 'ms-teams', 'Zoom', 'obs64', 'mstsc', 'Netflix', 'Spotify', 'Telegram', 'WhatsApp'
$script:Game = $null          # @{ Pid; Name; Start; Sec; Cost; Wh; Seen }
$script:GameCandidate = 0
$script:OvShown = $false
$script:OvPreview = $false
$OvKey = [System.Drawing.Color]::FromArgb(255, 10, 11, 12)    # لون الخلفية اللي بيصير شفاف كلياً
# كل الأرقام اللي ممكن تطلع فوق اللعبة
$OvCatalog = [ordered]@{
    F = (L "FPS (الفريمات)"); W = (L "السحب (واط)"); G = (L "حرارة الكرت"); U = (L "استخدام الكرت"); C = (L "حرارة المعالج")
    T = (L "وقت اللعب"); P = (L "تكلفة اللعب"); D = (L "تكلفة اليوم"); K = (L "الساعة")
}

$ov = New-Object System.Windows.Forms.Form
$ov.FormBorderStyle = "None"; $ov.ShowInTaskbar = $false; $ov.TopMost = $true; $ov.StartPosition = "Manual"
$ov.BackColor = $C.Cell; $ov.Size = New-Object System.Drawing.Size(334, 44)
$ov.GetType().GetProperty("DoubleBuffered", [Reflection.BindingFlags]"NonPublic,Instance").SetValue($ov, $true, $null)
$ov.Opacity = 0.99    # بيخلي النافذة شفافة من البداية
[void]$ov.Handle   # بنعمل النافذة بدون ما نعرضها
# ما بتاخد الماوس ولا الكيبورد من اللعبة، وما بتطلع بـ Alt+Tab
function Set-OvExStyle {
    try {
        $ex = [PMGame]::GetWindowLong($ov.Handle, -20)
        [void][PMGame]::SetWindowLong($ov.Handle, -20, ($ex -bor 0x80000 -bor 0x20 -bor 0x80 -bor 0x8000000))
    } catch {}
}
Set-OvExStyle

function Get-OvItems { @(([string]$script:OvCfg.Items).Split(',') | Where-Object { $OvCatalog.Contains($_) }) }
function Get-OvScale { switch ($script:OvCfg.Size) { 'S' { 0.85 } 'L' { 1.3 } default { 1.0 } } }
# بيطبّق الحجم والشفافية والخلفية
function Update-OvLayout {
    $s = Get-OvScale
    if ($script:OvFontL) { $script:OvFontL.Dispose(); $script:OvFontV.Dispose() }
    $script:OvFontL = New-Object System.Drawing.Font("Segoe UI", [single](7.5 * $s), [System.Drawing.FontStyle]::Bold)
    $script:OvFontV = New-Object System.Drawing.Font($numFamily, [single](11 * $s), [System.Drawing.FontStyle]::Bold)
    $n = [math]::Max(1, (Get-OvItems).Count)
    $ov.Size = New-Object System.Drawing.Size([int](12 + $n * 64 * $s), [int](44 * $s))
    if ($script:OvCfg.NoBg) { $ov.BackColor = $OvKey; $ov.TransparencyKey = $OvKey } else { $ov.TransparencyKey = [System.Drawing.Color]::Empty; $ov.BackColor = $C.Cell }
    $ov.Opacity = [math]::Min(0.99, [double]$script:OvCfg.Opacity / 100)
    Set-OvExStyle
    if ($script:OvShown) { $script:OvShown = $false; Show-Overlay $true }
    $ov.Invalidate()
}
# كتابة مع حدود سودا لما ما في خلفية، عشان تنقرا فوق أي لعبة
function Draw-OvText($g, [string]$text, $font, $color, [float]$x, [float]$y, [float]$w, [float]$h) {
    $sf = New-Object System.Drawing.StringFormat
    $sf.FormatFlags = [System.Drawing.StringFormatFlags]::NoWrap
    if ($IsRtl) { $sf.FormatFlags = $sf.FormatFlags -bor [System.Drawing.StringFormatFlags]::DirectionRightToLeft }
    $sf.Alignment = [System.Drawing.StringAlignment]::Center; $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    $rect = New-Object System.Drawing.RectangleF($x, $y, $w, $h)
    if ($script:OvCfg.NoBg) {
        $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
        $gp.AddString($text, $font.FontFamily, [int]$font.Style, [single]($font.SizeInPoints * $g.DpiY / 72), $rect, $sf)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::Black, [single](3.2 * (Get-OvScale))); $pen.LineJoin = "Round"
        $g.DrawPath($pen, $gp)
        $br = New-Object System.Drawing.SolidBrush($color); $g.FillPath($br, $gp)
        $br.Dispose(); $pen.Dispose(); $gp.Dispose()
    } else {
        $br = New-Object System.Drawing.SolidBrush($color); $g.DrawString($text, $font, $br, $rect, $sf); $br.Dispose()
    }
    $sf.Dispose()
}

function Show-Overlay([bool]$on) {
    if ($on -eq $script:OvShown) { return }
    $script:OvShown = $on
    try {
        if ($on) {
            $m = [PMGame]::Monitor
            $ox = if ($script:OverlayPos -like '*R') { $m.R - $ov.Width - 14 } else { $m.L + 14 }
            $oy = if ($script:OverlayPos -like 'B*') { $m.B - $ov.Height - 14 } else { $m.T + 14 }
            [void][PMGame]::SetWindowPos($ov.Handle, [IntPtr](-1), $ox, $oy, $ov.Width, $ov.Height, 0x0010 -bor 0x0040)   # فوق كل إشي، بدون ما ياخد التركيز
            [void][PMGame]::ShowWindow($ov.Handle, 4)
            $ov.Invalidate()
        } else { [void][PMGame]::ShowWindow($ov.Handle, 0) }
    } catch {}
}

$ov.Add_Paint({
    param($sender, $ev)
    $g = $ev.Graphics
    $g.SmoothingMode = "AntiAlias"
    $g.TextRenderingHint = if ($script:OvCfg.NoBg) { "AntiAlias" } else { "ClearTypeGridFit" }
    if (-not $script:OvCfg.NoBg) { $pen = New-Object System.Drawing.Pen($C.Line); $g.DrawRectangle($pen, 0, 0, $ov.Width - 1, $ov.Height - 1); $pen.Dispose() }
    $gm = $script:Game; $col = [bool]$script:OvCfg.Colors
    $fg = if ($script:OvCfg.NoBg) { [System.Drawing.Color]::White } else { $C.Text }
    $lb = if ($script:OvCfg.NoBg) { [System.Drawing.Color]::FromArgb(220, 225, 228) } else { $C.Muted }
    $wv = [math]::Round($script:Now.Total)
    $s = Get-OvScale; $sw = 64 * $s; $x = if ($IsRtl) { $ov.Width - 6 } else { 6 }
    foreach ($k in (Get-OvItems)) {
        $lbl = ""; $val = "–"; $cl = $fg
        switch ($k) {
            'F' { $lbl = "FPS"; if ($script:Fps -ge 0) { $fv = [math]::Round($script:Fps); $val = "$fv"; if ($col) { $cl = if ($fv -lt 30) { $C.Hot } elseif ($fv -lt 60) { $C.Amber } else { $fg } } } }
            'W' { $lbl = (L "واط"); $val = "$wv"; if ($col) { $cl = if ($wv -ge 250) { $C.Hot } elseif ($wv -ge 150) { $C.Amber } else { $fg } } }
            'G' { $lbl = (L "كرت"); if ($null -ne $script:GpuTemp) { $val = "{0:N0}°" -f $script:GpuTemp; if ($col -and $script:GpuTemp -ge 70) { $cl = Get-TempColor $script:GpuTemp } } }
            'U' { $lbl = (L "حمل الكرت"); $val = "{0:N0}%" -f $script:GpuUtil }
            'C' { $lbl = (L "معالج"); if ($null -ne $script:Now.CpuT) { $val = "{0:N0}°" -f $script:Now.CpuT; if ($col -and $script:Now.CpuT -ge 70) { $cl = Get-TempColor $script:Now.CpuT } } }
            'T' { $lbl = (L "وقت اللعب"); $val = if ($gm) { Format-Dur $gm.Sec } else { "0:00" } }
            'P' { $lbl = (L "تكلفة اللعب"); $val = if ($gm) { $gm.Cost.ToString("0.00", $inv) } else { "0.00" }; if ($col) { $cl = $C.Amber } }
            'D' { $lbl = (L "تكلفة اليوم"); $val = (Get-Period 1).Cost.ToString("0.00", $inv) }
            'K' { $lbl = (L "الساعة"); $val = (Get-Date).ToString("h:mm", $inv) }
        }
        if ($IsRtl) { $x -= $sw }
        Draw-OvText $g $lbl $script:OvFontL $lb $x (2 * $s) $sw (15 * $s)
        Draw-OvText $g $val $script:OvFontV $cl $x (17 * $s) $sw (23 * $s)
        if (-not $IsRtl) { $x += $sw }
    }
})
Update-OvLayout

# ---------- نافذة تخصيص عدّاد اللعب (مع معاينة مباشرة) ----------
function Show-OverlayDialog {
    $old = [pscustomobject]@{ Opacity = $script:OvCfg.Opacity; NoBg = $script:OvCfg.NoBg; Size = $script:OvCfg.Size; Items = $script:OvCfg.Items; Colors = $script:OvCfg.Colors; Pos = $script:OverlayPos; On = $script:GameOverlay }
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = (L "تخصيص عدّاد اللعب")
    $dlg.FormBorderStyle = "FixedToolWindow"; $dlg.StartPosition = "CenterScreen"; $dlg.TopMost = $true; $dlg.ShowInTaskbar = $false
    $dlg.BackColor = $C.Bg; $dlg.ForeColor = $C.Text; $dlg.Font = $F.Label
    $dlg.RightToLeft = $RtlFlag; $dlg.RightToLeftLayout = $IsRtl
    $dlg.ClientSize = New-Object System.Drawing.Size(360, 446)
    $dlg.Add_HandleCreated({ try { $v = 1; [void][PMNative]::DwmSetWindowAttribute($this.Handle, 20, [ref]$v, 4) } catch {} })
    $applyNow = {
        $sel = @(); foreach ($cb in $script:OvChecks) { if ($cb.Checked) { $sel += [string]$cb.Tag } }
        if (-not $sel.Count) { $sel = @('W') }
        $script:OvCfg.Items = $sel -join ','
        $script:OvCfg.Opacity = [int]$script:OvTrack.Value
        $script:OvCfg.NoBg = $script:OvNoBg.Checked
        $script:OvCfg.Colors = $script:OvColors.Checked
        $script:OvCfg.Size = @('S', 'M', 'L')[$script:OvSize.SelectedIndex]
        $script:OverlayPos = @('TL', 'TR', 'BL', 'BR')[$script:OvPosBox.SelectedIndex]
        $script:OvPctLbl.Text = "$($script:OvTrack.Value)%"
        Update-OvLayout
    }
    $dlg.Controls.Add((New-DlgLabel (L "شو بدك يطلع فوق اللعبة") 16 10 328 22 $C.Text $F.Title))
    $script:OvChecks = @(); $i = 0; $cur = Get-OvItems
    foreach ($k in $OvCatalog.Keys) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = $OvCatalog[$k]; $cb.Tag = $k; $cb.Checked = ($cur -contains $k); $cb.Font = $F.Label; $cb.ForeColor = $C.Text
        $cb.AutoSize = $false; $cb.Size = New-Object System.Drawing.Size(160, 26)
        $cb.Location = New-Object System.Drawing.Point((16 + ($i % 2) * 168), (38 + [math]::Floor($i / 2) * 28))
        $cb.Add_CheckedChanged($applyNow); $dlg.Controls.Add($cb); $script:OvChecks += $cb; $i++
    }
    $y = 38 + [math]::Ceiling($OvCatalog.Count / 2) * 28 + 10
    $dlg.Controls.Add((New-DlgLabel (L "الشفافية") 16 $y 90 24 $C.Text $F.Label))
    $script:OvTrack = New-Object System.Windows.Forms.TrackBar
    $script:OvTrack.Minimum = 25; $script:OvTrack.Maximum = 100; $script:OvTrack.TickFrequency = 25; $script:OvTrack.SmallChange = 5; $script:OvTrack.LargeChange = 10
    $script:OvTrack.Value = [int]$script:OvCfg.Opacity; $script:OvTrack.Location = New-Object System.Drawing.Point(104, ($y - 4)); $script:OvTrack.Size = New-Object System.Drawing.Size(190, 40)
    $script:OvTrack.BackColor = $C.Bg; $script:OvTrack.Add_ValueChanged($applyNow); $dlg.Controls.Add($script:OvTrack)
    $script:OvPctLbl = New-DlgLabel "$($script:OvCfg.Opacity)%" 296 $y 50 24 $C.Amber $F.NumB; $dlg.Controls.Add($script:OvPctLbl)
    $y += 42
    $dlg.Controls.Add((New-DlgLabel (L "100% يعني مش شفاف أبداً") 104 ($y - 10) 240 18 $C.Muted $F.Small))
    $y += 12
    $script:OvNoBg = New-Object System.Windows.Forms.CheckBox
    $script:OvNoBg.Text = (L "بدون خلفية (الأرقام بس، بحدود سودا)"); $script:OvNoBg.Checked = [bool]$script:OvCfg.NoBg; $script:OvNoBg.ForeColor = $C.Text
    $script:OvNoBg.AutoSize = $false; $script:OvNoBg.Size = New-Object System.Drawing.Size(328, 26); $script:OvNoBg.Location = New-Object System.Drawing.Point(16, $y)
    $script:OvNoBg.Add_CheckedChanged($applyNow); $dlg.Controls.Add($script:OvNoBg)
    $y += 30
    $script:OvColors = New-Object System.Windows.Forms.CheckBox
    $script:OvColors.Text = (L "ألوان تحذير (الواط والحرارة لما يعلوا)"); $script:OvColors.Checked = [bool]$script:OvCfg.Colors; $script:OvColors.ForeColor = $C.Text
    $script:OvColors.AutoSize = $false; $script:OvColors.Size = New-Object System.Drawing.Size(328, 26); $script:OvColors.Location = New-Object System.Drawing.Point(16, $y)
    $script:OvColors.Add_CheckedChanged($applyNow); $dlg.Controls.Add($script:OvColors)
    $y += 38
    $dlg.Controls.Add((New-DlgLabel (L "الحجم") 16 $y 70 26 $C.Text $F.Label))
    $script:OvSize = New-Object System.Windows.Forms.ComboBox
    $script:OvSize.DropDownStyle = "DropDownList"; [void]$script:OvSize.Items.AddRange(@((L "صغير"), (L "عادي"), (L "كبير")))
    $script:OvSize.SelectedIndex = [array]::IndexOf(@('S', 'M', 'L'), [string]$script:OvCfg.Size)
    $script:OvSize.Location = New-Object System.Drawing.Point(86, $y); $script:OvSize.Size = New-Object System.Drawing.Size(90, 26)
    $script:OvSize.BackColor = $C.Cell; $script:OvSize.ForeColor = $C.Text; $script:OvSize.FlatStyle = "Flat"
    $script:OvSize.Add_SelectedIndexChanged($applyNow); $dlg.Controls.Add($script:OvSize)
    $dlg.Controls.Add((New-DlgLabel (L "المكان") 186 $y 60 26 $C.Text $F.Label))
    $script:OvPosBox = New-Object System.Windows.Forms.ComboBox
    $script:OvPosBox.DropDownStyle = "DropDownList"; [void]$script:OvPosBox.Items.AddRange(@((L "فوق يسار"), (L "فوق يمين"), (L "تحت يسار"), (L "تحت يمين")))
    $script:OvPosBox.SelectedIndex = [array]::IndexOf(@('TL', 'TR', 'BL', 'BR'), [string]$script:OverlayPos)
    $script:OvPosBox.Location = New-Object System.Drawing.Point(246, $y); $script:OvPosBox.Size = New-Object System.Drawing.Size(98, 26)
    $script:OvPosBox.BackColor = $C.Cell; $script:OvPosBox.ForeColor = $C.Text; $script:OvPosBox.FlatStyle = "Flat"
    $script:OvPosBox.Add_SelectedIndexChanged($applyNow); $dlg.Controls.Add($script:OvPosBox)
    $y += 40
    $dlg.Controls.Add((New-DlgLabel (L "المعاينة ظاهرة على شاشتك هلأ، وأي تغيير بيبيّن فوراً.") 16 $y 328 20 $C.Muted $F.Small))
    $y += 30
    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = (L "حفظ"); $btnOk.Font = $F.Title; $btnOk.Size = New-Object System.Drawing.Size(120, 34); $btnOk.Location = New-Object System.Drawing.Point(16, $y)
    Set-FlatButton $btnOk $C.Bg $C.Amber $C.Amber
    $btnOk.FlatAppearance.MouseOverBackColor = New-Color "#F0C26A"
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = (L "إلغاء"); $btnCancel.Font = $F.Label; $btnCancel.Size = New-Object System.Drawing.Size(90, 34); $btnCancel.Location = New-Object System.Drawing.Point(144, $y)
    Set-FlatButton $btnCancel $C.Text $C.Bg $C.Line
    $script:OvSaved = $false
    $btnOk.Add_Click({ $script:OvSaved = $true; $script:GameOverlay = $true; $miGame.Checked = $true; Save-Settings; $dlg.Close() })
    $btnCancel.Add_Click({ $dlg.Close() })
    $dlg.Controls.Add($btnOk); $dlg.Controls.Add($btnCancel); $dlg.CancelButton = $btnCancel

    # معاينة على الشاشة الرئيسية
    $pb = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
    $mr = New-Object PMGame+RECT; $mr.L = $pb.Left; $mr.T = $pb.Top; $mr.R = $pb.Right; $mr.B = $pb.Bottom
    if (-not $script:Game) { [PMGame]::Monitor = $mr }
    $script:OvPreview = $true; $script:OvShown = $false; Show-Overlay $true
    $script:OverlayDialog = $dlg
    [void]$dlg.ShowDialog()
    $script:OverlayDialog = $null; $script:OvPreview = $false
    if (-not $script:OvSaved) {
        $script:OvCfg.Opacity = $old.Opacity; $script:OvCfg.NoBg = $old.NoBg; $script:OvCfg.Size = $old.Size; $script:OvCfg.Items = $old.Items; $script:OvCfg.Colors = $old.Colors
        $script:OverlayPos = $old.Pos; Update-OvLayout
    }
    foreach ($o in $miPos.DropDownItems) { $o.Checked = ($o.Tag -eq $script:OverlayPos) }
    Show-Overlay $false
    $dlg.Dispose()
}
# ---------- عدّاد FPS (عن طريق PresentMon من Intel، بيقرأ الفريمات من الويندوز بدون ما يلمس اللعبة) ----------
$PresentMonExe = Join-Path $PSScriptRoot "PresentMon\PresentMon.exe"
try {
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
public class PMFps {
    Process proc; int col = -1; readonly object lk = new object();
    List<double> frames = new List<double>(); Stopwatch last = new Stopwatch();
    public int Pid = 0; public int Lines = 0; public string Head = ""; public string Err = "";
    public void Start(string exe, int pid) {
        Stop();
        Pid = pid; col = -1; lock (lk) { frames.Clear(); }
        ProcessStartInfo psi = new ProcessStartInfo(exe, "--process_id " + pid + " --output_stdout --no_console_stats --v1_metrics --no_track_input --session_name PowerMeterFPS --stop_existing_session --terminate_on_proc_exit");
        psi.UseShellExecute = false; psi.RedirectStandardOutput = true; psi.RedirectStandardError = true; psi.CreateNoWindow = true;
        proc = new Process(); proc.StartInfo = psi;
        proc.OutputDataReceived += OnLine; proc.ErrorDataReceived += delegate(object s2, DataReceivedEventArgs e2) { if (e2.Data != null && Err.Length < 2000) Err += e2.Data + " | "; };
        proc.Start(); proc.BeginOutputReadLine(); proc.BeginErrorReadLine();
    }
    void OnLine(object s, DataReceivedEventArgs e) {
        if (e.Data == null) return; Lines++;
        string[] p = e.Data.Split(',');
        if (e.Data.StartsWith("Application,")) { Head = e.Data; int c = Array.IndexOf(p, "MsBetweenPresents"); if (c >= 0) col = c; return; }
        if (col < 0) col = 9;   // ترتيب أعمدة PresentMon 1.x الثابت
        double ms;
        if (col < p.Length && double.TryParse(p[col], NumberStyles.Float, CultureInfo.InvariantCulture, out ms) && ms > 0 && ms < 2000) {
            lock (lk) { frames.Add(ms); if (frames.Count > 2000) frames.RemoveRange(0, 1000); }
            last.Restart();
        }
    }
    // متوسط FPS لآخر ثانية من الفريمات، أو -1 إذا ما في قراءة
    public double Fps {
        get {
            lock (lk) {
                if (frames.Count < 2 || !last.IsRunning || last.ElapsedMilliseconds > 3000) return -1;
                double sum = 0; int n = 0;
                for (int i = frames.Count - 1; i >= 0 && sum < 1000; i--) { sum += frames[i]; n++; }
                return sum > 0 ? n * 1000.0 / sum : -1;
            }
        }
    }
    public bool Running { get { try { return proc != null && !proc.HasExited; } catch { return false; } } }
    public void Stop() {
        try { if (proc != null && !proc.HasExited) proc.Kill(); } catch { }
        proc = null; Pid = 0; lock (lk) { frames.Clear(); }
    }
}
"@
} catch {}
$script:FpsReader = $null
try { $script:FpsReader = New-Object PMFps } catch {}
function Update-Fps {
    $want = $script:FpsReader -and (Test-Path $PresentMonExe) -and $script:Game -and ((Get-OvItems) -contains 'F')
    if ($want) {
        if ($script:FpsReader.Pid -ne $script:Game.Pid -or -not $script:FpsReader.Running) {
            # ما منعيد التشغيل أكتر من مرة كل 10 ثواني إذا فشل
            if (-not $script:FpsTry -or ((Get-Date) - $script:FpsTry).TotalSeconds -ge 10) { $script:FpsTry = Get-Date; try { $script:FpsReader.Start($PresentMonExe, [int]$script:Game.Pid) } catch {} }
        }
        $script:Fps = $script:FpsReader.Fps
        if (Test-Path (Join-Path $Dir "fps-debug.flag")) { "$(Get-Date -f T) pid=$($script:Game.Pid) name=$($script:Game.Name) run=$($script:FpsReader.Running) lines=$($script:FpsReader.Lines) fps=$($script:Fps)`nhead=$($script:FpsReader.Head)`nerr=$($script:FpsReader.Err)" | Out-File (Join-Path $Dir "fps-debug.txt") }
    } else {
        if ($script:FpsReader -and $script:FpsReader.Pid) { $script:FpsReader.Stop() }
        $script:Fps = -1
    }
}
$script:Fps = -1

# جلسة اللعب بتنحفظ، فإذا العدّاد رجع اشتغل واللعبة لسا مفتوحة بيكمّل عدّ بدل ما يرجع لصفر
$GamePath = Join-Path $Dir "game-session.json"
function Save-GameSession {
    try {
        if ($script:Game) {
            $o = [ordered]@{ Pid = $script:Game.Pid; Name = $script:Game.Name; Start = $script:Game.Start.ToString("o"); Sec = $script:Game.Sec; Cost = $script:Game.Cost }
            [void](Write-SafeFile $GamePath (ConvertTo-Json $o))
        } elseif (Test-Path $GamePath) { Remove-Item $GamePath -Force; Remove-Item "$GamePath.bak" -Force -ErrorAction SilentlyContinue }
    } catch {}
}
try {
    $gt = $(if (Test-Path $GamePath) { Read-SafeText $GamePath $IsJsonText })
    if ($gt) {
        $gs = $gt | ConvertFrom-Json
        $gpr = Get-Process -Id ([int]$gs.Pid) -ErrorAction SilentlyContinue
        if ($gpr -and $gpr.ProcessName -eq $gs.Name) {
            $script:Game = @{ Pid = [int]$gs.Pid; Name = [string]$gs.Name; Start = [datetime]::Parse($gs.Start, $inv, [Globalization.DateTimeStyles]::RoundtripKind); Sec = [double]$gs.Sec; Cost = [double]$gs.Cost }
        }
    }
} catch {}

# أول ما تبلّش لعبة بنطفي وضع التوفير عشان ما ينزل الـ FPS (مرة وحدة: إذا شغّلته إنت وقت اللعب بيضل)
function Stop-EcoForGame {
    if (-not $script:Eco.On) { return }
    [void](Disable-Eco)
    if ($script:Eco.On) { $Notifier.Show(5000, (L "وضع التوفير"), (L "رجع أداء الجهاز للعبة، بس ما قدرت أرجّع سطوع الشاشة. اكبس وضع التوفير كمان مرة."), [System.Windows.Forms.ToolTipIcon]::Warning); return }
    $script:Notice = (L "انطفى وضع التوفير لأنك فتحت لعبة"); $script:NoticeUntil = (Get-Date).AddSeconds(60)
}
# حمل الكرت لبرنامج واحد من عدّاد الويندوز "GPU Engine" (بيشتغل مع كل الكروت)
$script:GpuEngPid = 0; $script:GpuEngCtr = @(); $script:GpuEngScan = [datetime]::MinValue
function Get-PidGpuUtil([int]$procId) {
    try {
        if ($script:GpuEngPid -ne $procId -or -not $script:GpuEngCtr.Count) {
            if ($script:GpuEngPid -eq $procId -and ((Get-Date) - $script:GpuEngScan).TotalSeconds -lt 10) { return $null }
            $script:GpuEngPid = $procId; $script:GpuEngScan = Get-Date
            foreach ($oc in $script:GpuEngCtr) { try { $oc.Dispose() } catch {} }
            $cat = New-Object System.Diagnostics.PerformanceCounterCategory("GPU Engine")
            $script:GpuEngCtr = @($cat.GetInstanceNames() | Where-Object { $_ -like "pid_$($procId)_*engtype_3D" } | ForEach-Object {
                $pc = New-Object System.Diagnostics.PerformanceCounter("GPU Engine", "Utilization Percentage", $_, $true); [void]$pc.NextValue(); $pc })
            return $null
        }
        $sum = 0.0; foreach ($pc in $script:GpuEngCtr) { try { $sum += $pc.NextValue() } catch {} }
        return [math]::Min(100.0, $sum)
    } catch {}
    $null
}
# بيتعرّف على اللعبة' وبيحسب وقتها وتكلفتها
function Update-Game($watts, $dt, $costStep) {
    $fp = 0
    try { $fp = [PMGame]::FullscreenPid() } catch {}
    $isGame = $false; $name = ""
    if ($fp -gt 0 -and $fp -ne $PID) {
        try { $name = (Get-Process -Id $fp -ErrorAction Stop).ProcessName } catch {}
        # لعبة = برنامج شاشة كاملة مش متصفح/فيديو، والكرت شغّال
        # حمل الكرت: من الكرت إذا بينقاس، وإلا من الويندوز لهاد البرنامج (أي كرت: AMD أو إنتل)
        $gu = $script:GpuUtil
        if (-not $script:GpuUtilOk -and $name -and ($NotGames -notcontains $name)) { $pu = Get-PidGpuUtil $fp; if ($null -ne $pu) { $gu = $pu } }
        if ($name -and ($NotGames -notcontains $name) -and $gu -ge 15) { $isGame = $true }
        if ($script:Game -and $fp -eq $script:Game.Pid) { $isGame = $true }   # نفس اللعبة حتى لو الكرت هدي شوي
    }
    if ($isGame) {
        if (-not $script:Game -or $script:Game.Pid -ne $fp) {
            $script:GameCandidate++
            if ($script:GameCandidate -ge 2) {
                if ($script:Game) { End-Game }
                $script:Game = @{ Pid = $fp; Name = $name; Start = Get-Date; Sec = 0.0; Cost = 0.0 }
                $script:GameCandidate = 0
                Stop-EcoForGame
            }
        }
    } else { $script:GameCandidate = 0 }

    if ($script:Game) {
        $alive = $true; try { [void](Get-Process -Id $script:Game.Pid -ErrorAction Stop) } catch { $alive = $false }
        if (-not $alive) { End-Game }
        elseif ($dt -gt 0 -and $dt -lt 15) { $script:Game.Sec += $dt; $script:Game.Cost += $costStep }
    }
    Update-Fps
    $want = ($script:GameOverlay -and $script:Game -and $fp -eq $script:Game.Pid) -or $script:OvPreview
    Show-Overlay ([bool]$want)
    if ($script:OvShown) { $ov.Invalidate() }
}
function End-Game {
    $gm = $script:Game; $script:Game = $null; Show-Overlay $false; Save-GameSession
    if ($gm -and $gm.Sec -ge 300) {
        $Notifier.Show(8000, (L "خلصت جلسة اللعب"), ((L "{0}: {1} ساعة، كلّفت {2} {3}") -f $gm.Name, (Format-Dur $gm.Sec), $gm.Cost.ToString("0.00", $inv), $Currency), "Info")
    }
}

# تشغيل/إيقاف من قائمة الأيقونة
$miGame = New-Object System.Windows.Forms.ToolStripMenuItem((L "عدّاد فوق الألعاب"))
$miGame.Checked = $script:GameOverlay
$miGame.Add_Click({
    $script:GameOverlay = -not $script:GameOverlay; $miGame.Checked = $script:GameOverlay; Save-Settings
    if (-not $script:GameOverlay) { Show-Overlay $false }
})
$menu.Items.Insert(1, $miGame)
$miPos = New-Object System.Windows.Forms.ToolStripMenuItem((L "مكانه فوق اللعبة"))
foreach ($pp in @(@("TL", (L "فوق يسار")), @("TR", (L "فوق يمين")), @("BL", (L "تحت يسار")), @("BR", (L "تحت يمين")))) {
    $it = New-Object System.Windows.Forms.ToolStripMenuItem($pp[1]); $it.Tag = $pp[0]; $it.Checked = ($script:OverlayPos -eq $pp[0])
    $it.Add_Click({
        param($sender, $ev)
        $script:OverlayPos = [string]$sender.Tag; Save-Settings
        foreach ($o in $miPos.DropDownItems) { $o.Checked = ($o.Tag -eq $script:OverlayPos) }
        if ($script:OvShown) { $script:OvShown = $false; Show-Overlay $true }
    })
    [void]$miPos.DropDownItems.Add($it)
}
$menu.Items.Insert(2, $miPos)
$miOvCfg = New-Object System.Windows.Forms.ToolStripMenuItem((L "تخصيص عدّاد اللعب..."))
$miOvCfg.Add_Click({ if (-not $script:OverlayDialog) { Show-OverlayDialog } })
$menu.Items.Insert(3, $miOvCfg)

# قوائم غامقة بنفس ألوان العدّاد
try {
Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @"
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
public class PMDarkColors : ProfessionalColorTable {
    public Color Bg, Hover, Line;
    public override Color ToolStripDropDownBackground { get { return Bg; } }
    public override Color ImageMarginGradientBegin { get { return Bg; } }
    public override Color ImageMarginGradientMiddle { get { return Bg; } }
    public override Color ImageMarginGradientEnd { get { return Bg; } }
    public override Color MenuBorder { get { return Line; } }
    public override Color MenuItemBorder { get { return Hover; } }
    public override Color MenuItemSelected { get { return Hover; } }
    public override Color MenuItemSelectedGradientBegin { get { return Hover; } }
    public override Color MenuItemSelectedGradientEnd { get { return Hover; } }
    public override Color SeparatorDark { get { return Line; } }
    public override Color SeparatorLight { get { return Line; } }
    public override Color CheckBackground { get { return Bg; } }
    public override Color CheckSelectedBackground { get { return Hover; } }
    public override Color CheckPressedBackground { get { return Hover; } }
    public override Color ButtonSelectedBorder { get { return Hover; } }
}
public class PMDarkRenderer : ToolStripProfessionalRenderer {
    Color text, accent;
    public PMDarkRenderer(Color bg, Color hover, Color line, Color text, Color accent)
        : base(new PMDarkColors { Bg = bg, Hover = hover, Line = line }) { this.text = text; this.accent = accent; RoundedEdges = false; }
    protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e) { e.TextColor = text; base.OnRenderItemText(e); }
    protected override void OnRenderArrow(ToolStripArrowRenderEventArgs e) { e.ArrowColor = text; base.OnRenderArrow(e); }
    protected override void OnRenderItemCheck(ToolStripItemImageRenderEventArgs e) {
        Rectangle r = e.ImageRectangle; e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        using (Pen p = new Pen(accent, 2f)) {
            e.Graphics.DrawLines(p, new PointF[] { new PointF(r.Left + r.Width * 0.2f, r.Top + r.Height * 0.52f),
                new PointF(r.Left + r.Width * 0.42f, r.Top + r.Height * 0.74f), new PointF(r.Left + r.Width * 0.8f, r.Top + r.Height * 0.28f) });
        }
    }
}
"@
} catch {}
function Set-DarkMenu($m) {
    if (-not ('PMDarkRenderer' -as [type])) { return }
    $m.Renderer = New-Object PMDarkRenderer($C.Bg, $C.Line, $C.Line, $C.Text, $C.Amber)
    $m.BackColor = $C.Bg; $m.ForeColor = $C.Text
}
# زر الإعدادات (الترس) بالشريط فوق: كل الخيارات بمكان واحد
$btnSettings = New-Object System.Windows.Forms.Button
$btnSettings.Font = New-Object System.Drawing.Font("Segoe MDL2 Assets", 9); $btnSettings.Text = [string][char]0xE713
$btnSettings.Size = New-Object System.Drawing.Size(32, 26); $btnSettings.Location = New-Object System.Drawing.Point(112, 8)
Set-FlatButton $btnSettings $C.Muted $C.Bg $C.Bg
$form.Controls.Add($btnSettings)
$tip.SetToolTip($btnSettings, (L "الإعدادات"))
$setMenu = New-Object System.Windows.Forms.ContextMenuStrip
$setMenu.RightToLeft = $RtlFlag; $setMenu.ShowImageMargin = $false; $setMenu.Font = $F.Label
$smPrice  = $setMenu.Items.Add((L "سعر الكيلو..."))
$smParts  = $setMenu.Items.Add((L "قطع الجهاز..."))
$smAlerts = $setMenu.Items.Add((L "التنبيهات..."))
[void]$setMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$smGame   = New-Object System.Windows.Forms.ToolStripMenuItem((L "عدّاد فوق الألعاب")); [void]$setMenu.Items.Add($smGame)
$smOvCfg  = $setMenu.Items.Add((L "تخصيص عدّاد اللعب..."))
[void]$setMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$smCompact = New-Object System.Windows.Forms.ToolStripMenuItem((L "عدّاد مصغّر")); [void]$setMenu.Items.Add($smCompact)
$smFolder = $setMenu.Items.Add((L "فتح مجلد البرنامج"))
$setMenu.ShowCheckMargin = $true
Set-DarkMenu $setMenu; Set-DarkMenu $menu; Set-DarkMenu $miPos.DropDown
$setMenu.Add_Opening({ $smGame.Checked = $script:GameOverlay; $smCompact.Checked = $script:Compact })
$smPrice.Add_Click({ Show-Meter; if ($script:Compact) { Set-Compact $false }; Set-PriceEditing $true })
$smParts.Add_Click({ Show-PartsDialog })
$smAlerts.Add_Click({ $btnAlerts.PerformClick() })
$smGame.Add_Click({ $miGame.PerformClick() })
$smOvCfg.Add_Click({ if (-not $script:OverlayDialog) { Show-OverlayDialog } })
$smCompact.Add_Click({ Set-Compact (-not $script:Compact) })
$smFolder.Add_Click({ Start-Process explorer.exe $Dir })
$btnSettings.Add_Click({ $setMenu.Show($btnSettings, (New-Object System.Drawing.Point(0, $btnSettings.Height))) })
$miSettings = New-Object System.Windows.Forms.ToolStripMenuItem((L "الإعدادات"))
$miSettings.Add_Click({ Show-Meter; $setMenu.Show($btnSettings, (New-Object System.Drawing.Point(0, $btnSettings.Height))) })
$menu.Items.Insert(4, $miSettings)

# ---------- شريط صغير فوق الشاشة: الواط وتكلفة اليوم ----------
$bar = New-Object System.Windows.Forms.Form
$bar.FormBorderStyle = "None"; $bar.ShowInTaskbar = $false; $bar.TopMost = $true; $bar.StartPosition = "Manual"
$bar.BackColor = $C.Bg; $bar.Size = New-Object System.Drawing.Size(210, 28); $bar.Opacity = 0.92
$bar.GetType().GetProperty("DoubleBuffered", [Reflection.BindingFlags]"NonPublic,Instance").SetValue($bar, $true, $null)
[void]$bar.Handle
try { $ex = [PMGame]::GetWindowLong($bar.Handle, -20); [void][PMGame]::SetWindowLong($bar.Handle, -20, ($ex -bor 0x80 -bor 0x8000000)) } catch {}   # ما بياخد التركيز ولا بيطلع بـ Alt+Tab
$BarFontN = New-Object System.Drawing.Font($numFamily, 10.5, [System.Drawing.FontStyle]::Bold)
$BarFontL = New-Object System.Drawing.Font("Segoe UI", 8.5)
$BarFontI = New-Object System.Drawing.Font("Segoe MDL2 Assets", 9)
$script:BarShown = $false
$script:BarParts = @()
$BarTf = [System.Windows.Forms.TextFormatFlags]::NoPadding -bor [System.Windows.Forms.TextFormatFlags]::SingleLine -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter

# الأجزاء من اليمين للشمال: ⚡ 172 واط | اليوم 11.46 شيكل
function Get-BarParts {
    $w = [double]$script:Now.Total
    $wc = $C.Text
    $al = $script:Alerts
    if ($al.WattOn) { if ($w -ge [double]$al.WattLimit * 1.25) { $wc = $C.Hot } elseif ($w -ge [double]$al.WattLimit) { $wc = $C.Amber } }
    $cost = (Get-Period 1).Cost
    @(
        @{ T = [string][char]0xE945; F = $BarFontI; C = $C.Amber; G = 4 }
        @{ T = ("{0:N0}" -f $w); F = $BarFontN; C = $wc; G = 3 }
        @{ T = (L "واط"); F = $BarFontL; C = $C.Muted; G = 9 }
        @{ T = "|"; F = $BarFontL; C = $C.Line; G = 9 }
        @{ T = (L "اليوم"); F = $BarFontL; C = $C.Muted; G = 4 }
        @{ T = $cost.ToString("0.00", $inv); F = $BarFontN; C = $C.Text; G = 3 }
        @{ T = $Currency; F = $BarFontL; C = $C.Muted; G = 9 }
        @{ T = "|"; F = $BarFontL; C = $C.Line; G = 9 }
        @{ T = [string][char]0xEC0A; F = $BarFontI; C = $(if ($script:Eco.On) { $C.Mon } else { $C.Muted }); G = 0 }   # زر وضع التوفير، دايماً آخر واحد
    )
}
function Get-BarDefaultPos {
    $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    New-Object System.Drawing.Point(($wa.Right - $bar.Width - 16), ($wa.Bottom - $bar.Height - 12))
}
function Set-BarPlace {
    $pt = $null
    if ($script:BarPos -match '^(-?\d+),(-?\d+)$') { $pt = New-Object System.Drawing.Point([int]$Matches[1], [int]$Matches[2]) }
    # إذا المكان المحفوظ صار برا الشاشات (تغيّرت الشاشة) بنرجعه للزاوية
    if ($pt) {
        $r = New-Object System.Drawing.Rectangle($pt, $bar.Size); $ok = $false
        foreach ($s in [System.Windows.Forms.Screen]::AllScreens) { if ($s.WorkingArea.IntersectsWith($r)) { $ok = $true } }
        if (-not $ok) { $pt = $null }
    }
    if (-not $pt) { $pt = Get-BarDefaultPos }
    $bar.Location = $pt
}
function Update-Bar {
    $want = $script:BarOn -and -not $script:Game
    if ($want) {
        $script:BarParts = Get-BarParts
        $tw = 20
        foreach ($pt in $script:BarParts) { $tw += [System.Windows.Forms.TextRenderer]::MeasureText($pt.T, $pt.F, (New-Object System.Drawing.Size(500, 40)), $BarTf).Width + $pt.G }
        if ($bar.Width -ne $tw) {
            $right = $bar.Right
            $bar.Width = $tw
            if ($script:BarShown) { $bar.Left = $right - $tw }   # بيكبر لجهة الشمال وطرفه اليمين ثابت
        }
    }
    if ($want -and -not $script:BarShown) {
        Set-BarPlace
        [void][PMGame]::ShowWindow($bar.Handle, 4)
        $script:BarShown = $true
    } elseif (-not $want -and $script:BarShown) {
        [void][PMGame]::ShowWindow($bar.Handle, 0); $script:BarShown = $false
    }
    if ($script:BarShown -and -not $setMenu.Visible) {
        [void][PMGame]::SetWindowPos($bar.Handle, [IntPtr](-1), 0, 0, 0, 0, 0x0001 -bor 0x0002 -bor 0x0010)   # بيضل فوق، بدون ما ياخد التركيز
        $bar.Invalidate()
    }
}
$bar.Add_Paint({
    param($sender, $ev)
    $g = $ev.Graphics
    $pen = New-Object System.Drawing.Pen($C.Line); $g.DrawRectangle($pen, 0, 0, $bar.Width - 1, $bar.Height - 1); $pen.Dispose()
    $x = if ($IsRtl) { $bar.Width - 10 } else { 10 }
    foreach ($pt in $script:BarParts) {
        $sz = [System.Windows.Forms.TextRenderer]::MeasureText($pt.T, $pt.F, (New-Object System.Drawing.Size(500, 40)), $BarTf)
        if ($IsRtl) { $x -= $sz.Width }
        $rc = New-Object System.Drawing.Rectangle([int]$x, 0, $sz.Width, $bar.Height)
        [System.Windows.Forms.TextRenderer]::DrawText($g, $pt.T, $pt.F, $rc, $pt.C, $BarTf)
        $script:BarEcoR = if ($IsRtl) { $x + $sz.Width + 6 } else { $x - 6 }      # من هالنقطة لطرف الشريط هو زر التوفير
        if ($IsRtl) { $x -= $pt.G } else { $x += $sz.Width + $pt.G }
    }
})
# سحب بالماوس، ودبل كليك بيفتح العدّاد، وكليك يمين الإعدادات
$script:BarDrag = $null; $script:BarEcoR = if ($IsRtl) { 0 } else { 9999 }
function Test-BarEco($mx) { if ($IsRtl) { $mx -le $script:BarEcoR } else { $mx -ge $script:BarEcoR } }
$bar.Add_MouseDown({
    param($sender, $ev)
    if ($ev.Button -eq 'Left') {
        if (Test-BarEco $ev.X) { $script:BarDrag = $null; if ($ev.Clicks -lt 2) { Switch-Eco }; return }
        if ($ev.Clicks -ge 2) { $script:BarDrag = $null; Show-Meter; return }
        $script:BarDrag = New-Object System.Drawing.Point($ev.X, $ev.Y)
    }
})
$bar.Add_MouseMove({
    param($sender, $ev)
    $cw0 = if (-not $script:BarDrag -and (Test-BarEco $ev.X)) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::SizeAll }
    if ($bar.Cursor -ne $cw0) { $bar.Cursor = $cw0 }
    if ($script:BarDrag -and $ev.Button -eq 'Left') {
        $cp = [System.Windows.Forms.Cursor]::Position
        $bar.Location = New-Object System.Drawing.Point(($cp.X - $script:BarDrag.X), ($cp.Y - $script:BarDrag.Y))
    }
})
$bar.Add_MouseUp({
    param($sender, $ev)
    if ($ev.Button -eq 'Left' -and $script:BarDrag) {
        $script:BarDrag = $null
        $p0 = "{0},{1}" -f $bar.Left, $bar.Top
        if ($p0 -ne $script:BarPos) { $script:BarPos = $p0; Save-Settings }
    } elseif ($ev.Button -eq 'Right') {
        $setMenu.Show($bar, (New-Object System.Drawing.Point(0, $bar.Height)))   # تحت الشريط (أو فوقه إذا ما في مكان)
    }
})
$bar.Cursor = [System.Windows.Forms.Cursors]::SizeAll
$tip.SetToolTip($bar, (L "اسحبه لأي مكان. دبل كليك بيفتح العدّاد، وكليك يمين للإعدادات. الورقة بتشغّل وضع التوفير وبتطفيه."))

function Set-BarOn([bool]$on) { $script:BarOn = $on; $smBar.Checked = $on; $miBar.Checked = $on; Save-Settings; Update-Bar }
$smBar = New-Object System.Windows.Forms.ToolStripMenuItem((L "شريط فوق الشاشة"))
$setMenu.Items.Insert(7, $smBar)
$smBar.Add_Click({ Set-BarOn (-not $script:BarOn) })
$miBar = New-Object System.Windows.Forms.ToolStripMenuItem((L "شريط فوق الشاشة"))
$miBar.Checked = $script:BarOn
$miBar.Add_Click({ Set-BarOn (-not $script:BarOn) })
$menu.Items.Insert(4, $miBar)
$setMenu.Add_Opening({ $smBar.Checked = $script:BarOn })
$smEco = New-Object System.Windows.Forms.ToolStripMenuItem((L "وضع التوفير")); $setMenu.Items.Insert(0, $smEco)
$miEco = New-Object System.Windows.Forms.ToolStripMenuItem((L "وضع التوفير")); $menu.Items.Insert(1, $miEco)
$smEco.Add_Click({ Switch-Eco }); $miEco.Add_Click({ Switch-Eco })
$setMenu.Add_Opening({ $smEco.Checked = [bool]$script:Eco.On }); $menu.Add_Opening({ $miEco.Checked = [bool]$script:Eco.On })
# اللغة: العدّاد بيعيد تشغيل حاله بالجديدة
function Set-Language([string]$lg) {
    if ($lg -eq $script:Lang) { return }
    foreach ($fm in [System.Windows.Forms.Application]::OpenForms) { if ($fm.Modal) { return } }   # في نافذة مفتوحة
    $script:Lang = $lg; Save-Settings
    if ($form.Visible) { New-Item -ItemType File $ShowFlag -Force | Out-Null }
    # أمر عادي مقروء (مش مشفّر): بيستنى العدّاد يسكّر وبعدين بيشغّل المهمة من جديد
    $cmd = "Wait-Process -Id $PID -ErrorAction SilentlyContinue; foreach (`$n in 1..10) { Start-Sleep -Milliseconds 700; schtasks.exe /run /tn PowerMeter | Out-Null; Start-Sleep -Milliseconds 800; if ((Get-ScheduledTask PowerMeter).State -eq 'Running') { break } }"
    Start-Process powershell.exe -WindowStyle Hidden -ArgumentList ('-NoProfile -Command "' + $cmd + '"')
    $script:Exiting = $true; $form.Close()
}
$smLang = New-Object System.Windows.Forms.ToolStripMenuItem($(if ($IsRtl) { "اللغة / Language" } else { "Language / اللغة" }))
foreach ($lv in @(@("ar", "العربية"), @("en", "English"))) {
    $li = New-Object System.Windows.Forms.ToolStripMenuItem($lv[1]); $li.Tag = $lv[0]; $li.Checked = ($lv[0] -eq $script:Lang)
    $li.Add_Click({ param($sender, $ev) Set-Language ([string]$sender.Tag) })
    [void]$smLang.DropDownItems.Add($li)
}
Set-DarkMenu $smLang.DropDown
# نوع الجهاز، وصحة البطارية (لابتوب بس)
[void]$setMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$smDev = New-Object System.Windows.Forms.ToolStripMenuItem((L "نوع الجهاز"))
foreach ($dv in @(@("PC", (L "كمبيوتر مكتبي")), @("Laptop", (L "لابتوب")))) {
    $di = New-Object System.Windows.Forms.ToolStripMenuItem($dv[1]); $di.Tag = $dv[0]
    $di.Add_Click({
        param($sender, $ev)
        $lapNew = ($sender.Tag -eq 'Laptop')
        $script:DeviceType = [string]$sender.Tag
        if ($lapNew -ne $script:IsLaptop) {
            # كفاءة افتراضية: شاحن لابتوب 90%، باور سبلاي 87% (إذا ما غيّرها المستخدم)
            if ($lapNew -and $script:PsuEff -eq 87) { $script:PsuEff = 90.0 } elseif (-not $lapNew -and $script:PsuEff -eq 90) { $script:PsuEff = 87.0 }
            $script:IsLaptop = $lapNew; $script:Bat = $null
        }
        Save-Settings; $form.Invalidate()
    })
    [void]$smDev.DropDownItems.Add($di)
}
Set-DarkMenu $smDev.DropDown
[void]$setMenu.Items.Add($smLang); [void]$setMenu.Items.Add($smDev)
# ---------- التحديثات: مرة باليوم منسأل GitHub عن آخر إصدار ----------
$UpdateApi = "https://api.github.com/repos/ahmedaboshaqfa/power-meter/releases/latest"
$script:UpdNew = $null; $script:UpdJob = $null; $script:UpdDl = $null; $script:UpdManual = $false
$script:UpdAt = (Get-Date).AddHours(-24).AddSeconds(90)   # أول فحص بعد دقيقة ونص من التشغيل
Get-ChildItem $env:TEMP -Filter "PowerMeter-Setup-*.exe" -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
function Get-TagVersion([string]$tag) { $v = $null; if ([version]::TryParse(($tag -replace '^[vV]', ''), [ref]$v)) { $v } else { $null } }
function Start-Bg([scriptblock]$sb, [object[]]$argv) {   # بيشتغل بالخلفية عشان النافذة ما تعلق
    $ps = [powershell]::Create(); [void]$ps.AddScript($sb); foreach ($a in $argv) { [void]$ps.AddArgument($a) }
    @{ Ps = $ps; H = $ps.BeginInvoke() }
}
function Get-BgResult($j) { $r = $null; try { $r = @($j.Ps.EndInvoke($j.H))[0] } catch {}; $j.Ps.Dispose(); $r }
function Start-UpdateCheck([bool]$manual) {
    if ($script:UpdJob) { return }
    $script:UpdManual = $manual; $script:UpdAt = Get-Date
    $script:UpdJob = Start-Bg {
        param($url)
        $ErrorActionPreference = 'Stop'
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $r = Invoke-RestMethod $url -Headers @{ 'User-Agent' = 'PowerMeter' } -TimeoutSec 15 -ErrorAction Stop
        $a = @($r.assets | Where-Object { $_.name -like '*.exe' })[0]
        [pscustomobject]@{ Tag = [string]$r.tag_name; Url = [string]$a.browser_download_url; Size = [double]$a.size; Sha = ([string]$a.digest -replace '^sha256:', '') }
    } @($UpdateApi)
}
function Start-UpdateDownload {
    $nu = $script:UpdNew; if (-not $nu -or $script:UpdDl) { return }
    $path = Join-Path $env:TEMP ("PowerMeter-Setup-" + ($nu.Tag -replace '^[vV]', '') + ".exe")
    $script:UpdDl = Start-Bg {
        param($url, $out, $sha)
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $wc = New-Object Net.WebClient; $wc.Headers['User-Agent'] = 'PowerMeter'; $wc.DownloadFile($url, $out); $wc.Dispose()
        if ($sha -and (Get-FileHash $out -Algorithm SHA256).Hash -ne $sha) { Remove-Item $out -Force; throw "bad hash" }   # الملف لازم يطابق اللي على GitHub
        $out
    } @($nu.Url, $path, $nu.Sha)
    $Notifier.Show(3000, (L "تثبيت التحديث"), (L "عم ينزل التحديث..."), "Info")
}
# ملف التثبيت بيوقف العدّاد، بيحدّث، وبيرجّع يشغّله
function Start-UpdateSetup([string]$exe) { Start-Process $exe -ArgumentList "`"/dir:$Dir`"", "/lang:$($script:Lang)" }
function Install-Update {
    $nu = $script:UpdNew; if (-not $nu -or $script:UpdDl) { return }
    $opt = if ($IsRtl) { [System.Windows.Forms.MessageBoxOptions]::RtlReading -bor [System.Windows.Forms.MessageBoxOptions]::RightAlign } else { [System.Windows.Forms.MessageBoxOptions]0 }
    $msg = ((L "في إصدار جديد {0} ({1:N1} MB). بدك تنزّله وتثبّته هلأ؟") -f ($nu.Tag -replace '^[vV]', ''), ($nu.Size / 1MB)) + "`n`n" + (L "العدّاد بيسكّر شوي وبيرجع لحاله، وبتقدر تختار تخلي تقاريرك أو تحذفها.")
    $ans = [System.Windows.Forms.MessageBox]::Show($msg, (L "تثبيت التحديث"), [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Information, [System.Windows.Forms.MessageBoxDefaultButton]::Button1, $opt)
    if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) { Start-UpdateDownload }
}
function Test-Update {   # بالتايمر: الفحص اليومي، ونتيجة الفحص والتنزيل
    if ($script:UpdCfg.On -and -not $script:UpdJob -and ((Get-Date) - $script:UpdAt).TotalHours -ge 24) { Start-UpdateCheck $false }
    $j = $script:UpdJob
    if ($j -and $j.H.IsCompleted) {
        $script:UpdJob = $null; $res = Get-BgResult $j; $man = $script:UpdManual
        if (-not $res -or -not $res.Tag) { if ($man) { $Notifier.Show(5000, (L "التحديثات"), (L "ما قدرت أوصل لـ GitHub. تأكد من الإنترنت."), [System.Windows.Forms.ToolTipIcon]::Warning) } }
        else {
            $nv = Get-TagVersion $res.Tag; $cv = Get-TagVersion $AppVersion
            if ($nv -and $cv -and $nv -gt $cv -and $res.Url) {
                $script:UpdNew = $res
                if ($man) { $script:UpdCfg.Seen = $res.Tag; Save-Settings; Install-Update }   # البحث باليد: بيسأل وبينزّل على طول
                elseif ($script:UpdCfg.Seen -ne $res.Tag) {
                    $script:UpdCfg.Seen = $res.Tag; Save-Settings
                    $Notifier.Show(10000, ((L "في تحديث جديد {0}") -f ($res.Tag -replace '^[vV]', '')), (L "من الإعدادات ⚙ اختار «تثبيت التحديث»."), "Info")
                }
            } else {
                $script:UpdNew = $null
                if ($man) { $Notifier.Show(5000, (L "التحديثات"), ((L "عندك آخر إصدار ({0}).") -f $AppVersion), "Info") }
            }
        }
    }
    $d = $script:UpdDl
    if ($d -and $d.H.IsCompleted) {
        $script:UpdDl = $null; $exe = Get-BgResult $d
        if ($exe -and (Test-Path $exe)) { Start-UpdateSetup $exe }
        else { $Notifier.Show(5000, (L "تثبيت التحديث"), (L "ما زبط تنزيل التحديث. جرّب كمان شوي."), [System.Windows.Forms.ToolTipIcon]::Warning) }
    }
}
# البحث عن تحديث: بقائمة ⚙ وقائمة الأيقونة ونافذة «عن البرنامج»
$smUpdNow = New-Object System.Windows.Forms.ToolStripMenuItem((L "البحث عن تحديث")); [void]$setMenu.Items.Add($smUpdNow)
$miUpdNow = New-Object System.Windows.Forms.ToolStripMenuItem((L "البحث عن تحديث")); $menu.Items.Insert([math]::Max(0, $menu.Items.Count - 1), $miUpdNow)
$smUpdNow.Add_Click({ Start-UpdateCheck $true }); $miUpdNow.Add_Click({ Start-UpdateCheck $true })
# بند التثبيت بيطلع فوق بالقائمتين بس لما يكون في تحديث
$smUpdGo = New-Object System.Windows.Forms.ToolStripMenuItem(""); $smUpdGo.ForeColor = $C.Amber; $setMenu.Items.Insert(0, $smUpdGo)
$miUpdGo = New-Object System.Windows.Forms.ToolStripMenuItem(""); $miUpdGo.ForeColor = $C.Amber; $menu.Items.Insert(0, $miUpdGo)
$smUpdGo.Add_Click({ Install-Update }); $miUpdGo.Add_Click({ Install-Update })
foreach ($mn in $setMenu, $menu) {
    $mn.Add_Opening({
        $txt = if ($script:UpdNew) { (L "تثبيت التحديث {0}...") -f ($script:UpdNew.Tag -replace '^[vV]', '') } else { "" }
        foreach ($gi in $smUpdGo, $miUpdGo) { $gi.Text = $txt; $gi.Visible = [bool]$script:UpdNew }
        $busy = [bool]($script:UpdJob -or $script:UpdDl)
        foreach ($gi in $smUpdNow, $miUpdNow) { $gi.Enabled = -not $busy; $gi.Text = if ($busy) { (L "عم يبحث عن تحديث...") } else { (L "البحث عن تحديث") } }
    })
}
$smBright = New-Object System.Windows.Forms.ToolStripMenuItem((L "السحب حسب سطوع الشاشة")); [void]$setMenu.Items.Add($smBright)
$smBright.Add_Click({ $script:BrightOn = -not $script:BrightOn; Save-Settings; $form.Invalidate() })
$setMenu.Add_Opening({
    $smBright.Checked = $script:BrightOn
    $pb = Get-PanelBrightness; if ($null -eq $pb) { $es = Get-ExternalScreen; if ($es.B -ge 0) { $pb = $es.B } }
    $smBright.Text = if ($null -ne $pb) { (L "السحب حسب سطوع الشاشة، هلأ {0:N0}%") -f $pb } else { (L "السحب حسب سطوع الشاشة (ما انقرأ)") }
})
# الباور سبلاي: القدرة والشهادة (كمبيوتر بس)
$PsuNames = @(@("", (L "مش عارف")), @("White", "White"), @("Bronze", "Bronze"), @("Silver", "Silver"), @("Gold", "Gold"), @("Platinum", "Platinum"), @("Titanium", "Titanium"))
function Get-PsuText {
    if (-not (Test-PsuCurve)) { return ((L "الكفاءة هلأ ثابتة على {0:N0}%. اكتب القدرة واختار الشهادة لتصير حسب الحمل.") -f $script:PsuEff) }
    $ld = [double]$script:PsuLoad; if ($ld -le 0) { return "" }
    (L "قطع الجهاز هلأ بتاخد {0:N0} واط، والكفاءة {1:N0}%. يعني بيضيع بالباور سبلاي حوالي {2:N0} واط.") -f $ld, (100.0 * $ld / ($ld + (Get-PsuLoss $ld))), (Get-PsuLoss $ld)
}
function Show-PsuDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = (L "الباور سبلاي")
    $dlg.FormBorderStyle = "FixedToolWindow"; $dlg.StartPosition = "Manual"; $dlg.TopMost = $true; $dlg.ShowInTaskbar = $false
    $dlg.BackColor = $C.Bg; $dlg.ForeColor = $C.Text; $dlg.Font = $F.Label
    $dlg.RightToLeft = $RtlFlag; $dlg.RightToLeftLayout = $IsRtl
    $dlg.ClientSize = New-Object System.Drawing.Size(336, 262)
    $dlg.Location = New-Object System.Drawing.Point([math]::Max(0, $form.Left - 346), [math]::Max(0, $form.Top))
    $dlg.Add_HandleCreated({ try { $v = 1; [void][PMNative]::DwmSetWindowAttribute($this.Handle, 20, [ref]$v, 4) } catch {} })
    $dlg.Controls.Add((New-DlgLabel (L "قدرته") 16 16 100 26 $C.Text $F.Label))
    $script:PsNum = New-DlgNumber $script:PsuWatts 120 16
    $script:PsNum.Maximum = 2500; $script:PsNum.Increment = 50; $script:PsNum.Size = New-Object System.Drawing.Size(86, 26)
    $dlg.Controls.Add($script:PsNum)
    $dlg.Controls.Add((New-DlgLabel (L "واط") 212 17 60 24 $C.Muted $F.Small))
    $dlg.Controls.Add((New-DlgLabel (L "الشهادة") 16 54 100 26 $C.Text $F.Label))
    $script:PsBox = New-Object System.Windows.Forms.ComboBox
    $script:PsBox.DropDownStyle = "DropDownList"; $script:PsBox.FlatStyle = "Flat"; $script:PsBox.BackColor = $C.Cell; $script:PsBox.ForeColor = $C.Text
    $script:PsBox.Location = New-Object System.Drawing.Point(120, 54); $script:PsBox.Size = New-Object System.Drawing.Size(200, 26)
    foreach ($pnm in $PsuNames) { [void]$script:PsBox.Items.Add($pnm[1]); if ($pnm[0] -eq $script:PsuCert) { $script:PsBox.SelectedIndex = $script:PsBox.Items.Count - 1 } }
    if ($script:PsBox.SelectedIndex -lt 0) { $script:PsBox.SelectedIndex = 0 }
    $dlg.Controls.Add($script:PsBox)
    $dlg.Controls.Add((New-DlgLabel (L "التنتين مكتوبين على ستيكر الباور سبلاي أو على كرتونته. إذا مش عارفهم خليهم زي ما هم.") 16 90 304 44 $C.Muted $F.Small))
    $dlg.Controls.Add((New-DlgLabel (Get-PsuText) 16 142 304 48 $C.Amber $F.Small))
    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = (L "حفظ"); $btnOk.Font = $F.Title; $btnOk.Size = New-Object System.Drawing.Size(110, 34); $btnOk.Location = New-Object System.Drawing.Point(16, 212)
    Set-FlatButton $btnOk $C.Bg $C.Amber $C.Amber
    $btnOk.FlatAppearance.MouseOverBackColor = New-Color "#F0C26A"
    $btnOk.Add_Click({
        $script:PsuWatts = [double]$script:PsNum.Value; $script:PsuCert = [string]$PsuNames[$script:PsBox.SelectedIndex][0]
        Save-Settings; $script:PsuDialog.Close()
        $script:Notice = if (Test-PsuCurve) { (L "صارت كفاءة الباور سبلاي حسب الحمل") } else { (L "كفاءة الباور سبلاي ثابتة") }; $script:NoticeUntil = (Get-Date).AddSeconds(8)
        $form.Invalidate()
    })
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = (L "إلغاء"); $btnCancel.Font = $F.Label; $btnCancel.Size = New-Object System.Drawing.Size(80, 34); $btnCancel.Location = New-Object System.Drawing.Point(134, 212)
    Set-FlatButton $btnCancel $C.Text $C.Bg $C.Line
    $btnCancel.Add_Click({ $script:PsuDialog.Close() })
    $dlg.Controls.Add($btnOk); $dlg.Controls.Add($btnCancel); $dlg.AcceptButton = $btnOk; $dlg.CancelButton = $btnCancel
    $script:PsuDialog = $dlg
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose(); $script:PsuDialog = $null
}
$smPsu = $setMenu.Items.Add((L "الباور سبلاي..."))
$smPsu.Add_Click({ if (-not $script:PsuDialog) { Show-PsuDialog } })
$setMenu.Add_Opening({ $smPsu.Visible = -not $script:IsLaptop })
# شاحن اللابتوب: قدرته، وحالة المعايرة من البطارية
function Get-CalText {
    $cal = $script:BatCal
    if (-not $script:HasBattery) { return (L "ما لقيت بطارية على هاد الجهاز، فما في معايرة.") }
    if ($cal.Seconds -ge $CalNeed) { return ((L "المعايرة جاهزة: الشاشة وباقي القطع بتسحب حوالي {0:N0} واط. بتتحسّن لحالها كل ما تشتغل عالبطارية.") -f $cal.Watts) }
    $left = [int][math]::Ceiling(($CalNeed - $cal.Seconds) / 60)
    if ($script:Now.FromBattery) { return ((L "عم يتعاير هلأ. ضايل حوالي {0} دقايق عالبطارية.") -f $left) }
    (L "لسا ما تعاير. شيل الشاحن حوالي {0} دقايق واشتغل عادي، والعدّاد بيتعاير لحاله.") -f $left
}
function Show-ChargerDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = (L "شاحن اللابتوب")
    $dlg.FormBorderStyle = "FixedToolWindow"; $dlg.StartPosition = "Manual"; $dlg.TopMost = $true; $dlg.ShowInTaskbar = $false
    $dlg.BackColor = $C.Bg; $dlg.ForeColor = $C.Text; $dlg.Font = $F.Label
    $dlg.RightToLeft = $RtlFlag; $dlg.RightToLeftLayout = $IsRtl
    $dlg.ClientSize = New-Object System.Drawing.Size(336, 296)
    $dlg.Location = New-Object System.Drawing.Point([math]::Max(0, $form.Left - 346), [math]::Max(0, $form.Top))
    $dlg.Add_HandleCreated({ try { $v = 1; [void][PMNative]::DwmSetWindowAttribute($this.Handle, 20, [ref]$v, 4) } catch {} })
    $dlg.Controls.Add((New-DlgLabel (L "قدرة الشاحن") 16 16 150 26 $C.Text $F.Label))
    $script:ChNum = New-DlgNumber $script:ChargerW 170 16
    $script:ChNum.Maximum = 500; $script:ChNum.Size = New-Object System.Drawing.Size(76, 26)
    $dlg.Controls.Add($script:ChNum)
    $dlg.Controls.Add((New-DlgLabel (L "واط") 250 17 70 24 $C.Muted $F.Small))
    $dlg.Controls.Add((New-DlgLabel (L "مكتوبة على الشاحن (W). إذا مش مكتوبة، اضرب الفولت بالأمبير جنب كلمة Output. إذا مش عارفها خليها 0.") 16 48 304 56 $C.Muted $F.Small))
    $sep = New-Object System.Windows.Forms.Label; $sep.Size = New-Object System.Drawing.Size(304, 1); $sep.Location = New-Object System.Drawing.Point(16, 114); $sep.BackColor = $C.Line; $dlg.Controls.Add($sep)
    $dlg.Controls.Add((New-DlgLabel (L "المعايرة من البطارية") 16 124 304 26 $C.Text $F.Label))
    $script:ChCal = New-DlgLabel (Get-CalText) 16 152 304 46 $C.Muted $F.Small
    $dlg.Controls.Add($script:ChCal)
    $lnkCal = New-Object System.Windows.Forms.LinkLabel
    $lnkCal.Text = (L "عاير من جديد"); $lnkCal.Font = $F.Small; $lnkCal.AutoSize = $true; $lnkCal.Location = New-Object System.Drawing.Point(16, 206)
    $lnkCal.LinkColor = $C.Amber; $lnkCal.ActiveLinkColor = $C.Text; $lnkCal.LinkBehavior = "HoverUnderline"
    $lnkCal.Add_LinkClicked({ Reset-BatCal; Save-Settings; $script:ChCal.Text = Get-CalText })
    $dlg.Controls.Add($lnkCal)
    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = (L "حفظ"); $btnOk.Font = $F.Title; $btnOk.Size = New-Object System.Drawing.Size(110, 34); $btnOk.Location = New-Object System.Drawing.Point(16, 246)
    Set-FlatButton $btnOk $C.Bg $C.Amber $C.Amber
    $btnOk.FlatAppearance.MouseOverBackColor = New-Color "#F0C26A"
    $btnOk.Add_Click({ $script:ChargerW = [double]$script:ChNum.Value; Save-Settings; $script:ChargerDialog.Close(); $form.Invalidate() })
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = (L "إلغاء"); $btnCancel.Font = $F.Label; $btnCancel.Size = New-Object System.Drawing.Size(80, 34); $btnCancel.Location = New-Object System.Drawing.Point(134, 246)
    Set-FlatButton $btnCancel $C.Text $C.Bg $C.Line
    $btnCancel.Add_Click({ $script:ChargerDialog.Close() })
    $dlg.Controls.Add($btnOk); $dlg.Controls.Add($btnCancel); $dlg.AcceptButton = $btnOk; $dlg.CancelButton = $btnCancel
    $script:ChargerDialog = $dlg
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose(); $script:ChargerDialog = $null
}
$smCharger = $setMenu.Items.Add((L "شاحن اللابتوب..."))
$smCharger.Add_Click({ if (-not $script:ChargerDialog) { Show-ChargerDialog } })
$smBat = $setMenu.Items.Add((L "صحة البطارية"))
$setMenu.Add_Opening({
    foreach ($o in $smDev.DropDownItems) { $o.Checked = (($o.Tag -eq 'Laptop') -eq [bool]$script:IsLaptop) }
    $smBat.Visible = [bool]$script:IsLaptop; $smCharger.Visible = [bool]$script:IsLaptop
})
if ($true) {
    $setMenu.Add_Opening({
        if (-not $script:IsLaptop) { return }
        $cp = Get-BatteryCaps
        $smBat.Text = if ($cp -and $null -ne $cp.Health) { (L "صحة البطارية: {0:N0}%") -f $cp.Health } else { (L "صحة البطارية: غير معروفة") }
    })
    $smBat.Add_Click({
        $cp = Get-BatteryCaps
        $msg = if ($cp -and $cp.Design -gt 0) { (L "البطارية هلأ بتشحن لحد {0} واط ساعة، وهي جديدة كانت {1} واط ساعة. يعني ضايل من سعتها {2:N0}%.") -f ($cp.Full / 1000).ToString("0.0", $inv), ($cp.Design / 1000).ToString("0.0", $inv), $cp.Health } else { (L "الويندوز ما بيعطي سعة البطارية على هاد الجهاز.") }
        $Notifier.Show(10000, (L "صحة البطارية"), $msg, [System.Windows.Forms.ToolTipIcon]::Info)
    })
}
# ---------- عن البرنامج ----------
# من وين انقرأ المعالج والكرت (بيساعد لو حدا اشتكى إن القراءة غلط)
function Get-SourceText([string]$what) {
    if ($what -eq 'cpu') {
        $nm = if ($CpuName) { $CpuName } else { $CpuVendor }
        $src = switch ($script:CpuSrc) { 'win' { (L "عدّاد الويندوز") } 'sensor' { (L "حسّاس المعالج") } default { $(if ($null -ne $script:Now.Cpu) { "" } else { "est" }) } }
    } else {
        $nm = if ($GpuName) { $GpuName } else { (L "كرت المعالج المدمج") }
        $src = if ($GpuVendor -eq 'NVIDIA' -and $null -ne $script:Now.Gpu) { (L "درايفر NVIDIA") } elseif ($GpuVendor -eq 'AMD' -and $null -ne $script:Now.Gpu) { (L "حسّاس الكرت") } elseif ($GpuVendor) { (L "ما انقرأ") } else { "est" }
    }
    if ($src -eq "est") { (L "{0}، تقديري (من قطع الجهاز)") -f $nm } elseif ($src) { (L "{0}، من {1}") -f $nm, $src } else { $nm }
}
function Show-AboutDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = (L "عن البرنامج")
    $dlg.FormBorderStyle = "FixedToolWindow"; $dlg.StartPosition = "Manual"; $dlg.TopMost = $true; $dlg.ShowInTaskbar = $false
    $dlg.BackColor = $C.Bg; $dlg.ForeColor = $C.Text; $dlg.Font = $F.Label
    $dlg.RightToLeft = $RtlFlag; $dlg.RightToLeftLayout = $IsRtl
    $dlg.ClientSize = New-Object System.Drawing.Size(336, 330)
    $dlg.Location = New-Object System.Drawing.Point([math]::Max(0, $form.Left - 346), [math]::Max(0, $form.Top))
    $dlg.Add_HandleCreated({ try { $v = 1; [void][PMNative]::DwmSetWindowAttribute($this.Handle, 20, [ref]$v, 4) } catch {} })
    $dlg.Controls.Add((New-DlgLabel (L "عدّاد الكهرباء") 16 14 200 26 $C.Amber $F.Title))
    $dlg.Controls.Add((New-DlgLabel ((L "الإصدار {0}") -f $AppVersion) 16 40 304 20 $C.Muted $F.Small))
    $dlg.Controls.Add((New-DlgLabel "© $OwnerYear $OwnerName" 16 72 304 24 $C.Text $F.Title))
    $dlg.Controls.Add((New-DlgLabel (L "مفتوح المصدر برخصة MIT") 16 96 304 22 $C.Text $F.Label))
    $dlg.Controls.Add((New-DlgLabel ((L "الجوال: {0}") -f $OwnerPhone) 16 120 304 22 $C.Text $F.Label))
    $dlg.Controls.Add((New-DlgLabel ((L "المعالج: {0}") -f (Get-SourceText 'cpu')) 16 150 304 22 $C.Muted $F.Small))
    $dlg.Controls.Add((New-DlgLabel ((L "الكرت: {0}") -f (Get-SourceText 'gpu')) 16 172 304 22 $C.Muted $F.Small))
    $dlg.Controls.Add((New-DlgLabel (L "بيستعمل LibreHardwareMonitor و PresentMon و PawnIO، وحقوقهم لأصحابهم.") 16 200 304 36 $C.Muted $F.Small))
    $btnOk = New-Object System.Windows.Forms.Button
    $chkUpd = New-Object System.Windows.Forms.CheckBox
    $chkUpd.Text = (L "افحص عن تحديثات كل يوم"); $chkUpd.Checked = [bool]$script:UpdCfg.On; $chkUpd.Font = $F.Label; $chkUpd.ForeColor = $C.Text
    $chkUpd.Location = New-Object System.Drawing.Point(16, 242); $chkUpd.Size = New-Object System.Drawing.Size(304, 26)
    $chkUpd.Add_CheckedChanged({ $script:UpdCfg.On = $this.Checked; Save-Settings })
    $dlg.Controls.Add($chkUpd)
    $btnUpd = New-Object System.Windows.Forms.Button
    $btnUpd.Text = (L "البحث عن تحديث"); $btnUpd.Font = $F.Label; $btnUpd.Size = New-Object System.Drawing.Size(150, 32); $btnUpd.Location = New-Object System.Drawing.Point(16, 282)
    Set-FlatButton $btnUpd $C.Amber $C.Bg $C.Amber
    $btnUpd.Add_Click({ $script:AboutDialog.Close(); Start-UpdateCheck $true })
    $dlg.Controls.Add($btnUpd)
    $btnOk.Text = (L "إغلاق"); $btnOk.Font = $F.Label; $btnOk.Size = New-Object System.Drawing.Size(90, 32); $btnOk.Location = New-Object System.Drawing.Point(230, 282)
    Set-FlatButton $btnOk $C.Text $C.Bg $C.Line
    $btnOk.Add_Click({ $script:AboutDialog.Close() })
    $dlg.Controls.Add($btnOk); $dlg.AcceptButton = $btnOk; $dlg.CancelButton = $btnOk
    $script:AboutDialog = $dlg
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose(); $script:AboutDialog = $null
}
[void]$setMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$smAbout = $setMenu.Items.Add((L "عن البرنامج"))
$smAbout.Add_Click({ if (-not $script:AboutDialog) { Show-AboutDialog } })
# بالإنجليزي أزرار النافذة بتنقلب للجهة الثانية
if (-not $IsRtl) { foreach ($ctl in $form.Controls) { $ctl.Left = $W - $ctl.Left - $ctl.Width } }
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 2000
$timer.Add_Tick({
    if (Test-Path $ShowFlag) { Remove-Item $ShowFlag -ErrorAction SilentlyContinue; Show-Meter }
    $eof = Join-Path $Dir "eco-off.flag"; if (Test-Path $eof) { [void](Disable-Eco); Remove-Item $eof -ErrorAction SilentlyContinue }   # من برنامج الإزالة
    try { Test-Update } catch {}
    if ($script:OutageNote) {
        $Notifier.Show(10000, $script:OutageNote[0], $script:OutageNote[1], "Info")
        $script:Notice = $script:OutageNote[2]; $script:NoticeUntil = (Get-Date).AddHours(1)   # كمان جوّا النافذة، لو ما كان حدا قدام الجهاز
        $script:OutageNote = $null
    }
    elseif ($script:Recovered.Count -and -not $script:RecoveredShown) { $script:RecoveredShown = $true; $Notifier.Show(8000, (L "رجّعت السجل"), (L "ملف من السجل خرب وقت الانقطاع، ورجّعته من النسخة الاحتياطية."), "Info") }
    $tbf = Join-Path $Dir "test-balloon.flag"; if (Test-Path $tbf) { Remove-Item $tbf -ErrorAction SilentlyContinue; $Notifier.Show(6000, (L "تجربة إشعار"), (L "هيك بتطلع إشعارات العدّاد."), "Info") }
    Update-Meter
    $script:Ticks++
    if ($script:Ticks -eq 3 -or $script:Ticks -eq 30) { if (Set-TrayIconPromoted) { $trayIcon.Visible = $false; $trayIcon.Visible = $true } }
})
$form.Add_Shown({
    try { $v = 2; [void][PMNative]::DwmSetWindowAttribute($form.Handle, 33, [ref]$v, 4) } catch {}   # زوايا مدوّرة (ويندوز 11)
    $script:Now.CpuT = Read-CpuTemp
    if ($script:AutoDetectedNow) { $script:Notice = (L "تعرّفت على قطع جهازك لحالي. شوفها من تعديل القطع"); $script:NoticeUntil = (Get-Date).AddSeconds(30) }
    Update-Meter; [void](Save-All); $timer.Start()
    if (Test-Path $ShowFlag) { Remove-Item $ShowFlag -ErrorAction SilentlyContinue }
    elseif ($Tray) { $form.Hide() }
})

[System.Windows.Forms.Application]::Run($form)
$mutex.ReleaseMutex()
