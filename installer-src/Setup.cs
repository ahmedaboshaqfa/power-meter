using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;
using System.Windows.Forms;

[assembly: AssemblyTitle("تثبيت عداد الكهرباء")]
[assembly: AssemblyProduct("عداد الكهرباء")]
[assembly: AssemblyCompany("م. أحمد أبو شقفة")]
[assembly: AssemblyCopyright("© 2026 م. أحمد أبو شقفة، 0597192134. مفتوح المصدر برخصة MIT")]
[assembly: AssemblyVersion("1.2.0.0")]

static class Setup {
    static readonly Color Bg = ColorTranslator.FromHtml("#1B2529"), Text = ColorTranslator.FromHtml("#E9EDE6"),
        Muted = ColorTranslator.FromHtml("#8C9EA3"), Amber = ColorTranslator.FromHtml("#E8B04A"), Line = ColorTranslator.FromHtml("#2E3D43");
    static string Dir;      // السجلات والإعدادات (مجلد بالمستندات، المستخدم بيقدر يفتحه)
    static string AppDir;   // ملفات البرنامج (Program Files، بس الأدمن بيقدر يعدّل فيها)
    const string UninstallKey = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PowerMeterArabic";
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool MoveFileEx(string existing, string replacement, int flags);
    const int MOVEFILE_DELAY_UNTIL_REBOOT = 4;
    static string TaskName = "PowerMeter";
    static bool Test;
    static string Device = "";   // PC / Laptop
    static bool KeepData = true;   // بالتحديث: نخلي سجلات الاستهلاك والتقارير القديمة

    static bool En, DirFixed, Toggle;
    static string T(string ar, string en) { return En ? en : ar; }
    // مجلد البرنامج: الموجود أصلاً، وإلا حسب اللغة
    static string RegValue(string name) {
        try {
            using (RegistryKey hk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            using (RegistryKey k = hk.OpenSubKey(UninstallKey))
                return k == null ? null : k.GetValue(name) as string;
        } catch { return null; }
    }
    static bool HasData(string d) { return File.Exists(Path.Combine(d, "settings.json")) || File.Exists(Path.Combine(d, "PowerMeter.ps1")); }
    static void PickDir() {
        if (DirFixed) return;
        string reg = RegValue("DataLocation");
        if (!string.IsNullOrEmpty(reg) && Directory.Exists(reg)) { Dir = reg; return; }
        string docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        string a = Path.Combine(docs, "عداد الكهرباء"), e = Path.Combine(docs, "Power Meter");
        if (HasData(a)) Dir = a;
        else if (HasData(e)) Dir = e;
        else Dir = En ? e : a;
    }
    static bool IsUpdate() {
        return File.Exists(Path.Combine(AppDir, "PowerMeter.ps1")) || File.Exists(Path.Combine(Dir, "PowerMeter.ps1"));
    }
    static bool SavedEnglish() {
        try { return System.Text.RegularExpressions.Regex.IsMatch(File.ReadAllText(Path.Combine(Dir, "settings.json")), "\"Lang\"\\s*:\\s*\"en\""); } catch { return false; }
    }

    // التخمين الأولي: إعداد قديم إذا موجود، وإلا إذا في بطارية فهو لابتوب
    static string GuessDevice() {
        try {
            string s = Path.Combine(Dir, "settings.json");
            if (File.Exists(s)) {
                string j = File.ReadAllText(s);
                if (j.Contains("\"DeviceType\":  \"Laptop\"") || j.Contains("\"DeviceType\":\"Laptop\"") || j.Contains("\"DeviceType\": \"Laptop\"")) return "Laptop";
                if (j.Contains("\"DeviceType\":  \"PC\"") || j.Contains("\"DeviceType\":\"PC\"") || j.Contains("\"DeviceType\": \"PC\"")) return "PC";
            }
        } catch { }
        try { if (SystemInformation.PowerStatus.BatteryChargeStatus != BatteryChargeStatus.NoSystemBattery) return "Laptop"; } catch { }
        return "PC";
    }
    [STAThread]
    static int Main(string[] args) {
        Application.EnableVisualStyles();
        bool langSet = false, uninstall = false, quiet = false, fromTemp = false;
        foreach (string a in args) {
            if (a == "/uninstall") uninstall = true;
            else if (a == "/fromtemp") fromTemp = true;
            else if (a.StartsWith("/appdir:")) AppDir = a.Substring(8);
            else if (a == "/quiet") quiet = true;
            else if (a.StartsWith("/dir:")) { Dir = a.Substring(5); DirFixed = true; }
            else if (a.StartsWith("/task:")) { TaskName = a.Substring(6); Test = true; }
            else if (a.StartsWith("/device:")) Device = a.Substring(8);
            else if (a.StartsWith("/lang:")) { En = a.Substring(6) == "en"; langSet = true; }
            else if (a == "/deletedata") KeepData = false;
        }
        PickDir();
        if (string.IsNullOrEmpty(AppDir)) AppDir = Test ? Path.Combine(Dir, "app") : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Power Meter");
        if (!langSet) En = SavedEnglish();
        // الإزالة ما بتقدر تمسح مجلد البرنامج وهي شغّالة منه: بتنسخ حالها لمجلد مؤقت وبتكمّل من هناك
        if (uninstall && !fromTemp) {
            string tmp = Path.Combine(Path.GetTempPath(), "PowerMeter-Uninstall-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".exe");
            File.Copy(Application.ExecutablePath, tmp, true);
            string fwd = "/fromtemp \"/dir:" + Dir + "\" \"/appdir:" + AppDir + "\"";
            foreach (string a in args) if (!a.StartsWith("/dir:") && !a.StartsWith("/appdir:")) fwd += " \"" + a + "\"";
            ProcessStartInfo rp = new ProcessStartInfo(tmp, fwd); rp.UseShellExecute = false;
            using (Process child = Process.Start(rp)) {
                if (!quiet) return 0;
                child.WaitForExit(); return child.ExitCode;
            }
        }
        if (quiet) { string err = uninstall ? DoUninstall(!KeepData) : DoInstall(); if (uninstall) ScheduleSelfDelete(); Console.WriteLine(err ?? "OK"); return err == null ? 0 : 1; }
        if (uninstall) {
            int urc = RunUninstallUi();
            ScheduleSelfDelete();
            return urc;
        }
        int rc;
        do { Toggle = false; rc = RunInstallUi(); if (Toggle) { En = !En; PickDir(); } } while (Toggle);
        return rc;
    }

    static Form NewForm(string title, int h) {
        Form f = new Form();
        f.Text = title; f.RightToLeft = En ? RightToLeft.No : RightToLeft.Yes; f.RightToLeftLayout = !En;
        f.FormBorderStyle = FormBorderStyle.FixedDialog; f.MaximizeBox = false; f.MinimizeBox = false;
        f.StartPosition = FormStartPosition.CenterScreen; f.BackColor = Bg; f.ForeColor = Text;
        f.ClientSize = new Size(420, h); f.Font = new Font("Segoe UI", 10f);
        try { f.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        return f;
    }
    static Label NewLabel(Form f, string t, int y, int h, Font font, Color c) {
        Label l = new Label(); l.Text = t; l.Location = new Point(24, y); l.Size = new Size(372, h); l.ForeColor = c; l.Font = font;
        f.Controls.Add(l); return l;
    }
    static Button NewButton(Form f, string t, int x, int y, int w, bool primary) {
        Button b = new Button(); b.Text = t; b.Location = new Point(x, y); b.Size = new Size(w, 38);
        b.FlatStyle = FlatStyle.Flat; b.FlatAppearance.BorderColor = primary ? Amber : Line;
        b.BackColor = primary ? Amber : Bg; b.ForeColor = primary ? Bg : Text;
        b.Font = new Font("Segoe UI", 10f, primary ? FontStyle.Bold : FontStyle.Regular); b.Cursor = Cursors.Hand;
        f.Controls.Add(b); return b;
    }

    static int RunInstallUi() {
        bool update = IsUpdate();
        int dy = update ? 34 : 0;   // بالتحديث في خانة زيادة
        Form f = NewForm(T("عداد الكهرباء", "Power Meter"), 354 + dy);
        NewLabel(f, T("© 2026 م. أحمد أبو شقفة · رخصة MIT · 0597192134", "© 2026 Eng. Ahmed Abo Shaqfa · MIT license · 0597192134"), 324 + dy, 20, new Font("Segoe UI", 8.5f), Muted);
        Button lang = NewButton(f, En ? "العربية" : "English", 316, 22, 80, false);
        lang.Height = 30; lang.Font = new Font("Segoe UI", 9f);
        lang.Click += delegate { Toggle = true; f.Close(); };
        NewLabel(f, update ? T("تحديث عداد الكهرباء", "Update Power Meter") : T("تثبيت عداد الكهرباء", "Install Power Meter"), 22, 36, new Font("Segoe UI", 15f, FontStyle.Bold), Text);
        NewLabel(f, T("برنامج بسيط بيحسب سحب الكهربا وتكلفتها من أول ما يشتغل الجهاز.\n" +
            "البرنامج بيتثبت بـ Program Files، والسجلات والتقارير بمجلد \"" + Path.GetFileName(Dir) + "\" بالمستندات. بيشتغل لحاله مع الويندوز وأيقونته جنب الساعة.\n" +
            "وبيثبّت درايفر PawnIO المفتوح المصدر عشان يقرأ حرارة المعالج.",
            "Tracks your PC's power draw and what it costs.\n" +
            "The app goes in Program Files, and its logs and reports in the \"" + Path.GetFileName(Dir) + "\" folder in Documents. It starts with Windows. Its icon sits next to the clock.\n" +
            "It also installs the open-source PawnIO driver to read the CPU temperature.") +
            (update ? T("\nالنسخة القديمة بتنشال وبتنحط الجديدة مكانها، وإعداداتك بتضل.", "\nThe old version is removed and replaced. Your settings are kept.") : ""), 66, 96, f.Font, Muted);
        NewLabel(f, T("شو نوع الجهاز؟", "What kind of device is this?"), 166, 24, new Font("Segoe UI", 10f, FontStyle.Bold), Text);
        string guess = GuessDevice();
        RadioButton rPc = new RadioButton(); rPc.Text = T("كمبيوتر مكتبي", "Desktop PC"); rPc.Location = new Point(En ? 24 : 216, 194); rPc.Size = new Size(180, 28); rPc.ForeColor = Text; f.Controls.Add(rPc);
        RadioButton rLap = new RadioButton(); rLap.Text = T("لابتوب", "Laptop"); rLap.Location = new Point(En ? 216 : 24, 194); rLap.Size = new Size(180, 28); rLap.ForeColor = Text; f.Controls.Add(rLap);
        if (guess == "Laptop") rLap.Checked = true; else rPc.Checked = true;
        NewLabel(f, T("اللابتوب إله خيارات زيادة: حساب الشحن، صحة البطارية، وتنبيه الشحن.", "Laptops get extras: charging cost, battery health and a charge alert."), 224, 22, new Font("Segoe UI", 8.5f), Muted);
        CheckBox keep = new CheckBox(); keep.Text = T("خلّي سجلات الاستهلاك والتقارير القديمة", "Keep the old usage logs and reports"); keep.Checked = true;
        keep.Location = new Point(24, 250); keep.Size = new Size(372, 28); keep.ForeColor = Text; keep.Visible = update; f.Controls.Add(keep);
        Label status = NewLabel(f, "", 248 + dy, 24, new Font("Segoe UI", 9.5f), Amber);
        Button ok = NewButton(f, update ? T("تحديث", "Update") : T("تثبيت", "Install"), 24, 276 + dy, 180, true);
        Button cancel = NewButton(f, T("إلغاء", "Cancel"), 216, 276 + dy, 180, false);
        cancel.Click += delegate { f.Close(); };
        bool done = false;
        ok.Click += delegate {
            if (done) { f.Close(); return; }
            if (update && !keep.Checked) {
                MessageBoxOptions mo = En ? 0 : (MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
                if (MessageBox.Show(f, T("رح تنحذف كل سجلات الاستهلاك والتقارير القديمة، وما بترجع. متأكد؟", "All old usage logs and reports will be deleted for good. Are you sure?"),
                    T("حذف التقارير", "Delete reports"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2, mo) != DialogResult.Yes) return;
            }
            KeepData = !update || keep.Checked; keep.Enabled = false;
            ok.Enabled = false; cancel.Enabled = false; lang.Enabled = false; f.UseWaitCursor = true;
            Device = rLap.Checked ? "Laptop" : "PC"; rPc.Enabled = false; rLap.Enabled = false;
            status.Text = T("عم يتثبت... ممكن ياخد دقيقة", "Installing... this can take a minute");
            Thread th = new Thread(delegate() {
                string err = DoInstall();
                f.BeginInvoke((MethodInvoker)delegate {
                    f.UseWaitCursor = false;
                    if (err == null) {
                        status.Text = T("خلص! العدّاد شغّال، وأيقونته جنب الساعة.", "Done! The meter is running next to the clock.");
                        ok.Text = T("تمام", "OK"); ok.Enabled = true; done = true; cancel.Visible = false;
                    } else {
                        status.ForeColor = ColorTranslator.FromHtml("#E5553F");
                        status.Text = T("ما زبط التثبيت: ", "Installation failed: ") + err;
                        cancel.Enabled = true; cancel.Text = T("إغلاق", "Close");
                    }
                });
            });
            th.IsBackground = true; th.Start();
        };
        Application.Run(f);
        return 0;
    }

    static int RunUninstallUi() {
        Form f = NewForm(T("إزالة عداد الكهرباء", "Remove Power Meter"), 236);
        NewLabel(f, T("إزالة عداد الكهرباء", "Remove Power Meter"), 22, 36, new Font("Segoe UI", 15f, FontStyle.Bold), Text);
        NewLabel(f, T("رح يوقف العدّاد ويشيل البرنامج من الجهاز.", "This stops the meter and removes it from this PC."), 66, 26, f.Font, Muted);
        CheckBox keep = new CheckBox(); keep.Text = T("خلّي سجلات الاستهلاك والإعدادات", "Keep the usage logs and settings"); keep.Checked = true;
        keep.Location = new Point(24, 100); keep.Size = new Size(372, 28); keep.ForeColor = Text; f.Controls.Add(keep);
        Label status = NewLabel(f, "", 134, 24, new Font("Segoe UI", 9.5f), Amber);
        Button ok = NewButton(f, T("إزالة", "Remove"), 24, 176, 180, true);
        Button cancel = NewButton(f, T("إلغاء", "Cancel"), 216, 176, 180, false);
        cancel.Click += delegate { f.Close(); };
        bool done = false;
        ok.Click += delegate {
            if (done) { f.Close(); return; }
            ok.Enabled = false; cancel.Enabled = false;
            string err = DoUninstall(!keep.Checked);
            if (err == null) { status.Text = T("انشال البرنامج.", "Power Meter was removed."); ok.Text = T("تمام", "OK"); ok.Enabled = true; done = true; cancel.Visible = false; }
            else { status.Text = T("صار خطأ: ", "Error: ") + err; cancel.Enabled = true; }
        };
        Application.Run(f);
        return 0;
    }
    // إذا انعملت إزالة وبعدها تثبيت قبل إعادة التشغيل: بنلغي الحذف المجدول لمجلد البرنامج عشان ما ينحذف من النسخة الجديدة
    static void CancelPendingDeletes() {
        try {
            using (RegistryKey hk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            using (RegistryKey k = hk.OpenSubKey(@"SYSTEM\CurrentControlSet\Control\Session Manager", true)) {
                string[] ops = k == null ? null : k.GetValue("PendingFileRenameOperations") as string[];
                if (ops == null) return;
                string full = Path.GetFullPath(AppDir).TrimEnd('\\');
                System.Collections.Generic.List<string> keep = new System.Collections.Generic.List<string>();
                bool changed = false;
                for (int i = 0; i + 1 < ops.Length; i += 2) {   // أزواج: الملف، ووين ينتقل (فاضي = حذف)
                    string src = ops[i].TrimStart('*', '1');
                    if (src.StartsWith(@"\??\")) src = src.Substring(4);
                    bool ours = ops[i + 1].Length == 0 && (src.Equals(full, StringComparison.OrdinalIgnoreCase) || src.StartsWith(full + "\\", StringComparison.OrdinalIgnoreCase));
                    if (ours) { changed = true; continue; }
                    keep.Add(ops[i]); keep.Add(ops[i + 1]);
                }
                if (ops.Length % 2 == 1) keep.Add(ops[ops.Length - 1]);   // ما بنضيّع أي إشي ما بنفهمه
                if (!changed) return;
                if (keep.Count == 0) k.DeleteValue("PendingFileRenameOperations", false);
                else k.SetValue("PendingFileRenameOperations", keep.ToArray(), RegistryValueKind.MultiString);
            }
        } catch { }
    }
    // Uninstall.exe الأصلي ممكن يكون لسا شغّال (بالوضع الصامت بيستنى النسخة المؤقتة): بنحاول كم ثانية، وإلا بينحذف هو والمجلد مع أول إعادة تشغيل
    static void CleanupAppDir() {
        if (string.IsNullOrEmpty(AppDir) || !Directory.Exists(AppDir) || File.Exists(Path.Combine(AppDir, "PowerMeter.ps1"))) return;
        string un = Path.Combine(AppDir, "Uninstall.exe");
        for (int i = 0; i < 10 && File.Exists(un); i++) { try { File.Delete(un); } catch { Thread.Sleep(500); } }
        if (File.Exists(un)) { try { MoveFileEx(un, null, MOVEFILE_DELAY_UNTIL_REBOOT); } catch { } }
        try { Directory.Delete(AppDir, false); } catch { try { MoveFileEx(AppDir, null, MOVEFILE_DELAY_UNTIL_REBOOT); } catch { } }
    }
    // النسخة المؤقتة من برنامج الإزالة بتنحذف مع أول إعادة تشغيل (نفس طريقة برامج التثبيت المعروفة)
    static void ScheduleSelfDelete() {
        CleanupAppDir();
        string self = Application.ExecutablePath;
        if (!self.StartsWith(Path.GetTempPath(), StringComparison.OrdinalIgnoreCase)) return;
        try { MoveFileEx(self, null, MOVEFILE_DELAY_UNTIL_REBOOT); } catch { }
    }

    static int RunHidden(string exe, string args) {
        ProcessStartInfo psi = new ProcessStartInfo(exe, args);
        psi.CreateNoWindow = true; psi.UseShellExecute = false; psi.WindowStyle = ProcessWindowStyle.Hidden;
        using (Process p = Process.Start(psi)) { p.WaitForExit(180000); return p.HasExited ? p.ExitCode : -1; }
    }
    static string PsExe { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe"); } }

    static void StopMeter() {
        RunHidden("schtasks.exe", "/end /tn \"" + TaskName + "\"");
        RunHidden(PsExe, "-NoProfile -Command \"Get-CimInstance Win32_Process -Filter \\\"Name='powershell.exe'\\\" | Where-Object { $_.CommandLine -match 'PowerMeter\\.ps1' -and $_.CommandLine -match [regex]::Escape('" + Dir.Replace("'", "''") + "') } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }\"");
        Thread.Sleep(1500);
    }

    // ملفات البرنامج القديمة (مش بيانات المستخدم): بتنشال قبل ما تنحط الجديدة
    static readonly string[] OldFiles = { "PowerMeter.ps1", "open.ps1", "install.ps1", "uninstall.ps1", "PowerMeter.exe", "Uninstall.exe", "app-icon.png", "LICENSE", "THIRD-PARTY.txt", "show.flag", "install-log.txt", "فتح عداد الكهرباء.vbs" };
    static readonly string[] OldDirs = { "LHM", "PawnIO", "PresentMon" };
    static void RemoveOld() {
        // مجلد البرنامج بـ Program Files بينشال كله وبتنحط النسخة الجديدة
        try { if (Directory.Exists(AppDir)) Directory.Delete(AppDir, true); } catch { }
        // النسخ 1.2 وقبل كانت تحط ملفات البرنامج مع البيانات بالمستندات
        foreach (string n in OldFiles) { try { File.Delete(Path.Combine(Dir, n)); } catch { } }
        foreach (string n in OldDirs) { try { string d = Path.Combine(Dir, n); if (Directory.Exists(d)) Directory.Delete(d, true); } catch { } }
        if (!KeepData) {
            foreach (string pat in new string[] { "*.csv", "*.html", "*.pdf", "game-session.json", "*.bak", "*.broken", "*.tmp" })
                foreach (string fl in Directory.GetFiles(Dir, pat)) { try { File.Delete(fl); } catch { } }
        }
    }
    static string DoInstall() {
        try {
            Directory.CreateDirectory(Dir);
            StopMeter();
            foreach (Process pm in Process.GetProcessesByName("PresentMon")) { try { pm.Kill(); pm.WaitForExit(3000); } catch { } }
            RemoveOld();
            Directory.CreateDirectory(AppDir);
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("payload.zip"))
            using (ZipArchive zip = new ZipArchive(s, ZipArchiveMode.Read)) {
                foreach (ZipArchiveEntry e in zip.Entries) {
                    string target = Path.GetFullPath(Path.Combine(AppDir, e.FullName));
                    if (!target.StartsWith(Path.GetFullPath(AppDir) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) continue;
                    if (e.FullName.EndsWith("/")) { Directory.CreateDirectory(target); continue; }
                    Directory.CreateDirectory(Path.GetDirectoryName(target));
                    e.ExtractToFile(target, true);
                }
            }
            File.Copy(Application.ExecutablePath, Path.Combine(AppDir, "Uninstall.exe"), true);
            CancelPendingDeletes();
            string args = "-NoProfile -ExecutionPolicy Bypass -File \"" + Path.Combine(AppDir, "install.ps1") + "\" -Dir \"" + Dir + "\" -AppDir \"" + AppDir + "\"";
            if (Device == "PC" || Device == "Laptop") args += " -Device " + Device;
            args += " -Lang " + (En ? "en" : "ar");
            if (Test) args += " -TaskName \"" + TaskName + "\" -Test";
            int code = RunHidden(PsExe, args);
            if (code != 0) return T("رمز الخطأ " + code + " (التفاصيل بملف install-log.txt)", "error code " + code + " (see install-log.txt)");
            return null;
        } catch (Exception ex) { return ex.Message; }
    }

    static string DoUninstall(bool deleteData) {
        try {
            string ps = Path.Combine(AppDir, "uninstall.ps1");
            if (!File.Exists(ps)) ps = Path.Combine(Dir, "uninstall.ps1");   // نسخة قديمة
            if (!File.Exists(ps)) return T("ما لقيت ملف الإزالة", "The uninstall file is missing");
            string tmp = Path.Combine(Path.GetTempPath(), "pm_uninstall.ps1");
            File.Copy(ps, tmp, true);
            File.Delete(ps);
            RunHidden(PsExe, "-NoProfile -ExecutionPolicy Bypass -File \"" + tmp + "\" -Dir \"" + Dir + "\" -AppDir \"" + AppDir + "\" -TaskName \"" + TaskName + "\"" + (deleteData ? " -DeleteData" : ""));
            try { File.Delete(tmp); } catch { }
            return null;
        } catch (Exception ex) { return ex.Message; }
    }
}