using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using Microsoft.Win32;
[assembly: AssemblyTitle("عداد الكهرباء")]
[assembly: AssemblyProduct("عداد الكهرباء")]
[assembly: AssemblyCompany("م. أحمد أبو شقفة")]
[assembly: AssemblyCopyright("© 2026 م. أحمد أبو شقفة، 0597192134. مفتوح المصدر برخصة MIT")]
[assembly: AssemblyVersion("1.2.0.0")]
// بيفتح نافذة العدّاد، وإذا مش شغّال بيشغّله
static class Launcher {
    static void Main() {
        // مجلد البيانات (بالمستندات) مسجّل بالريجستري من ملف التثبيت، والبرنامج نفسه بـ Program Files
        string dir = null;
        try {
            using (RegistryKey hk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            using (RegistryKey k = hk.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PowerMeterArabic"))
                if (k != null) dir = k.GetValue("DataLocation") as string;
        } catch { }
        if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) dir = Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath);
        try { File.WriteAllText(Path.Combine(dir, "show.flag"), ""); } catch { }
        ProcessStartInfo psi = new ProcessStartInfo("schtasks.exe", "/run /tn PowerMeter");
        psi.CreateNoWindow = true; psi.UseShellExecute = false; psi.WindowStyle = ProcessWindowStyle.Hidden;
        try { Process.Start(psi); } catch { }
    }
}