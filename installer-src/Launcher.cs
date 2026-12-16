using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
[assembly: AssemblyTitle("عداد الكهرباء")]
[assembly: AssemblyProduct("عداد الكهرباء")]
[assembly: AssemblyCompany("م. أحمد أبو شقفة")]
[assembly: AssemblyCopyright("© 2026 م. أحمد أبو شقفة، 0597192134. جميع الحقوق محفوظة")]
[assembly: AssemblyVersion("1.0.0.0")]
// بيفتح نافذة العدّاد، وإذا مش شغّال بيشغّله
static class Launcher {
    static void Main() {
        string dir = Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath);
        try { File.WriteAllText(Path.Combine(dir, "show.flag"), ""); } catch { }
        ProcessStartInfo psi = new ProcessStartInfo("schtasks.exe", "/run /tn PowerMeter");
        psi.CreateNoWindow = true; psi.UseShellExecute = false; psi.WindowStyle = ProcessWindowStyle.Hidden;
        try { Process.Start(psi); } catch { }
    }
}