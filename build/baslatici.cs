// Yazgaç başlatıcısı.
// Windows'un "Birlikte aç" listesinde ve Ayarlar > Uygulamalar'da "Electron" yerine "Yazgaç"
// görünmesi için küçük bir .exe: kendisine verilen dosya yollarını electron.exe'ye iletir.
// kayit-ekle.bat bunu Windows'ta hazır bulunan C# derleyicisiyle (csc.exe) Yazgac.exe olarak derler.
using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

[assembly: AssemblyTitle("Yazgaç")]
[assembly: AssemblyDescription("Yazgaç - Word ve Excel editörü")]
[assembly: AssemblyProduct("Yazgaç")]
[assembly: AssemblyCompany("Yazgaç")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

static class Baslatici
{
    [STAThread]
    static int Main(string[] args)
    {
        string proje = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
        string electron = Path.Combine(proje, @"node_modules\electron\dist\electron.exe");
        if (!File.Exists(electron))
        {
            MessageBox.Show(
                "Electron bulunamadı:\n" + electron + "\n\nÖnce proje klasöründe baslat.bat dosyasını çalıştırın (npm install yapar).",
                "Yazgaç", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 1;
        }

        var sb = new StringBuilder();
        sb.Append('"').Append(proje).Append('"');
        foreach (string a in args)
        {
            sb.Append(' ').Append('"').Append(a.Replace("\"", "\\\"")).Append('"');
        }

        var psi = new ProcessStartInfo(electron, sb.ToString())
        {
            UseShellExecute = false,
            WorkingDirectory = proje,
        };
        Process.Start(psi);
        return 0;
    }
}
