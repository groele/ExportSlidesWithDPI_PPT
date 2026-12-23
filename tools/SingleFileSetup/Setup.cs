using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Setup
{
    private const string Version = "8.2.2";
    private const string AddInName = "ExportSlidesWithDPI";
    private const string LegacyAddInName = "ExportSlidesWithDPIDoing";
    private const string FriendlyName = "ExportSlidesWithDPI — 幻灯片科研导出";
    private const string Description = "真矢量 / 高 DPI 科研图件导出（ResearchFlow Lab）";
    private const string WpsWhitelistName = "ResearchFlow Lab.ExportSlidesWithDPI";
    private const string PayloadPrefix = "payload.";

    [STAThread]
    private static int Main()
    {
        try
        {
            if (Process.GetProcessesByName("POWERPNT").Length > 0 ||
                Process.GetProcessesByName("wpp").Length > 0)
            {
                MessageBox.Show(
                    "请先完全退出 PowerPoint 和 WPS 演示，然后再运行安装程序。",
                    "ExportSlidesWithDPI " + Version,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return 1;
            }

            string installRoot = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ResearchFlow Lab",
                "ExportSlidesWithDPI",
                Version);
            Directory.CreateDirectory(installRoot);
            ExtractPayload(installRoot);

            string vsto = Path.Combine(installRoot, "ExportSlidesWithDPI.vsto");
            if (!File.Exists(vsto))
                throw new FileNotFoundException("安装包中缺少 ExportSlidesWithDPI.vsto。", vsto);

            string manifestUri = "file:///" + vsto.Replace('\\', '/') + "|vstolocal";
            RegisterOffice(manifestUri);
            RegisterWps(manifestUri);

            MessageBox.Show(
                "ExportSlidesWithDPI " + Version + " 已安装到当前用户。\r\n\r\n" +
                "请打开 PowerPoint 或 WPS 演示，在功能区找到「幻灯片导出」。\r\n" +
                "首次加载前，请对照 GitHub 发布页核验安装包和证书指纹。\r\n\r\n" +
                installRoot,
                "安装完成",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "安装失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    private static void ExtractPayload(string installRoot)
    {
        Assembly asm = Assembly.GetExecutingAssembly();
        string[] names = asm.GetManifestResourceNames();
        bool any = false;
        for (int i = 0; i < names.Length; i++)
        {
            string name = names[i];
            if (!name.StartsWith(PayloadPrefix, StringComparison.Ordinal))
                continue;
            any = true;
            string relative = name.Substring(PayloadPrefix.Length).Replace('/', Path.DirectorySeparatorChar);
            string dest = Path.Combine(installRoot, relative);
            string dir = Path.GetDirectoryName(dest);
            if (!string.IsNullOrEmpty(dir))
                Directory.CreateDirectory(dir);
            using (Stream source = asm.GetManifestResourceStream(name))
            using (FileStream target = File.Create(dest))
            {
                source.CopyTo(target);
            }
        }

        if (!any)
            throw new InvalidOperationException("安装包内没有可释放的插件文件。");
    }

    private static void RegisterOffice(string manifestUri)
    {
        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Office\PowerPoint\Addins\" + AddInName))
        {
            WriteAddInValues(key, manifestUri);
        }

        // Disable only the known second registration of the legacy roaming install.
        using (RegistryKey duplicate = Registry.CurrentUser.OpenSubKey(
            @"Software\Microsoft\Office\PowerPoint\Addins\ExportSlidesWithDPI.ExportSlidesWithDPI", true))
        {
            if (duplicate != null)
            {
                string manifest = Convert.ToString(duplicate.GetValue("Manifest")).Replace('\\', '/');
                string expected = "file:///" + Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    AddInName, AddInName, AddInName + ".vsto").Replace('\\', '/') + "|vstolocal";
                if (string.Equals(manifest, expected, StringComparison.OrdinalIgnoreCase))
                    duplicate.SetValue("LoadBehavior", 0, RegistryValueKind.DWord);
            }
        }

        try
        {
            Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Office\PowerPoint\Addins\" + LegacyAddInName, false);
        }
        catch (ArgumentException)
        {
        }
    }

    private static void RegisterWps(string manifestUri)
    {
        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Kingsoft\Office\WPP\Addins\" + AddInName))
        {
            WriteAddInValues(key, manifestUri);
        }

        using (RegistryKey whitelist = Registry.CurrentUser.CreateSubKey(@"Software\Kingsoft\Office\WPP\AddinsWL"))
        {
            whitelist.SetValue(WpsWhitelistName, string.Empty, RegistryValueKind.String);
        }
    }

    private static void WriteAddInValues(RegistryKey key, string manifestUri)
    {
        key.SetValue("FriendlyName", FriendlyName, RegistryValueKind.String);
        key.SetValue("Description", Description, RegistryValueKind.String);
        key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
        key.SetValue("Manifest", manifestUri, RegistryValueKind.String);
    }
}
