using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Text.Json;
using Microsoft.Win32;

// Обновление из GitHub Releases и автозапуск вместе с Windows.
static class Updater
{
    public const string Repo = "q3ry777/Price";
    const string AssetName = "PriceTagOcr-win-x64.zip";

    static Version Norm(Version v) => new(v.Major, v.Minor, Math.Max(v.Build, 0), Math.Max(v.Revision, 0));

    public static Version Current =>
        Norm(Assembly.GetExecutingAssembly().GetName().Version ?? new Version(0, 0, 0, 0));

    // Самообновление и автозапуск имеют смысл только для собранного PriceTagOcr.exe (не для dotnet run).
    public static bool CanSelfUpdate =>
        string.Equals(Path.GetFileName(Environment.ProcessPath), "PriceTagOcr.exe", StringComparison.OrdinalIgnoreCase);

    public record Release(Version Version, string AssetApiUrl);

    static HttpClient Client(string token)
    {
        var http = new HttpClient { Timeout = TimeSpan.FromSeconds(30) };
        http.DefaultRequestHeaders.UserAgent.ParseAdd("PriceTagOcr");
        http.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
        if (!string.IsNullOrWhiteSpace(token))
            http.DefaultRequestHeaders.Authorization = new("Bearer", token.Trim());
        return http;
    }

    public static async Task<Release?> CheckAsync(string token)
    {
        using var http = Client(token);
        var json = await http.GetStringAsync($"https://api.github.com/repos/{Repo}/releases/latest");
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        var tag = root.GetProperty("tag_name").GetString() ?? "";
        if (!Version.TryParse(tag.TrimStart('v', 'V'), out var v)) return null;
        v = Norm(v);
        if (v <= Current) return null;
        foreach (var a in root.GetProperty("assets").EnumerateArray())
            if (a.GetProperty("name").GetString() == AssetName)
                return new Release(v, a.GetProperty("url").GetString()!);
        return null;
    }

    // Скачивает архив, распаковывает и запускает скрипт, который после выхода программы
    // подменяет файлы и запускает её заново. После вызова нужно закрыть приложение.
    public static async Task ApplyAsync(Release rel, string token)
    {
        string work = Path.Combine(Path.GetTempPath(), "PriceTagOcr_update");
        if (Directory.Exists(work)) Directory.Delete(work, true);
        Directory.CreateDirectory(work);
        string zip = Path.Combine(work, "update.zip");

        using (var http = Client(token))
        {
            http.Timeout = TimeSpan.FromMinutes(5);
            using var req = new HttpRequestMessage(HttpMethod.Get, rel.AssetApiUrl);
            req.Headers.Accept.Clear();
            req.Headers.Accept.ParseAdd("application/octet-stream");
            using var resp = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead);
            resp.EnsureSuccessStatusCode();
            await using var fs = File.Create(zip);
            await resp.Content.CopyToAsync(fs);
        }

        string newDir = Path.Combine(work, "new");
        ZipFile.ExtractToDirectory(zip, newDir);
        string appDir = AppContext.BaseDirectory.TrimEnd('\\');
        string exe = Environment.ProcessPath!;
        string cmd = Path.Combine(work, "update.cmd");
        File.WriteAllText(cmd,
            "@echo off\r\nchcp 65001 >nul\r\ntimeout /t 3 /nobreak >nul\r\n" +
            $"xcopy \"{newDir}\\*\" \"{appDir}\\\" /E /Y /I /Q >nul\r\n" +
            $"start \"\" \"{exe}\"\r\n",
            new UTF8Encoding(false));
        Process.Start(new ProcessStartInfo(cmd) { UseShellExecute = true, WindowStyle = ProcessWindowStyle.Hidden });
    }
}

static class Autostart
{
    const string KeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
    const string ValueName = "PriceTagOcr";

    public static bool IsOn()
    {
        using var k = Registry.CurrentUser.OpenSubKey(KeyPath);
        return k?.GetValue(ValueName) is string;
    }

    public static void Set(bool on)
    {
        using var k = Registry.CurrentUser.OpenSubKey(KeyPath, true)
                      ?? Registry.CurrentUser.CreateSubKey(KeyPath);
        if (on) k.SetValue(ValueName, $"\"{Environment.ProcessPath}\"");
        else k.DeleteValue(ValueName, false);
    }
}
