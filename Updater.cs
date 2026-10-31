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

    static string DataDir => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PriceTagOcr");
    static string LogPath => Path.Combine(DataDir, "update.log");

    static string Ps(string s) => "'" + s.Replace("'", "''") + "'";

    // Скачивает архив, распаковывает и запускает PowerShell-скрипт, который ждёт выхода программы,
    // копирует новые файлы (с повторами) и запускает программу заново. Результат пишется в update.log.
    // После вызова приложение нужно закрыть (Environment.Exit).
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
        if (!File.Exists(Path.Combine(newDir, "PriceTagOcr.exe")))
            throw new Exception("В архиве обновления нет PriceTagOcr.exe.");

        string appDir = AppContext.BaseDirectory.TrimEnd('\\', '/');
        string exe = Environment.ProcessPath!;
        Directory.CreateDirectory(DataDir);
        try { File.Delete(LogPath); } catch { }

        string script = Path.Combine(work, "update.ps1");
        string ps =
$@"$ErrorActionPreference = 'Stop'
$log = {Ps(LogPath)}
$ok = $false
try {{
    Wait-Process -Id {Environment.ProcessId} -Timeout 60 -ErrorAction SilentlyContinue
    for ($i = 0; $i -lt 30 -and -not $ok; $i++) {{
        try {{
            Copy-Item -Path (Join-Path {Ps(newDir)} '*') -Destination {Ps(appDir)} -Recurse -Force
            $ok = $true
        }} catch {{
            $err = $_.Exception.Message
            Start-Sleep -Seconds 1
        }}
    }}
    if ($ok) {{ 'OK {rel.Version.ToString(3)}' | Out-File -FilePath $log -Encoding utf8 }}
    else {{ ('ERROR ' + $err) | Out-File -FilePath $log -Encoding utf8 }}
}} catch {{
    ('ERROR ' + $_.Exception.Message) | Out-File -FilePath $log -Encoding utf8
}}
Start-Process -FilePath {Ps(exe)}
";
        File.WriteAllText(script, ps, new UTF8Encoding(true)); // BOM: PowerShell 5 корректно читает кириллицу в путях

        Process.Start(new ProcessStartInfo
        {
            FileName = "powershell.exe",
            Arguments = $"-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"{script}\"",
            UseShellExecute = false,
            CreateNoWindow = true
        });
    }

    // Результат прошлого обновления (null — обновления не было). Лог удаляется после чтения.
    public static string? TakeLastResult()
    {
        try
        {
            if (!File.Exists(LogPath)) return null;
            var s = File.ReadAllText(LogPath).Trim();
            File.Delete(LogPath);
            return s;
        }
        catch { return null; }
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
        if (on) k.SetValue(ValueName, $"\"{Environment.ProcessPath}\" --tray"); // при входе в Windows — сразу в трей
        else k.DeleteValue(ValueName, false);
    }
}
