using System.Reflection;

// ePDM v1.0.1: оновлення сервера — лише через SSH (docker compose pull && docker compose up -d,
// або deploy-epdm.ps1 на тестовому сервері). Сторінку «Оновлення», запит до GitHub Releases і
// Watchtower прибрано; лишилася тільки версія сервера:
//
//  * GET /api/system/version -> { version }  -- будь-який увійшлий користувач; зручно, щоб після
//    оновлення через SSH перевірити, яка версія запущена:
//        curl -s http://<сервер>:<порт>/api/system/version   (з cookie сесії)
static class SystemEndpoints
{
    public static void MapSystemEndpoints(this WebApplication app)
    {
        app.MapGet("/api/system/version", () => Results.Ok(new { version = AppVersion.Current }));
    }
}

// Версія програми: змінна середовища EPDM_VERSION (образ Docker отримує її під час збирання в
// CI з тегу релізу), інакше InformationalVersion збірки (dotnet publish -p:Version=…), інакше "dev".
static class AppVersion
{
    public static string Current { get; } = Compute();

    private static string Compute()
    {
        var env = Environment.GetEnvironmentVariable("EPDM_VERSION");
        if (!string.IsNullOrWhiteSpace(env) && env.Trim() != "dev")
            return Normalize(env);
        var info = typeof(AppVersion).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
        if (!string.IsNullOrWhiteSpace(info) && info != "1.0.0")
            return Normalize(info);
        return "dev";
    }

    // "v1.2.3" -> "1.2.3"; відкидає "+<коміт>", який SDK дописує до InformationalVersion.
    public static string Normalize(string version)
    {
        var v = version.Trim();
        if (v.StartsWith('v') || v.StartsWith('V'))
            v = v[1..];
        var plus = v.IndexOf('+');
        return plus >= 0 ? v[..plus] : v;
    }

    // Чи candidate новіша за current. "dev" (збірка з джерел) -- нічого не пропонуємо.
    public static bool IsNewer(string candidate, string current)
    {
        if (!TryParse(candidate, out var c, out var cPre) || !TryParse(current, out var cur, out var curPre))
            return false;
        var cmp = c.CompareTo(cur);
        if (cmp != 0)
            return cmp > 0;
        // Та сама x.y.z: реліз новіший за попередню збірку (1.2.0-rc1 < 1.2.0).
        return curPre && !cPre;
    }

    private static bool TryParse(string s, out Version version, out bool prerelease)
    {
        var v = Normalize(s);
        var dash = v.IndexOf('-');
        prerelease = dash >= 0;
        if (dash >= 0)
            v = v[..dash];
        if (v.Count(ch => ch == '.') == 1)
            v += ".0";
        return Version.TryParse(v, out version!);
    }
}
