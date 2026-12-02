using System.Net.Http.Headers;
using System.Reflection;
using System.Text.Json;

// ePDM: оновлення з веб-інтерфейсу (Налаштування -> Оновлення).
//
//  * GET  /api/system/version  -> { version }          -- будь-який увійшлий користувач; веб
//    опитує його після запуску оновлення, щоб побачити, що сервер повернувся з новою версією.
//  * GET  /api/system/update   -> стан (адмін): поточна і остання версія з GitHub Releases
//    (репозиторій Update:Repository, за замовчуванням yuriyb80/ePDM), опис релізу, посилання
//    на zip надбудови SolidWorks, чи налаштовано автоматичне оновлення.
//  * POST /api/system/update   -> (адмін) резервна копія (база + файли) у BackupRoot, потім
//    запит до Watchtower (Update:WatchtowerUrl + Update:WatchtowerToken). Watchtower завантажує
//    новий образ ghcr.io/…/epdm-api:latest і перезапускає контейнер api; міграції бази
//    застосовуються при старті (MigrationRunner), як і при будь-якому оновленні.
//
// Без Watchtower (Windows-служба, Linux-пакет, Docker без сайдкара) сторінка лише показує, що
// вийшла нова версія, і дає посилання на реліз.
static class UpdateEndpoints
{
    private static readonly HttpClient GitHub = CreateGitHubClient();
    private static readonly HttpClient Watchtower = new() { Timeout = TimeSpan.FromMinutes(30) };

    private static readonly SemaphoreSlim CacheLock = new(1, 1);
    private static (DateTime At, ReleaseInfo? Release, string? Error)? _cache;
    private static readonly TimeSpan CacheFor = TimeSpan.FromMinutes(15);

    // Стан запущеного оновлення -- у пам'яті процесу, що оновлюється: після перезапуску
    // контейнера його вже немає, і саме за новою версією веб розуміє, що все вдалося.
    private static string? _applyState;
    private static string? _applyError;

    public static void MapUpdateEndpoints(this WebApplication app, string connectionString, StorageSettings storage, string backupRoot)
    {
        var config = app.Configuration;
        string Repository() => (config["Update:Repository"] ?? "yuriyb80/ePDM").Trim().Trim('/');
        string? WatchtowerUrl() => string.IsNullOrWhiteSpace(config["Update:WatchtowerUrl"]) ? null : config["Update:WatchtowerUrl"]!.TrimEnd('/');
        string? WatchtowerToken() => string.IsNullOrWhiteSpace(config["Update:WatchtowerToken"]) ? null : config["Update:WatchtowerToken"];
        string? ImageName() => string.IsNullOrWhiteSpace(config["Update:Image"]) ? null : config["Update:Image"];

        app.MapGet("/api/system/version", () => Results.Ok(new { version = AppVersion.Current }));

        app.MapGet("/api/system/update", async (HttpContext ctx, bool? refresh) =>
        {
            if (!AuthEndpoints.IsAdmin(ctx))
                return Results.Json(new { error = "Only an administrator can manage updates." }, statusCode: 403);

            var (release, error) = await LatestReleaseAsync(Repository(), refresh == true);
            var latest = release?.Version;
            return Results.Ok(new
            {
                current = AppVersion.Current,
                repository = Repository(),
                latest,
                updateAvailable = latest is not null && AppVersion.IsNewer(latest, AppVersion.Current),
                releaseName = release?.Name,
                releaseNotes = release?.Notes,
                releaseUrl = release?.HtmlUrl,
                publishedAt = release?.PublishedAt,
                addinUrl = release?.AddinUrl,
                canApply = WatchtowerUrl() is not null && WatchtowerToken() is not null,
                applyState = _applyState,
                applyError = _applyError,
                checkError = error,
            });
        });

        app.MapPost("/api/system/update", async (HttpContext ctx, ApplyUpdateRequest? body, ILoggerFactory loggers) =>
        {
            if (!AuthEndpoints.IsAdmin(ctx))
                return Results.Json(new { error = "Only an administrator can manage updates." }, statusCode: 403);

            var url = WatchtowerUrl();
            var token = WatchtowerToken();
            if (url is null || token is null)
                return Results.BadRequest("Automatic update is not configured (Update:WatchtowerUrl / Update:WatchtowerToken).");
            if (_applyState is "backup" or "updating")
                return Results.Conflict("An update is already running.");

            var logger = loggers.CreateLogger("Update");
            _applyError = null;

            // 1. Резервна копія -- окремою назвою, щоб її не видаляло обмеження кількості
            //    автоматичних копій (pdm-auto-backup-*).
            string? backupFile = null;
            if (body?.Backup != false)
            {
                _applyState = "backup";
                try
                {
                    Directory.CreateDirectory(backupRoot);
                    backupFile = $"pdm-preupdate-backup-{DateTime.Now:yyyy-MM-dd_HHmm}-v{AppVersion.Current}.zip";
                    var finalPath = Path.Combine(backupRoot, backupFile);
                    var partialPath = finalPath + ".partial";
                    await SettingsEndpoints.CreateBackupZipAsync(connectionString, storage, partialPath);
                    File.Move(partialPath, finalPath, overwrite: true);
                    logger.LogInformation("Update: backup before the update saved as {File}.", backupFile);
                }
                catch (Exception ex)
                {
                    _applyState = "failed";
                    _applyError = "Backup failed: " + ex.Message;
                    logger.LogError(ex, "Update: backup before the update failed -- update not started.");
                    return Results.Problem("The backup before the update failed, the update was not started: " + ex.Message);
                }
            }

            // 2. Watchtower. Його /v1/update відповідає лише ПІСЛЯ перезапуску контейнерів, а
            //    цей процес під час перезапуску зупиняється -- тож запит іде у фоні, а клієнт
            //    отримує 202 одразу.
            _applyState = "updating";
            var image = ImageName();
            var target = url + "/v1/update" + (image is null ? "" : "?image=" + Uri.EscapeDataString(image));
            logger.LogInformation("Update: asking Watchtower to update ({Target}), current version {Version}.", target, AppVersion.Current);
            _ = Task.Run(async () =>
            {
                try
                {
                    using var request = new HttpRequestMessage(HttpMethod.Post, target);
                    request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    using var response = await Watchtower.SendAsync(request);
                    if (!response.IsSuccessStatusCode)
                    {
                        _applyState = "failed";
                        _applyError = $"Watchtower answered {(int)response.StatusCode} {response.ReasonPhrase}.";
                        logger.LogError("Update: Watchtower answered {Status}.", (int)response.StatusCode);
                    }
                    else
                    {
                        // Watchtower закінчив, а контейнер не перезапустився -- образ уже найновіший.
                        _applyState = "unchanged";
                        logger.LogInformation("Update: Watchtower finished without restarting this container (image already current?).");
                    }
                }
                catch (Exception ex)
                {
                    _applyState = "failed";
                    _applyError = "Watchtower is not reachable: " + ex.Message;
                    logger.LogError(ex, "Update: Watchtower request failed.");
                }
            });

            return Results.Accepted(value: new { backupFile, from = AppVersion.Current });
        });
    }

    private static HttpClient CreateGitHubClient()
    {
        var client = new HttpClient { Timeout = TimeSpan.FromSeconds(20) };
        client.DefaultRequestHeaders.UserAgent.Add(new ProductInfoHeaderValue("ePDM", AppVersion.Current));
        client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.github+json"));
        return client;
    }

    private static async Task<(ReleaseInfo? Release, string? Error)> LatestReleaseAsync(string repository, bool refresh)
    {
        await CacheLock.WaitAsync();
        try
        {
            if (!refresh && _cache is { } c && DateTime.UtcNow - c.At < CacheFor)
                return (c.Release, c.Error);

            ReleaseInfo? release = null;
            string? error = null;
            try
            {
                using var response = await GitHub.GetAsync($"https://api.github.com/repos/{repository}/releases/latest");
                if (response.StatusCode == System.Net.HttpStatusCode.NotFound)
                    error = "No published release yet.";
                else if (!response.IsSuccessStatusCode)
                    error = $"GitHub answered {(int)response.StatusCode}.";
                else
                    release = ReleaseInfo.Parse(await response.Content.ReadAsStringAsync());
            }
            catch (Exception ex)
            {
                error = "GitHub is not reachable: " + ex.Message;
            }

            _cache = (DateTime.UtcNow, release, error);
            return (release, error);
        }
        finally
        {
            CacheLock.Release();
        }
    }

    private sealed record ReleaseInfo(string Version, string? Name, string? Notes, string? HtmlUrl, DateTimeOffset? PublishedAt, string? AddinUrl)
    {
        public static ReleaseInfo Parse(string json)
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            string? Str(string key) => root.TryGetProperty(key, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() : null;

            string? addin = null;
            if (root.TryGetProperty("assets", out var assets) && assets.ValueKind == JsonValueKind.Array)
            {
                foreach (var a in assets.EnumerateArray())
                {
                    var name = a.TryGetProperty("name", out var n) ? n.GetString() ?? "" : "";
                    if (name.Contains("SolidWorks", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
                        addin = a.TryGetProperty("browser_download_url", out var u) ? u.GetString() : null;
                }
            }

            DateTimeOffset? published = DateTimeOffset.TryParse(Str("published_at"), out var p) ? p : null;
            return new ReleaseInfo(AppVersion.Normalize(Str("tag_name") ?? ""), Str("name"), Str("body"), Str("html_url"), published, addin);
        }
    }
}

record ApplyUpdateRequest(bool? Backup);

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
