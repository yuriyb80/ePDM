using System.Text;
using Npgsql;

// ePDM-uk: читабельні назви файлів у сховищі.
//
// Оригінальний ePDM зберігав кожен файл під GUID-ом (<id>.ext), а справжню назву тримав лише в
// базі, тож у провіднику файл було не знайти. Тепер файл лягає під своєю оригінальною назвою
// (очищеною від символів, заборонених у Windows), а вкладення Деталей/Збірок -- ще й у папку з
// номером елемента, напр. storage/attachments/C0005/C0005(plate).A.sldprt. Номер елемента ніколи
// не змінюється, тож папка не «старіє» після перейменувань.
//
// Усе інше лишається як було: база й надалі зберігає повний шлях кожного файлу (file_path), а
// завантаження з застосунку бере назву з file_name. Тому старі файли з GUID-назвами працюють і
// далі, а для їх перейменування є окремий скрипт tools/rename-storage-files.sh.
//
// Запис іде через тимчасовий файл: спершу дані пишуться в ".upload-<guid>.tmp" у тій самій папці,
// і лише коли вирішено, під яким ім'ям файл ляже (і старий рядок тієї ж ролі вже прибрано), він
// переноситься на місце. Так повторне надсилання тієї самої ревізії замінює файл на місці, а не
// створює «назва (2).ext».
static class ReadableStorage
{
    private static readonly HashSet<string> WindowsReserved = new(StringComparer.OrdinalIgnoreCase)
    {
        "CON", "PRN", "AUX", "NUL",
        "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
    };

    private const int MaxNameLength = 180;

    // Назва файлу, безпечна для диска й для провідника Windows (через SMB): без шляху, без
    // заборонених і керівних символів, без крапок/пробілів у кінці, не зарезервована, не порожня.
    public static string SafeFileName(string? originalName)
    {
        var name = originalName ?? "";
        // Браузер на Windows інколи надсилає повний шлях -- лишаємо тільки останню частину.
        var cut = name.LastIndexOfAny(['/', '\\']);
        if (cut >= 0) name = name[(cut + 1)..];

        var sb = new StringBuilder(name.Length);
        foreach (var ch in name)
            sb.Append(char.IsControl(ch) || "\\/:*?\"<>|".Contains(ch) ? '_' : ch);
        name = sb.ToString().Trim().TrimEnd('.', ' ');

        if (name.Length == 0 || name.StartsWith('.') && name.Trim('.').Length == 0)
            name = "file";

        var ext = Path.GetExtension(name);
        var stem = Path.GetFileNameWithoutExtension(name);
        if (stem.Length == 0) { stem = name; ext = ""; }
        if (WindowsReserved.Contains(stem))
            stem += "_";

        if (stem.Length + ext.Length > MaxNameLength)
        {
            if (ext.Length > 20) ext = "";
            stem = stem[..Math.Max(1, MaxNameLength - ext.Length)].TrimEnd('.', ' ');
        }
        return stem + ext;
    }

    // Назва папки для вкладень елемента: його мітка-номер ("C0005") або, якщо номера немає
    // (Файл), -- id елемента, як і раніше.
    public static string ItemFolderName(string? numberLabel, Guid itemId)
    {
        if (string.IsNullOrWhiteSpace(numberLabel))
            return itemId.ToString();
        var safe = SafeFileName(numberLabel);
        return safe == "file" ? itemId.ToString() : safe;
    }

    // Перший вільний варіант "назва.ext", "назва (2).ext", "назва (3).ext"... у папці dir.
    // isTaken отримує повний шлях кандидата і вирішує, чи він зайнятий.
    public static string PickPath(string dir, string fileName, Func<string, bool> isTaken)
    {
        var candidate = Path.Combine(dir, fileName);
        if (!isTaken(candidate))
            return candidate;

        var ext = Path.GetExtension(fileName);
        var stem = Path.GetFileNameWithoutExtension(fileName);
        for (var n = 2; n < 100_000; n++)
        {
            candidate = Path.Combine(dir, $"{stem} ({n}){ext}");
            if (!isTaken(candidate))
                return candidate;
        }
        // Практично недосяжно; лишаємо унікальність через GUID.
        return Path.Combine(dir, $"{stem} ({Guid.NewGuid():N}){ext}");
    }

    public static string TempPath(string dir) => Path.Combine(dir, $".upload-{Guid.NewGuid():N}.tmp");

    // Файл у тій самій папці, назва якого відрізняється лише регістром (на SMB/Windows це той
    // самий файл). Повертає його повний шлях або null.
    public static string? FindCaseInsensitive(string path)
    {
        var dir = Path.GetDirectoryName(path);
        if (dir is null || !Directory.Exists(dir))
            return null;
        var name = Path.GetFileName(path);
        foreach (var existing in Directory.EnumerateFiles(dir))
            if (string.Equals(Path.GetFileName(existing), name, StringComparison.OrdinalIgnoreCase))
                return existing;
        return null;
    }

    // Чи посилається на цей шлях хоч один рядок у будь-якій таблиці з файлами.
    public static async Task<bool> IsReferencedAsync(NpgsqlConnection conn, string path, NpgsqlTransaction? tx = null)
    {
        foreach (var table in StoragePaths.FileTables)
        {
            // "table" -- лише зі сталого списку StoragePaths.FileTables.
            await using var cmd = new NpgsqlCommand(
                $"SELECT EXISTS (SELECT 1 FROM {table} WHERE file_path = @path);", conn, tx);
            cmd.Parameters.AddWithValue("path", path);
            if (await cmd.ExecuteScalarAsync() is true)
                return true;
        }
        return false;
    }

    // Остаточний шлях для нового файлу з назвою originalName у папці dir: сама назва, якщо вона
    // вільна або зайнята «сиротою» (файлом, на який уже не посилається жоден рядок -- його буде
    // перезаписано), інакше -- з суфіксом " (2)", " (3)"...
    public static async Task<string> ChooseFinalPathAsync(NpgsqlConnection conn, string dir, string originalName)
    {
        var fileName = SafeFileName(originalName);
        var taken = new Dictionary<string, bool>(StringComparer.Ordinal);
        foreach (var candidateName in Candidates(fileName))
        {
            var candidate = Path.Combine(dir, candidateName);
            var existing = FindCaseInsensitive(candidate);
            if (existing is null)
                return candidate;
            if (!await IsReferencedAsync(conn, existing))
            {
                // Сирота з іншим регістром -- прибираємо, щоб не мати двох «однакових» файлів у SMB.
                if (!string.Equals(existing, candidate, StringComparison.Ordinal))
                    TryDelete(existing);
                return candidate;
            }
        }
        return Path.Combine(dir, $"{Path.GetFileNameWithoutExtension(fileName)} ({Guid.NewGuid():N}){Path.GetExtension(fileName)}");
    }

    private static IEnumerable<string> Candidates(string fileName)
    {
        yield return fileName;
        var ext = Path.GetExtension(fileName);
        var stem = Path.GetFileNameWithoutExtension(fileName);
        for (var n = 2; n < 10_000; n++)
            yield return $"{stem} ({n}){ext}";
    }

    // Мітка номера елемента ("C0005") для назви папки його вкладень; null, якщо номера немає.
    public static async Task<string?> ItemNumberLabelAsync(NpgsqlConnection conn, Guid itemId)
    {
        await using var cmd = new NpgsqlCommand(
            "SELECT item_number, item_number_prefix, item_number_digits FROM items WHERE id = @id;", conn);
        cmd.Parameters.AddWithValue("id", itemId);
        await using var reader = await cmd.ExecuteReaderAsync();
        if (!await reader.ReadAsync())
            return null;
        var number = reader.IsDBNull(0) ? (int?)null : reader.GetInt32(0);
        var prefix = reader.IsDBNull(1) ? null : reader.GetString(1);
        var digits = reader.IsDBNull(2) ? (int?)null : reader.GetInt32(2);
        return ItemNumbering.Label(number, prefix, digits);
    }

    // Переносить тимчасовий файл на остаточне місце (з перезаписом).
    public static void Commit(string tempPath, string finalPath) => File.Move(tempPath, finalPath, overwrite: true);

    public static void TryDelete(string? path)
    {
        if (string.IsNullOrEmpty(path)) return;
        try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { }
    }
}
