using Npgsql;

// Podpisy w dokumentach generowanych przez program, w języku dokumentacji: nagłówki kolumn
// eksportu CSV i pola tabelki rysunkowej. Języki dokumentacji administrator
// zakłada pod dowolnym skrótem, więc wbudowane tłumaczenia są tylko dla EN i UK (ePDM); każdy podpis
// da się zmienić, a dla innych języków wpisać, w Ustawienia -> Język (tabela document_labels).
// Kolejność rozstrzygania: podpis zapisany dla języka -> wbudowany dla jego skrótu -> angielski.
static class DocumentLabels
{
    // Klucz -> wbudowane tłumaczenia (EN, UK). Kolejność wyznacza kolejność w ustawieniach.
    public static readonly (string Key, string En, string Uk)[] BuiltIn =
    [
        ("csv.no", "No.", "№"),
        ("csv.name", "Name", "Назва"),
        ("csv.quantity", "Quantity", "Кількість"),
        ("csv.totalQuantity", "Total quantity", "Кількість загалом"),
        ("csv.material", "Material", "Матеріал"),
        ("csv.standard", "Standard", "Стандарт"),
        ("csv.manufacturer", "Manufacturer", "Виробник"),
        ("csv.orderNumber1", "Order number 1", "Номер для замовлення 1"),
        ("csv.orderNumber2", "Order number 2", "Номер для замовлення 2"),
        ("csv.processes", "Processes", "Обробка"),
        // Drawing title block (GET /api/items/{id}/title-block, filled in by the CAD macros).
        ("titleblock.drawnBy", "Drawn by", "Розробив"),
        ("titleblock.approvedBy", "Approved by", "Затвердив"),
        ("titleblock.date", "Date", "Дата"),
        ("titleblock.material", "Material", "Матеріал"),
        ("titleblock.scale", "Scale", "Масштаб"),
        ("titleblock.sheet", "Sheet", "Аркуш"),
        ("titleblock.mass", "Mass", "Маса"),
        ("titleblock.company", "Company", "Компанія"),
        ("titleblock.name", "Name", "Назва"),
        ("titleblock.drawingNumber", "Drawing number", "Номер креслення"),
        ("titleblock.revision", "Revision", "Ревізія"),
        ("titleblock.format", "Format", "Формат"),
        ("titleblock.processNo", "No.", "№"),
        ("titleblock.process", "Process", "Обробка"),
        ("titleblock.processDescription", "Description", "Опис"),
        ("titleblock.bomNo", "No.", "№"),
        ("titleblock.bomDrawingNumber", "Drawing number", "Номер креслення"),
        ("titleblock.bomManufacturer", "Manufacturer / Standard", "Виробник / Стандарт"),
        ("titleblock.bomOrderNumber", "Order number", "Номер для замовлення"),
        ("titleblock.bomQuantity", "Qty", "Кільк."),
        ("titleblock.revisionLetter", "Rev.", "Рев."),
        ("titleblock.revisionDate", "Date", "Дата"),
        ("titleblock.revisionDescription", "Change description", "Опис зміни"),
        ("titleblock.revisionBy", "By", "Хто"),
    ];

    public static bool IsKnownKey(string key) => BuiltIn.Any(b => b.Key == key);

    public static string Default(string key, string? languageCode)
    {
        var b = BuiltIn.First(x => x.Key == key);
        return languageCode?.ToUpperInvariant() switch
        {
            "UK" or "UA" => b.Uk,
            _ => b.En,
        };
    }

    // Wszystkie podpisy dla języka: (klucz, obowiązujący tekst, tekst wbudowany, czy zmieniony,
    // wbudowany angielski — podpis bazowy, który ustawienia pokazują obok tłumaczenia).
    public static async Task<List<(string Key, string Text, string DefaultText, bool Custom, string BaseText)>> ForLanguageAsync(
        NpgsqlConnection conn, int languageId)
    {
        string? code;
        await using (var codeCmd = new NpgsqlCommand("SELECT code FROM project_languages WHERE id = @id;", conn))
        {
            codeCmd.Parameters.AddWithValue("id", languageId);
            code = await codeCmd.ExecuteScalarAsync() as string;
        }

        var custom = new Dictionary<string, string>();
        await using (var cmd = new NpgsqlCommand("SELECT key, text FROM document_labels WHERE language_id = @id;", conn))
        {
            cmd.Parameters.AddWithValue("id", languageId);
            await using var reader = await cmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
                custom[reader.GetString(0)] = reader.GetString(1);
        }

        return BuiltIn.Select(b =>
        {
            var def = Default(b.Key, code);
            return custom.TryGetValue(b.Key, out var text) ? (b.Key, text, def, true, b.En) : (b.Key, def, def, false, b.En);
        }).ToList();
    }

    public static async Task<Dictionary<string, string>> ResolveAsync(NpgsqlConnection conn, int? languageId)
    {
        if (languageId is null)
            return BuiltIn.ToDictionary(b => b.Key, b => b.En);
        return (await ForLanguageAsync(conn, languageId.Value)).ToDictionary(l => l.Key, l => l.Text);
    }
}
