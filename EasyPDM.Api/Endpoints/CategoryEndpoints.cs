using Npgsql;

// ePDM: класифікатор категорій (таблиця item_categories, міграція 084). Елемент зберігає код
// категорії у properties.category; веб-картка показує його поруч з описом, макрос SolidWorks
// синхронізує його з властивістю файлу EPDM_category.
static class CategoryEndpoints
{
    public static void MapCategoryEndpoints(this WebApplication app, string connectionString)
    {
        // GET /api/item-categories -> [{ code, description }] у порядку position.
        app.MapGet("/api/item-categories", async () =>
        {
            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            await using var cmd = new NpgsqlCommand(
                "SELECT code, description FROM item_categories ORDER BY position, code;", conn);
            var list = new List<object>();
            await using var reader = await cmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
                list.Add(new { code = reader.GetString(0), description = reader.GetString(1) });

            return Results.Ok(list);
        });
    }

    // Канонічний код із каталогу для введеного значення (без урахування регістру й пробілів
    // по краях), або null, якщо такої категорії немає.
    public static async Task<string?> CanonicalCodeAsync(NpgsqlConnection conn, NpgsqlTransaction? tx, string value)
    {
        await using var cmd = new NpgsqlCommand(
            "SELECT code FROM item_categories WHERE lower(code) = lower(@v);", conn, tx);
        cmd.Parameters.AddWithValue("v", value.Trim());
        return await cmd.ExecuteScalarAsync() as string;
    }
}
