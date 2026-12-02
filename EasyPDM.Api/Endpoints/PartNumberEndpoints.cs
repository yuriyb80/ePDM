using System.Globalization;
using System.Text.RegularExpressions;
using Npgsql;

// "Призначення номерів" -- rezerwacja numerów części przed ich utworzeniem (zob. migracja 083).
//
// Numer to losowa, jeszcze nieużyta liczba 1-99999 pokazywana jako 5 cyfr z zerami (01002).
// Typ dokłada przyrostek: produkcja -- nic, element elektryczny -- "E", część kupowana -- "P".
// Unikalna jest sama liczba (kolumna number), nie numer z literą, więc 01002 i 01002E nigdy
// nie istnieją obok siebie.
//
// Podgląd numeru (GET /next) niczego nie blokuje: formularz pokazuje wylosowany numer, a
// rezerwacja próbuje zapisać właśnie ten. Jeśli w międzyczasie zajął go ktoś inny (przy 99 999
// numerach rzadkość), serwer losuje nowy i ODDAJE go w odpowiedzi -- interfejs pokazuje to,
// co faktycznie zapisano, więc użytkownik nigdy nie dostaje numeru, którego nie ma w bazie.
public static class PartNumberEndpoints
{
    public const int MinNumber = 1;
    public const int MaxNumber = 99999;

    private static readonly Dictionary<string, string> Suffixes = new()
    {
        ["manufacturing"] = "",
        ["electro"] = "E",
        ["purchased"] = "P",
    };

    // Łacińskie litery (wielkie), cyfry, "_" i "-"; zaczyna się literą -- BLB_1, Q1-1, AZ-1.
    private static readonly Regex ProjectCodePattern = new("^[A-Z][A-Z0-9_-]{0,19}$", RegexOptions.CultureInvariant);

    public static string FormatNumber(int number) => number.ToString("D5", CultureInfo.InvariantCulture);

    public static string PartCode(int number, string type) => FormatNumber(number) + Suffixes[type];

    public static string NormalizeProjectCode(string? code) => (code ?? "").Trim().ToUpperInvariant();

    public static bool IsValidProjectCode(string code) => ProjectCodePattern.IsMatch(code);

    public static void MapPartNumberEndpoints(this WebApplication app, string connectionString)
    {
        // GET /api/part-numbers — wszystkie rezerwacje, najnowsze pierwsze.
        app.MapGet("/api/part-numbers", async () =>
        {
            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            const string sql = """
                SELECT id, number, part_type, part_code, project_code, name, engineer, reserved_on, note
                FROM part_number_reservations
                ORDER BY created_at DESC, id DESC;
                """;
            await using var cmd = new NpgsqlCommand(sql, conn);
            var rows = new List<object>();
            await using var reader = await cmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
            {
                rows.Add(new
                {
                    id = reader.GetInt32(0),
                    number = FormatNumber(reader.GetInt32(1)),
                    type = reader.GetString(2),
                    partCode = reader.GetString(3),
                    projectCode = reader.GetString(4),
                    name = reader.GetString(5),
                    engineer = reader.GetString(6),
                    date = reader.GetFieldValue<DateOnly>(7).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                    note = reader.IsDBNull(8) ? null : reader.GetString(8),
                });
            }

            return Results.Ok(rows);
        });

        // GET /api/part-numbers/next — losowy wolny numer do podglądu w formularzu.
        app.MapGet("/api/part-numbers/next", async () =>
        {
            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            var number = await RandomFreeNumberAsync(conn);
            return number is int n
                ? Results.Ok(new { number = FormatNumber(n) })
                : Results.Conflict("All part numbers are already reserved.");
        });

        // GET /api/part-numbers/projects — zapamiętane kody projektów.
        app.MapGet("/api/part-numbers/projects", async () =>
        {
            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            await using var cmd = new NpgsqlCommand("SELECT code FROM part_number_projects ORDER BY code;", conn);
            var codes = new List<string>();
            await using var reader = await cmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
                codes.Add(reader.GetString(0));

            return Results.Ok(codes);
        });

        // POST /api/part-numbers
        // body: { "type": "electro", "projectCode": "BLB_1", "name": "кронштейн",
        //         "engineer": "Юрій Б.", "date": "2026-11-01", "note": null, "number": "01002" }
        // "number" to numer z podglądu -- użyty, jeśli wciąż wolny; inaczej losowany nowy.
        app.MapPost("/api/part-numbers", async (PartNumberRequest body, HttpContext ctx) =>
        {
            var type = body.Type?.Trim() ?? "";
            if (!Suffixes.ContainsKey(type))
                return Results.BadRequest("Choose a part type.");

            var projectCode = NormalizeProjectCode(body.ProjectCode);
            if (!IsValidProjectCode(projectCode))
                return Results.BadRequest("The project code must start with a Latin letter and may contain only Latin letters, digits, '_' and '-' (up to 20 characters).");

            var name = body.Name?.Trim() ?? "";
            if (name.Length == 0)
                return Results.BadRequest("The part name cannot be empty.");

            var engineer = body.Engineer?.Trim() ?? "";
            if (engineer.Length == 0)
                return Results.BadRequest("The engineer cannot be empty.");

            if (!DateOnly.TryParseExact(body.Date?.Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
                return Results.BadRequest("Invalid reservation date.");

            var note = string.IsNullOrWhiteSpace(body.Note) ? null : body.Note.Trim();

            int? preferred = int.TryParse(body.Number, NumberStyles.None, CultureInfo.InvariantCulture, out var p)
                && p is >= MinNumber and <= MaxNumber ? p : null;

            var user = (CurrentUser)ctx.Items["CurrentUser"]!;

            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            await using (var projectCmd = new NpgsqlCommand(
                "INSERT INTO part_number_projects (code) VALUES (@code) ON CONFLICT DO NOTHING;", conn))
            {
                projectCmd.Parameters.AddWithValue("code", projectCode);
                await projectCmd.ExecuteNonQueryAsync();
            }

            // Kilka prób na wypadek, gdyby ktoś równolegle zajął ten sam numer -- UNIQUE(number)
            // w bazie jest jedynym arbitrem, sprawdzenie "czy wolny" przed INSERT nie wystarcza.
            for (var attempt = 0; attempt < 10; attempt++)
            {
                var number = attempt == 0 && preferred is int pref ? pref : await RandomFreeNumberAsync(conn);
                if (number is not int n)
                    return Results.Conflict("All part numbers are already reserved.");

                const string sql = """
                    INSERT INTO part_number_reservations
                        (number, part_type, part_code, project_code, name, engineer, reserved_on, note, created_by)
                    VALUES (@number, @type, @code, @project, @name, @engineer, @date, @note, @userId)
                    ON CONFLICT DO NOTHING
                    RETURNING id;
                    """;
                await using var cmd = new NpgsqlCommand(sql, conn);
                var partCode = PartCode(n, type);
                cmd.Parameters.AddWithValue("number", n);
                cmd.Parameters.AddWithValue("type", type);
                cmd.Parameters.AddWithValue("code", partCode);
                cmd.Parameters.AddWithValue("project", projectCode);
                cmd.Parameters.AddWithValue("name", name);
                cmd.Parameters.AddWithValue("engineer", engineer);
                cmd.Parameters.AddWithValue("date", date);
                cmd.Parameters.AddWithValue("note", (object?)note ?? DBNull.Value);
                cmd.Parameters.AddWithValue("userId", user.Id);

                if (await cmd.ExecuteScalarAsync() is int id)
                {
                    return Results.Created($"/api/part-numbers/{id}", new
                    {
                        id,
                        number = FormatNumber(n),
                        type,
                        partCode,
                        projectCode,
                        name,
                        engineer,
                        date = date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                        note,
                    });
                }
            }

            return Results.Conflict("Could not reserve a free part number. Try again.");
        });

        // DELETE /api/part-numbers/{id} — tylko administrator (pomyłkowa rezerwacja). Numer
        // wraca do puli wolnych.
        app.MapDelete("/api/part-numbers/{id:int}", async (int id, HttpContext ctx) =>
        {
            if (!AuthEndpoints.IsAdmin(ctx))
                return Results.Text("Administrator rights required.", statusCode: StatusCodes.Status403Forbidden);

            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            await using var cmd = new NpgsqlCommand("DELETE FROM part_number_reservations WHERE id = @id;", conn);
            cmd.Parameters.AddWithValue("id", id);
            var affected = await cmd.ExecuteNonQueryAsync();
            return affected == 0 ? Results.NotFound() : Results.Ok();
        });
    }

    // Losowy numer spośród jeszcze wolnych; null, gdy pula jest wyczerpana. Najpierw kilka
    // tanich prób losowych (pula prawie pusta przez lata), dopiero potem pełne przejście po
    // wszystkich wolnych numerach -- żeby losowanie działało także przy prawie pełnej puli.
    private static async Task<int?> RandomFreeNumberAsync(NpgsqlConnection conn)
    {
        for (var i = 0; i < 20; i++)
        {
            var candidate = Random.Shared.Next(MinNumber, MaxNumber + 1);
            await using var check = new NpgsqlCommand(
                "SELECT 1 FROM part_number_reservations WHERE number = @n;", conn);
            check.Parameters.AddWithValue("n", candidate);
            if (await check.ExecuteScalarAsync() is null)
                return candidate;
        }

        await using var cmd = new NpgsqlCommand("""
            SELECT n FROM generate_series(@min, @max) AS n
            WHERE NOT EXISTS (SELECT 1 FROM part_number_reservations r WHERE r.number = n)
            ORDER BY random()
            LIMIT 1;
            """, conn);
        cmd.Parameters.AddWithValue("min", MinNumber);
        cmd.Parameters.AddWithValue("max", MaxNumber);
        return await cmd.ExecuteScalarAsync() is int free ? free : null;
    }
}

record PartNumberRequest(string? Type, string? ProjectCode, string? Name, string? Engineer, string? Date, string? Note, string? Number);
