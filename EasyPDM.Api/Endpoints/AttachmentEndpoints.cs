using System.Security.Cryptography;
using Npgsql;

// Załączniki — pliki dograne "z zewnątrz" (np. pliki CAD) do Części/Złożenia/Pliku.
// W odróżnieniu od struktury (item_relations) załącznik NIE jest osobnym elementem
// w drzewku: nie ma item_type, nie pokazuje się po lewej stronie i nie da się go
// stamtąd usunąć — zarządza się nim wyłącznie z panelu właściwości po prawej.
static class AttachmentEndpoints
{
    // Załączniki dotyczą tylko Części/Złożenia/Pliku — Folder ma już swój sposób
    // (podpięcie pliku jako elementu podrzędnego w strukturze).
    private static bool AcceptsAttachments(string itemType) => itemType != "folder";

    // ePDM-uk (30.11.2026): the name of a CAD file or drawing is the part / assembly code and must
    // be unique in the whole database -- SOLIDWORKS cannot hold two different documents of the
    // same name, and Download puts the files of an assembly into one folder, where a second file
    // of that name would replace the first. The same item may send its own name again (a new
    // version replaces the old one); another item's file of that name (case-insensitive, as on
    // Windows) refuses the upload, naming that item. Returns the refusal, or null.
    internal static async Task<string?> CadNameConflictAsync(
        NpgsqlConnection conn, Guid itemId, string itemType, string? role, string fileName)
    {
        if (role is not ("cad" or "drawing") || itemType is not ("part" or "assembly"))
            return null;
        var name = fileName;
        await using var cmd = new NpgsqlCommand("""
            SELECT i.item_number, i.item_number_prefix, i.item_number_digits, i.item_number_with_name, i.file_name
            FROM item_attachments a
            JOIN items i ON i.id = a.item_id
            WHERE a.item_id <> @itemId AND a.preview_role IN ('cad', 'drawing')
              AND lower(a.file_name) = lower(@name)
            LIMIT 1;
            """, conn);
        cmd.Parameters.AddWithValue("itemId", itemId);
        cmd.Parameters.AddWithValue("name", name);
        await using var r = await cmd.ExecuteReaderAsync();
        if (!await r.ReadAsync())
            return null;
        var owner = ItemNumbering.RecordName(
            r.IsDBNull(0) ? null : r.GetInt32(0),
            r.IsDBNull(1) ? null : r.GetString(1),
            r.IsDBNull(2) ? null : r.GetInt32(2),
            r.IsDBNull(3) ? null : r.GetBoolean(3),
            r.GetString(4));
        return $"The file name \"{name}\" is already used by another item: {owner}. CAD file names must be unique in the database.";
    }

    public static void MapAttachmentEndpoints(this WebApplication app, string connectionString, StorageSettings storage, UploadPolicy uploads)
    {
        // GET /api/items/{itemId}/attachments — odczyt, świadomie otwarty dla KAŻDEGO
        // zalogowanego użytkownika (zob. GET /api/items), bez sprawdzenia dostępu do projektu.
        app.MapGet("/api/items/{itemId:guid}/attachments", async (Guid itemId, HttpContext ctx) =>
        {
            var info = await ItemEndpoints.GetItemTypeAndStatus(connectionString, itemId);
            if (info is null)
                return Results.NotFound();

            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            var sql = $"""
                SELECT a.id, a.file_name, a.file_size, a.uploaded_at, a.preview_role, a.revision_number,
                       {UserNames.FullNameSql("u")}, a.file_hash, revision_label(a.item_id, a.revision_number)
                FROM item_attachments a
                LEFT JOIN users u ON u.id = a.uploaded_by
                WHERE a.item_id = @itemId
                ORDER BY a.uploaded_at;
                """;
            await using var cmd = new NpgsqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("itemId", itemId);

            var result = new List<object>();
            await using var reader = await cmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
            {
                result.Add(new
                {
                    id = reader.GetGuid(0),
                    fileName = reader.GetString(1),
                    fileSize = reader.IsDBNull(2) ? (long?)null : reader.GetInt64(2),
                    uploadedAt = reader.IsDBNull(3) ? (DateTime?)null : reader.GetDateTime(3),
                    role = reader.IsDBNull(4) ? null : reader.GetString(4),
                    revisionNumber = reader.IsDBNull(5) ? (int?)null : reader.GetInt32(5),
                    revisionLabel = reader.IsDBNull(8) ? null : reader.GetString(8),
                    uploadedBy = reader.IsDBNull(6) ? null : reader.GetString(6),
                    // Changes whenever the stored file does -- also when the server rewrites it
                    // in place, as the drawing stamp does on review and release -- so the web
                    // app can put it in the file's URL and its PDF preview reloads.
                    version = reader.IsDBNull(7) ? null : reader.GetString(7)
                });
            }

            return Results.Ok(result);
        });

        // POST /api/items/{itemId}/attachments   multipart/form-data: file (wymagany)
        app.MapPost("/api/items/{itemId:guid}/attachments", async (Guid itemId, HttpRequest request, HttpContext ctx) =>
        {
            if (!request.HasFormContentType)
                return Results.BadRequest("Expected multipart/form-data.");

            var form = await request.ReadFormAsync();
            var file = form.Files.GetFile("file");
            if (file is null || file.Length == 0)
                return Results.BadRequest("No file in the 'file' field.");
            if (uploads.Check(file) is { } refused)
                return refused;

            var role = form["role"].ToString();
            if (role == "") role = null;
            if (role is not null && role is not ("pdf" or "step" or "cad" or "drawing" or "image"))
                return Results.BadRequest("Field 'role' must be 'pdf', 'step', 'cad', 'drawing', 'image' or empty.");

            // Which ePDM sheet a drawing PDF was exported from (sent by the CAD macros); the
            // release stamp needs it to find the APPROVED BY field (DrawingStamp.cs). Anything
            // else -- another value, or on a non-PDF -- is simply not recorded.
            var sheetLayout = form["sheetLayout"].ToString();
            if (role != "pdf" || !DrawingStamp.IsKnownLayout(sheetLayout))
                sheetLayout = null;

            // The version stamp a CAD client wrote into the file it sends (CadVersionEndpoints.cs);
            // kept only on a "cad" file and only in a plain form, anything else is ignored.
            var contentVersion = CadVersionEndpoints.CleanContentVersion(role, form["contentVersion"].ToString());

            var info = await ItemEndpoints.GetItemTypeAndStatus(connectionString, itemId);
            if (info is null)
                return Results.NotFound("The item does not exist.");

            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            if (!await ItemEndpoints.HasProjectAccessAsync(conn, ctx, info.Value.ProjectId))
                return ItemEndpoints.ProjectAccessForbidden();

            if (!AcceptsAttachments(info.Value.ItemType))
                return Results.BadRequest("This item type does not take attachments.");
            if (ItemEndpoints.IsLocked(info.Value.ItemType, info.Value.Status))
                return Results.BadRequest("Attachments can only be added while the item is In progress.");
            var user = (CurrentUser)ctx.Items["CurrentUser"]!;
            if (!ItemEndpoints.CanEditOwnerLocked(user.Id, info.Value.OwnerId, info.Value.OwnerLocked))
                return ItemEndpoints.OwnerLockedForbidden();

            // ePDM-uk: optional "phase" (R / Y / G) -- the uploader moves the current revision to
            // another phase together with the file (RevisionPhases.cs). Before the file is
            // stored, so a refused phase leaves nothing behind.
            // ePDM-uk: a CAD file name (= the part / assembly code) is unique in the whole database.
            // Checked before anything changes, so a refused file leaves the item as it was.
            if (await CadNameConflictAsync(conn, itemId, info.Value.ItemType, role, file.FileName) is { } nameConflict)
                return Results.Conflict(nameConflict);

            if (await RevisionPhases.TryApplyAsync(conn, null, itemId, form["phase"].ToString(), user.Id) is { } phaseError)
                return Results.BadRequest(phaseError);

            // ePDM-uk naming (RevisionPhases.WithRevisionLabel): PDF, STEP and the model image of a
            // part / assembly end with the CURRENT revision label ("C0005(plate).R3.pdf"). The CAD
            // file and the drawing are stored under EXACTLY the name they were sent with -- the
            // part / assembly code, unique in the database (CadNameConflictAsync): assemblies and
            // drawings refer to them by that name, so the server never changes it.
            // ePDM v1.0.1: PDF and 3D exports (STEP / IGES / STL) get "<record>_<label>_<date>.<ext>"
            // (RevisionPhases.ExportFileName); the model image keeps "<record>.<label>.png".
            var storedName = file.FileName;
            if (info.Value.ItemType is "part" or "assembly")
            {
                if (role is "pdf" or "step" or "image")
                {
                    var currentLabel = await RevisionPhases.LabelAsync(conn, itemId, info.Value.RevisionNumber);
                    if (role is "pdf" or "step")
                        storedName = RevisionPhases.ExportFileName(file.FileName, currentLabel ?? "", RevisionPhases.ExportDateToday());
                    else if (!string.IsNullOrEmpty(currentLabel))
                        storedName = RevisionPhases.WithRevisionLabel(file.FileName, currentLabel);
                }
            }

            var attachmentId = Guid.NewGuid();
            // ePDM-uk: читабельне сховище (ReadableStorage.cs) -- папка з номером елемента
            // ("C0005") і оригінальна назва файлу; запис через тимчасовий файл.
            var numberLabel = await ReadableStorage.ItemNumberLabelAsync(conn, itemId);
            var attachmentDir = Path.Combine(storage.Path, "attachments", ReadableStorage.ItemFolderName(numberLabel, itemId));
            Directory.CreateDirectory(attachmentDir);
            var tempPath = ReadableStorage.TempPath(attachmentDir);
            var preferredPath = Path.Combine(attachmentDir, ReadableStorage.SafeFileName(storedName));
            var storedPath = preferredPath;
            var committed = false;

            await using (var stream = File.Create(tempPath))
            {
                await file.CopyToAsync(stream);
            }

            string hash;
            using (var sha256 = SHA256.Create())
            await using (var readStream = File.OpenRead(tempPath))
            {
                hash = Convert.ToHexString(await sha256.ComputeHashAsync(readStream));
            }

            const string insertSql = """
                INSERT INTO item_attachments (id, item_id, file_name, file_path, file_hash, file_size, uploaded_at, uploaded_by, preview_role, revision_number, sheet_layout, content_version)
                VALUES (@id, @itemId, @fileName, @filePath, @hash, @size, now(), @uploadedBy, @role, @revisionNumber, @sheetLayout, @contentVersion);
                """;
            try
            {
                // Спершу прибираємо рядок, який новий файл замінює (та сама ревізія / слот), і лише
                // потім обираємо ім'я: тоді його файл уже «сирота» і буде перезаписаний на місці.
                await ReplaceExistingRoleAttachmentAsync(conn, itemId, role, storedName, preferredPath, info.Value.RevisionNumber, user.Id);
                storedPath = await ReadableStorage.ChooseFinalPathAsync(conn, attachmentDir, storedName);
                ReadableStorage.Commit(tempPath, storedPath);
                committed = true;

                await using var insertCmd = new NpgsqlCommand(insertSql, conn);
                insertCmd.Parameters.AddWithValue("id", attachmentId);
                insertCmd.Parameters.AddWithValue("itemId", itemId);
                insertCmd.Parameters.AddWithValue("fileName", storedName);
                insertCmd.Parameters.AddWithValue("filePath", storedPath);
                insertCmd.Parameters.AddWithValue("hash", hash);
                insertCmd.Parameters.AddWithValue("uploadedBy", user.Id);
                insertCmd.Parameters.AddWithValue("size", file.Length);
                insertCmd.Parameters.AddWithValue("role", (object?)role ?? DBNull.Value);
                insertCmd.Parameters.AddWithValue("revisionNumber", (object?)info.Value.RevisionNumber ?? DBNull.Value);
                insertCmd.Parameters.AddWithValue("sheetLayout", (object?)sheetLayout ?? DBNull.Value);
                insertCmd.Parameters.AddWithValue("contentVersion", (object?)contentVersion ?? DBNull.Value);
                await insertCmd.ExecuteNonQueryAsync();
                if (role == "cad")
                    await CadVersionEndpoints.RecordAsync(conn, itemId, attachmentId, storedName, contentVersion, hash, info.Value.RevisionNumber, user.Id);
            }
            catch
            {
                ReadableStorage.TryDelete(tempPath);
                if (committed)
                    ReadableStorage.TryDelete(storedPath);
                throw;
            }

            await LogAttachmentHistoryAsync(conn, itemId, storedName, "added", user.Id);

            var phaseState = await RevisionPhases.GetStateAsync(conn, itemId);
            return Results.Created($"/api/attachments/{attachmentId}", new
            {
                id = attachmentId, fileName = storedName, role,
                revisionLabel = phaseState?.Label, revisionPhase = phaseState?.Phase,
            });
        });

        // POST /api/items/{itemId}/attachments/register   body: { "filePath": "..." }
        // Rejestruje JUŻ ISTNIEJĄCY plik w magazynie jako załącznik, BEZ kopiowania —
        // używane, gdy klient (np. makro FreeCAD) i serwer współdzielą ten sam dysk/magazyn:
        // plik już fizycznie leży w storageRoot, więc nie ma sensu przesyłać go drugi raz
        // przez HTTP. Ze względu na brak autoryzacji w API akceptowane są WYŁĄCZNIE ścieżki
        // leżące wewnątrz skonfigurowanego StorageRoot — inaczej dowolny wywołujący mógłby
        // "podpiąć" jako załącznik dowolny plik z dysku serwera.
        app.MapPost("/api/items/{itemId:guid}/attachments/register", async (Guid itemId, RegisterAttachmentRequest body, HttpContext ctx) =>
        {
            if (body.Role is not null && body.Role is not ("pdf" or "step" or "cad" or "drawing" or "image"))
                return Results.BadRequest("Field 'role' must be 'pdf', 'step', 'cad', 'drawing', 'image' or empty.");

            var info = await ItemEndpoints.GetItemTypeAndStatus(connectionString, itemId);
            if (info is null)
                return Results.NotFound("The item does not exist.");

            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            if (!await ItemEndpoints.HasProjectAccessAsync(conn, ctx, info.Value.ProjectId))
                return ItemEndpoints.ProjectAccessForbidden();

            if (!AcceptsAttachments(info.Value.ItemType))
                return Results.BadRequest("This item type does not take attachments.");
            if (ItemEndpoints.IsLocked(info.Value.ItemType, info.Value.Status))
                return Results.BadRequest("Attachments can only be added while the item is In progress.");
            var user = (CurrentUser)ctx.Items["CurrentUser"]!;
            if (!ItemEndpoints.CanEditOwnerLocked(user.Id, info.Value.OwnerId, info.Value.OwnerLocked))
                return ItemEndpoints.OwnerLockedForbidden();

            string fullPath;
            string storageRootFull;
            try
            {
                fullPath = Path.GetFullPath(body.FilePath);
                storageRootFull = Path.GetFullPath(storage.Path);
            }
            catch (ArgumentException)
            {
                return Results.BadRequest("Invalid file path.");
            }

            if (!fullPath.StartsWith(storageRootFull + Path.DirectorySeparatorChar, StringComparison.Ordinal))
                return Results.BadRequest("The path must be inside the server's file storage.");

            if (!File.Exists(fullPath))
                return Results.NotFound("No file exists at the given path.");

            if (await CadNameConflictAsync(conn, itemId, info.Value.ItemType, body.Role, Path.GetFileName(fullPath)) is { } nameConflict)
                return Results.Conflict(nameConflict);

            // ePDM-uk: optional phase of the current revision, as with an uploaded file.
            if (await RevisionPhases.TryApplyAsync(conn, null, itemId, body.Phase, user.Id) is { } phaseError)
                return Results.BadRequest(phaseError);

            var attachmentId = Guid.NewGuid();
            var fileName = Path.GetFileName(fullPath);
            var fileSize = new FileInfo(fullPath).Length;

            string hash;
            using (var sha256 = SHA256.Create())
            await using (var readStream = File.OpenRead(fullPath))
            {
                hash = Convert.ToHexString(await sha256.ComputeHashAsync(readStream));
            }

            await ReplaceExistingRoleAttachmentAsync(conn, itemId, body.Role, fileName, fullPath, info.Value.RevisionNumber, user.Id);

            const string insertSql = """
                INSERT INTO item_attachments (id, item_id, file_name, file_path, file_hash, file_size, uploaded_at, uploaded_by, preview_role, revision_number)
                VALUES (@id, @itemId, @fileName, @filePath, @hash, @size, now(), @uploadedBy, @role, @revisionNumber);
                """;
            await using var insertCmd = new NpgsqlCommand(insertSql, conn);
            insertCmd.Parameters.AddWithValue("id", attachmentId);
            insertCmd.Parameters.AddWithValue("itemId", itemId);
            insertCmd.Parameters.AddWithValue("fileName", fileName);
            insertCmd.Parameters.AddWithValue("filePath", fullPath);
            insertCmd.Parameters.AddWithValue("hash", hash);
            insertCmd.Parameters.AddWithValue("uploadedBy", user.Id);
            insertCmd.Parameters.AddWithValue("size", fileSize);
            insertCmd.Parameters.AddWithValue("role", (object?)body.Role ?? DBNull.Value);
            insertCmd.Parameters.AddWithValue("revisionNumber", (object?)info.Value.RevisionNumber ?? DBNull.Value);
            await insertCmd.ExecuteNonQueryAsync();
            if (body.Role == "cad")
                await CadVersionEndpoints.RecordAsync(conn, itemId, attachmentId, fileName,
                    CadVersionEndpoints.CleanContentVersion(body.Role, body.ContentVersion), hash, info.Value.RevisionNumber, user.Id);

            await LogAttachmentHistoryAsync(conn, itemId, fileName, "added", user.Id);

            return Results.Created($"/api/attachments/{attachmentId}", new { id = attachmentId, fileName, role = body.Role });
        });

        // GET /api/attachments/{id}/file — pobranie załącznika, świadomie otwarte dla
        // KAŻDEGO zalogowanego użytkownika (zob. GET /api/items), bez sprawdzenia dostępu
        // do projektu.
        app.MapGet("/api/attachments/{id:guid}/file", async (Guid id, HttpContext ctx) =>
        {
            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            const string sql = """
                SELECT ia.file_path, ia.file_name
                FROM item_attachments ia
                WHERE ia.id = @id;
                """;
            await using var cmd = new NpgsqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("id", id);

            string path, fileName;
            await using (var reader = await cmd.ExecuteReaderAsync())
            {
                if (!await reader.ReadAsync())
                    return Results.NotFound();

                path = reader.GetString(0);
                fileName = reader.GetString(1);
            }

            if (!File.Exists(path))
                return Results.NotFound("The file is missing from the server's storage.");

            // The same URL can serve another file: an upload of the same revision replaces it, and
            // the drawing stamp rewrites the PDF on review and release. Browsers may otherwise keep
            // the old copy on their own heuristics; "no-cache" makes them ask first, and the file's
            // modification time answers with a 304 when nothing changed.
            ctx.Response.Headers.CacheControl = "no-cache";
            return Results.File(path, "application/octet-stream", fileName,
                lastModified: File.GetLastWriteTimeUtc(path));
        });

        // DELETE /api/attachments/{id}
        app.MapDelete("/api/attachments/{id:guid}", async (Guid id, HttpContext ctx) =>
        {
            await using var conn = new NpgsqlConnection(connectionString);
            await conn.OpenAsync();

            string filePath;
            Guid itemId;
            string fileName;
            string itemType;
            string? status;
            Guid? ownerId;
            bool ownerLocked;
            Guid projectId;
            string? role;
            await using (var selectCmd = new NpgsqlCommand(
                """
                SELECT ia.file_path, ia.item_id, ia.file_name, i.item_type, i.status, i.owner_id, i.owner_locked, i.project_id, ia.preview_role
                FROM item_attachments ia JOIN items i ON i.id = ia.item_id WHERE ia.id = @id;
                """, conn))
            {
                selectCmd.Parameters.AddWithValue("id", id);
                await using var reader = await selectCmd.ExecuteReaderAsync();
                if (!await reader.ReadAsync())
                    return Results.NotFound();

                filePath = reader.GetString(0);
                itemId = reader.GetGuid(1);
                fileName = reader.GetString(2);
                itemType = reader.GetString(3);
                status = reader.IsDBNull(4) ? null : reader.GetString(4);
                ownerId = reader.IsDBNull(5) ? (Guid?)null : reader.GetGuid(5);
                ownerLocked = reader.GetBoolean(6);
                projectId = reader.GetGuid(7);
                role = reader.IsDBNull(8) ? null : reader.GetString(8);
            }

            if (!await ItemEndpoints.HasProjectAccessAsync(conn, ctx, projectId))
                return ItemEndpoints.ProjectAccessForbidden();

            if (ItemEndpoints.IsLocked(itemType, status))
                return Results.BadRequest("Attachments can only be removed while the item is In progress.");

            var user = (CurrentUser)ctx.Items["CurrentUser"]!;
            if (!ItemEndpoints.CanEditOwnerLocked(user.Id, ownerId, ownerLocked))
                return ItemEndpoints.OwnerLockedForbidden();
            var userId = user.Id;

            await using (var deleteCmd = new NpgsqlCommand("DELETE FROM item_attachments WHERE id = @id;", conn))
            {
                deleteCmd.Parameters.AddWithValue("id", id);
                await deleteCmd.ExecuteNonQueryAsync();
            }

            await LogAttachmentHistoryAsync(conn, itemId, fileName, "removed", userId);

            try { File.Delete(filePath); } catch (IOException) { /* magazyn i tak jest sierocy — nie blokujemy usunięcia rekordu */ }

            // Zrzut modelu (rola "image") istnieje WYŁĄCZNIE po to, żeby pokazać ten model —
            // powstaje razem ze STEP-em przy wysyłce z CAD-a i bez niego nie ma czego
            // przedstawiać. Usuwany razem, inaczej zostawałby w bazie i w magazynie obrazek,
            // którego nic już nie wyświetla ani nie da się z niczym powiązać.
            // ePDM-uk: STEP files of earlier revisions are kept, so the image goes only with the
            // last STEP of the item.
            if (role == "step")
            {
                await using var anyStep = new NpgsqlCommand(
                    "SELECT EXISTS (SELECT 1 FROM item_attachments WHERE item_id = @itemId AND preview_role = 'step');", conn);
                anyStep.Parameters.AddWithValue("itemId", itemId);
                if (await anyStep.ExecuteScalarAsync() is not true)
                    await DeleteRoleAttachmentsAsync(conn, itemId, "image", userId);
            }

            return Results.Ok();
        });
    }

    // Who replaces what is enforced here, not in the clients, so the web app and the CAD macros
    // (which send files straight through the API) behave the same. History of the old rules
    // (single-slot pdf/step, cad accumulating per revision) is in git.
    //
    // newFilePath to ścieżka, pod którą leży NOWY plik: przy /register makro kopiuje go w
    // miejsce starego (ta sama ścieżka), więc stary wiersz znika, ale pliku nie wolno ruszyć.
    private static async Task ReplaceExistingRoleAttachmentAsync(
        NpgsqlConnection conn, Guid itemId, string? role, string fileName, string newFilePath, int? revisionNumber, Guid userId)
    {
        // ePDM-uk (30.11.2026):
        //   cad / drawing -- ONE current file per role: a new upload replaces every earlier one,
        //     whatever its revision (the file name carries no revision any more, see
        //     RevisionPhases.WithRevisionLabel; item_cad_versions keeps the hashes of all of them
        //     for the outdated-copy check);
        //   pdf / step -- one file PER REVISION: an upload replaces the file of the same revision
        //     only, those of earlier revisions stay (their names end with their own label);
        //   image -- one current file, as before: it shows the current model.
        if (role is "cad" or "drawing" or "image")
            await DeleteRoleAttachmentsAsync(conn, itemId, role, userId, newFilePath);
        else if (role is "pdf" or "step")
            await DeleteSameRevisionAttachmentsAsync(conn, itemId, role, revisionNumber, fileName, newFilePath, userId);
    }

    // The pdf / step file of the given revision (or, for files from before revision numbers were
    // recorded, of the same name).
    private static async Task DeleteSameRevisionAttachmentsAsync(
        NpgsqlConnection conn, Guid itemId, string role, int? revisionNumber, string fileName, string newFilePath, Guid userId)
    {
        var existing = new List<(string FileName, string FilePath)>();
        await using (var deleteCmd = new NpgsqlCommand("""
            DELETE FROM item_attachments
            WHERE item_id = @itemId AND preview_role = @role
              AND ((@rev::int IS NOT NULL AND revision_number = @rev) OR file_name = @fileName)
            RETURNING file_name, file_path;
            """, conn))
        {
            deleteCmd.Parameters.AddWithValue("itemId", itemId);
            deleteCmd.Parameters.AddWithValue("role", role);
            deleteCmd.Parameters.AddWithValue("rev", (object?)revisionNumber ?? DBNull.Value);
            deleteCmd.Parameters.AddWithValue("fileName", fileName);
            await using var reader = await deleteCmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
                existing.Add((reader.GetString(0), reader.GetString(1)));
        }

        foreach (var (name, path) in existing)
        {
            await LogAttachmentHistoryAsync(conn, itemId, name, "removed", userId);
            DeleteStoredFileUnlessSame(path, newFilePath);
        }
    }

    private static async Task DeleteSameNameAttachmentsAsync(
        NpgsqlConnection conn, Guid itemId, string role, string fileName, string newFilePath, Guid userId)
    {
        var existing = new List<string>();
        await using (var deleteCmd = new NpgsqlCommand("""
            DELETE FROM item_attachments
            WHERE item_id = @itemId AND preview_role = @role AND file_name = @fileName
            RETURNING file_path;
            """, conn))
        {
            deleteCmd.Parameters.AddWithValue("itemId", itemId);
            deleteCmd.Parameters.AddWithValue("role", role);
            deleteCmd.Parameters.AddWithValue("fileName", fileName);
            await using var reader = await deleteCmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
                existing.Add(reader.GetString(0));
        }

        if (existing.Count == 0)
            return;

        await LogAttachmentHistoryAsync(conn, itemId, fileName, "removed", userId);
        foreach (var path in existing.Distinct())
            DeleteStoredFileUnlessSame(path, newFilePath);
    }

    private static void DeleteStoredFileUnlessSame(string path, string keepPath)
    {
        if (string.Equals(Path.GetFullPath(path), Path.GetFullPath(keepPath), StringComparison.Ordinal))
            return;
        try { File.Delete(path); } catch (IOException) { /* magazyn i tak jest sierocy — nie blokujemy zastąpienia */ }
    }

    // Kasuje WSZYSTKIE załączniki danej roli na elemencie -- wiersze, pliki w magazynie i wpis
    // w historii. Używane w dwóch miejscach: przy zastępowaniu slotu nowym plikiem (wyżej)
    // oraz przy usuwaniu STEP-a, które zabiera ze sobą zrzut modelu (zob. MapDelete).
    private static async Task DeleteRoleAttachmentsAsync(
        NpgsqlConnection conn, Guid itemId, string role, Guid userId, string? keepPath = null)
    {
        var existing = new List<(Guid Id, string FileName, string FilePath)>();
        await using (var selectCmd = new NpgsqlCommand(
            "SELECT id, file_name, file_path FROM item_attachments WHERE item_id = @itemId AND preview_role = @role;", conn))
        {
            selectCmd.Parameters.AddWithValue("itemId", itemId);
            selectCmd.Parameters.AddWithValue("role", role);
            await using var reader = await selectCmd.ExecuteReaderAsync();
            while (await reader.ReadAsync())
                existing.Add((reader.GetGuid(0), reader.GetString(1), reader.GetString(2)));
        }

        if (existing.Count == 0)
            return;

        await using (var deleteCmd = new NpgsqlCommand(
            "DELETE FROM item_attachments WHERE item_id = @itemId AND preview_role = @role;", conn))
        {
            deleteCmd.Parameters.AddWithValue("itemId", itemId);
            deleteCmd.Parameters.AddWithValue("role", role);
            await deleteCmd.ExecuteNonQueryAsync();
        }

        foreach (var (_, fileName, filePath) in existing)
        {
            await LogAttachmentHistoryAsync(conn, itemId, fileName, "removed", userId);
            if (keepPath is not null)
                DeleteStoredFileUnlessSame(filePath, keepPath);
            else
                try { File.Delete(filePath); } catch (IOException) { /* magazyn i tak jest sierocy — nie blokujemy zastąpienia */ }
        }
    }

    // Wpis do panelu "Historia" Części/Złożenia — osobna tabela, bo usunięty załącznik
    // znika z item_attachments, więc samo to nie wystarczy do zachowania śladu kto/kiedy.
    private static async Task LogAttachmentHistoryAsync(
        NpgsqlConnection conn, Guid itemId, string fileName, string action, Guid userId)
    {
        const string sql = """
            INSERT INTO item_attachment_history (item_id, file_name, action, user_id)
            VALUES (@itemId, @fileName, @action, @userId);
            """;
        await using var cmd = new NpgsqlCommand(sql, conn);
        cmd.Parameters.AddWithValue("itemId", itemId);
        cmd.Parameters.AddWithValue("fileName", fileName);
        cmd.Parameters.AddWithValue("action", action);
        cmd.Parameters.AddWithValue("userId", userId);
        await cmd.ExecuteNonQueryAsync();
    }
}

// ContentVersion: the version stamp the SolidWorks macro writes into the file (see
// CadVersionEndpoints), as the "contentVersion" form field of a plain upload.
record RegisterAttachmentRequest(string FilePath, string? Role = null, string? ContentVersion = null, string? Phase = null);
