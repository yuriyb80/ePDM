using Npgsql;

// ePDM-uk: revision phases R / Y / G (migration 082_revision_phases.sql).
//
//   R  development and prototypes          R1, R2, ...
//   Y  pre-series, pilot, qualification     Y1, Y2, ...
//   G  serial production                    G1, G2, ...
//
// The label of a revision is phase + counter within the phase ("R3", "G1"); the counter starts
// again at 1 whenever the phase changes. items.revision_number stays the internal key that
// attachments, CAD versions and revision comments refer to -- item_revision_phases maps each
// revision number to its phase. The database fills that table on its own (trigger
// items_revision_phase): a new revision continues the phase of the previous one with the counter
// + 1, the first one is R1 (G1 for purchased / standard / client-supplied items). Everything
// here only changes the phase of the CURRENT revision when the user chooses another one.
//
// Rules:
//   * the phase only moves forward, R < Y < G, possibly R -> G in one step;
//   * a user chooses it while the item is "w_pracy" (the revision is still open): when creating
//     the item, when uploading a file, or when returning a released item to "w_pracy";
//   * purchased, standard and client-supplied items are always G;
//   * an assembly in phase Y or G cannot contain a component in phase R (checked before
//     "sprawdzany" and "wydany", see ItemEndpoints PATCH /status);
//   * an administrator may correct the phase of the current revision in any status and in any
//     direction (correction=true) -- meant for data that existed before the phases.
static class RevisionPhases
{
    // SQL expressions for queries over "items i": the label and the phase of the item's current
    // revision. Functions from migration 082.
    public const string LabelSql = "revision_label(i.id, i.revision_number)";
    public const string PhaseSql = "revision_phase(i.id, i.revision_number)";

    // Appended to a SELECT list over "items i"; read back with ReadLabel / ReadPhase by name, so
    // the positions of the columns before it do not move.
    public const string SelectColumns =
        "revision_label(i.id, i.revision_number) AS rev_label, revision_phase(i.id, i.revision_number) AS rev_phase";

    public static string? ReadLabel(NpgsqlDataReader r)
    {
        var o = r.GetOrdinal("rev_label");
        return r.IsDBNull(o) ? null : r.GetString(o);
    }

    public static string? ReadPhase(NpgsqlDataReader r)
    {
        var o = r.GetOrdinal("rev_phase");
        return r.IsDBNull(o) ? null : r.GetString(o);
    }

    public static bool IsValid(string? phase) => phase is "R" or "Y" or "G";

    public static string? Normalize(string? phase)
    {
        var p = phase?.Trim().ToUpperInvariant();
        return IsValid(p) ? p : null;
    }

    public static int Rank(string? phase) => phase switch
    {
        "R" => 1,
        "Y" => 2,
        "G" => 3,
        _ => 0,
    };

    public static string Label(string phase, int seq) => $"{phase}{seq}";

    // Revision token at the end of a file name stem: a phase label ("R3", "G12") or an old letter
    // label ("A", "AB"). Upper case only, so an ordinary word in a name is not taken for one.
    private static readonly System.Text.RegularExpressions.Regex RevisionToken =
        new(@"\.(?:[RYG][0-9]{1,4}|[A-Z]{1,3})$", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    // File naming of a part's / assembly's attachments (agreed 30.11.2026):
    //   * PDF, STEP, model image: the name ends with the label of the revision the file belongs
    //     to -- "C0005(plate).A.pdf" / "C0005(plate).pdf" -> "C0005(plate).R3.pdf" -- and PDF /
    //     STEP of earlier revisions are kept (WithRevisionLabel);
    //   * CAD file and drawing (.SLDPRT, .SLDASM, .SLDDRW, .FCStd, ...): stored under the name
    //     they were sent with (the part / assembly code, unique in the database), never changed
    //     by the server, and only the current file is kept. Assemblies and drawings refer to
    //     their components by file name; the revision travels inside the file instead, as the
    //     SOLIDWORKS custom property EPDM_Revision written by EasyPDMUpload.bas.
    public static string WithRevisionLabel(string fileName, string label) =>
        $"{WithoutRevisionLabel(Path.GetFileNameWithoutExtension(fileName))}.{label}{Path.GetExtension(fileName)}";

    public static string WithoutRevisionLabelInName(string fileName) =>
        WithoutRevisionLabel(Path.GetFileNameWithoutExtension(fileName)) + Path.GetExtension(fileName);

    // ePDM v1.0.1: generated exports -- PDF and 3D (STEP / IGES / STL, role "pdf" / "step") --
    // are named "<record>_<revision>_<dd-MM-yyyy>.<ext>": brackets and dots of the record name
    // become "_", then the revision label and the date of the upload follow.
    //   "4(Ningo_гайка).G1.step" -> "4_Ningo_гайка_G1_11-12-2026.step"
    // An older label or date already in the sent name (".G1", ".A", "_G1_10-12-2026") is dropped
    // first, so the server alone decides them. The model image keeps WithRevisionLabel.
    private static readonly System.Text.RegularExpressions.Regex ExportSuffix =
        new(@"_(?:[RYG][0-9]{1,4}|[A-Z]{1,3})_[0-9]{2}-[0-9]{2}-[0-9]{4}$", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
    private static readonly System.Text.RegularExpressions.Regex ExportSeparators =
        new(@"[().]+", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
    private static readonly System.Text.RegularExpressions.Regex RepeatedUnderscores =
        new(@"_{2,}", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    public static string ExportFileName(string fileName, string label, DateOnly date)
    {
        var stem = WithoutRevisionLabel(Path.GetFileNameWithoutExtension(fileName));
        stem = ExportSuffix.Replace(stem, "");
        stem = ExportSeparators.Replace(stem, "_");
        stem = RepeatedUnderscores.Replace(stem, "_").Trim('_', ' ');
        if (stem.Length == 0)
            stem = "file";
        var labelPart = string.IsNullOrEmpty(label) ? "" : $"_{label}";
        return $"{stem}{labelPart}_{date.ToString("dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture)}{Path.GetExtension(fileName)}";
    }

    // Date written into export names: the calendar day in Ukraine (the server and its container
    // usually run in UTC, which would give yesterday's date after midnight Kyiv time). Falls back
    // to the server's own time zone when the zone database has no Kyiv entry.
    public static DateOnly ExportDateToday()
    {
        foreach (var id in new[] { "Europe/Kyiv", "Europe/Kiev", "FLE Standard Time" })
        {
            try
            {
                var zone = TimeZoneInfo.FindSystemTimeZoneById(id);
                return DateOnly.FromDateTime(TimeZoneInfo.ConvertTimeFromUtc(DateTime.UtcNow, zone));
            }
            catch (TimeZoneNotFoundException) { }
            catch (InvalidTimeZoneException) { }
        }
        return DateOnly.FromDateTime(DateTime.Now);
    }

    private static string WithoutRevisionLabel(string stem)
    {
        var m = RevisionToken.Match(stem);
        return m.Success && m.Index > 0 ? stem[..m.Index] : stem;
    }

    // Kinds that are never developed in-house -- the same list as revision_phase_fixed() in SQL.
    public static bool IsFixedG(string? rodzaj) => rodzaj is "Zakupowa" or "Zakupowe" or "Normalia" or "Klienta";

    public sealed record State(
        Guid ItemId, string ItemType, string? Status, int RevisionNumber,
        string Phase, int Seq, string? PrevPhase, int? PrevSeq, string? FixedPhase)
    {
        public string Label => RevisionPhases.Label(Phase, Seq);

        // Counter the revision gets in a given phase: continues the previous revision when the
        // phase stays, starts at 1 when it changes.
        public int SeqFor(string phase) => PrevPhase == phase && PrevSeq is not null ? PrevSeq.Value + 1 : 1;

        // Lowest phase the current revision may have: that of the previous revision.
        public string MinPhase => PrevPhase ?? "R";
    }

    public static async Task<State?> GetStateAsync(NpgsqlConnection conn, Guid itemId, NpgsqlTransaction? tx = null)
    {
        const string sql = """
            SELECT i.item_type, i.status, i.revision_number, revision_phase_fixed(i.properties),
                   cur.phase, cur.phase_seq, prev.phase, prev.phase_seq
            FROM items i
            LEFT JOIN item_revision_phases cur
                   ON cur.item_id = i.id AND cur.revision_number = i.revision_number
            LEFT JOIN LATERAL (
                SELECT p.phase, p.phase_seq FROM item_revision_phases p
                WHERE p.item_id = i.id AND p.revision_number < i.revision_number
                ORDER BY p.revision_number DESC LIMIT 1
            ) prev ON true
            WHERE i.id = @id;
            """;
        await using var cmd = new NpgsqlCommand(sql, conn, tx);
        cmd.Parameters.AddWithValue("id", itemId);
        await using var r = await cmd.ExecuteReaderAsync();
        if (!await r.ReadAsync())
            return null;

        var itemType = r.GetString(0);
        if (itemType is not ("part" or "assembly") || r.IsDBNull(2))
            return null;

        var revision = r.GetInt32(2);
        var prevPhase = r.IsDBNull(6) ? null : r.GetString(6);
        var prevSeq = r.IsDBNull(7) ? (int?)null : r.GetInt32(7);
        var fixedPhase = r.IsDBNull(3) ? null : r.GetString(3);
        // No row for the current revision should not happen after migration 082; behave like
        // the trigger would have.
        var phase = r.IsDBNull(4) ? (fixedPhase ?? prevPhase ?? "R") : r.GetString(4);
        var seq = r.IsDBNull(5) ? (prevPhase == phase && prevSeq is not null ? prevSeq.Value + 1 : 1) : r.GetInt32(5);

        return new State(itemId, itemType, r.IsDBNull(1) ? null : r.GetString(1), revision,
            phase, seq, prevPhase, prevSeq, fixedPhase);
    }

    // Why a phase cannot be chosen for the current revision, or null when it can. Messages are in
    // English like the rest of the API; the web front end translates them (server-messages-uk.ts).
    public static string? Validate(State state, string phase, bool correction, bool isAdmin)
    {
        if (correction)
            return isAdmin ? null : "Only an administrator can correct the revision phase.";

        if (state.Status != "w_pracy")
            return "The revision phase can only be chosen while the item is In progress.";
        if (state.FixedPhase is not null && phase != state.FixedPhase)
            return "Purchased, standard and client-supplied items are always in phase G.";
        if (Rank(phase) < Rank(state.MinPhase))
            return $"The revision phase cannot go back from {state.MinPhase} to {phase}.";
        return null;
    }

    // Sets the phase (and its counter) of the item's current revision and records the change in
    // the item history. Validation is the caller's job (Validate above). Returns the new label.
    public static async Task<string> SetAsync(NpgsqlConnection conn, NpgsqlTransaction? tx, State state,
        string phase, int? seq, Guid userId)
    {
        var newSeq = seq is > 0 ? seq.Value : state.SeqFor(phase);
        var newLabel = Label(phase, newSeq);
        if (phase == state.Phase && newSeq == state.Seq)
            return newLabel;

        const string sql = """
            INSERT INTO item_revision_phases (item_id, revision_number, phase, phase_seq, set_by, set_at)
            VALUES (@id, @rev, @phase, @seq, @userId, now())
            ON CONFLICT (item_id, revision_number) DO UPDATE
                SET phase = EXCLUDED.phase, phase_seq = EXCLUDED.phase_seq,
                    set_by = EXCLUDED.set_by, set_at = EXCLUDED.set_at;

            INSERT INTO item_change_history (item_id, change, old_value, new_value, user_id)
            VALUES (@id, 'phase', @oldLabel, @newLabel, @userId);
            """;
        await using var cmd = new NpgsqlCommand(sql, conn, tx);
        cmd.Parameters.AddWithValue("id", state.ItemId);
        cmd.Parameters.AddWithValue("rev", state.RevisionNumber);
        cmd.Parameters.AddWithValue("phase", phase);
        cmd.Parameters.AddWithValue("seq", newSeq);
        cmd.Parameters.AddWithValue("userId", userId);
        cmd.Parameters.AddWithValue("oldLabel", state.Label);
        cmd.Parameters.AddWithValue("newLabel", newLabel);
        await cmd.ExecuteNonQueryAsync();
        return newLabel;
    }

    // Validates and sets in one go -- the shape every endpoint taking an optional "phase" needs.
    // Returns an error message (nothing changed) or null.
    public static async Task<string?> TryApplyAsync(NpgsqlConnection conn, NpgsqlTransaction? tx, Guid itemId,
        string? requestedPhase, Guid userId)
    {
        if (string.IsNullOrWhiteSpace(requestedPhase))
            return null;
        var phase = Normalize(requestedPhase);
        if (phase is null)
            return "Invalid revision phase — allowed: 'R', 'Y', 'G'.";
        var state = await GetStateAsync(conn, itemId, tx);
        if (state is null)
            return "Only parts and assemblies have a revision phase.";
        if (phase == state.Phase)
            return null;
        if (Validate(state, phase, correction: false, isAdmin: false) is { } error)
            return error;
        await SetAsync(conn, tx, state, phase, null, userId);
        return null;
    }

    // Purchased / standard / client-supplied item whose kind was changed after creation: it moves
    // to G before review (forward only -- an item already in G stays as it is).
    public static async Task EnsureFixedPhaseAsync(NpgsqlConnection conn, NpgsqlTransaction? tx, Guid itemId, Guid userId)
    {
        var state = await GetStateAsync(conn, itemId, tx);
        if (state?.FixedPhase is null || state.Phase == state.FixedPhase)
            return;
        if (Rank(state.FixedPhase) > Rank(state.Phase))
            await SetAsync(conn, tx, state, state.FixedPhase, null, userId);
    }

    // Direct components (parts and assemblies) of an assembly whose phase is lower than the
    // assembly's phase allows: in phase Y or G no component may be in R. Labels "C0005 (R2)".
    public static async Task<List<(Guid Id, string Label, string Phase)>> FindPhaseConflictsAsync(
        NpgsqlConnection conn, Guid assemblyId, NpgsqlTransaction? tx = null)
    {
        var state = await GetStateAsync(conn, assemblyId, tx);
        var result = new List<(Guid, string, string)>();
        if (state is null || state.ItemType != "assembly" || Rank(state.Phase) < Rank("Y"))
            return result;

        const string sql = """
            SELECT i.id, i.file_name, i.item_number, i.item_number_prefix, i.item_number_digits,
                   i.item_number_with_name, revision_phase(i.id, i.revision_number),
                   revision_label(i.id, i.revision_number)
            FROM item_relations ir
            JOIN items i ON i.id = ir.child_id
            WHERE ir.parent_id = @id AND i.item_type IN ('part', 'assembly')
              AND revision_phase_rank(revision_phase(i.id, i.revision_number)) < revision_phase_rank('Y')
            ORDER BY ir.position;
            """;
        await using var cmd = new NpgsqlCommand(sql, conn, tx);
        cmd.Parameters.AddWithValue("id", assemblyId);
        await using var r = await cmd.ExecuteReaderAsync();
        while (await r.ReadAsync())
        {
            var label = ItemNumbering.RecordName(
                r.IsDBNull(2) ? null : r.GetInt32(2),
                r.IsDBNull(3) ? null : r.GetString(3),
                r.IsDBNull(4) ? null : r.GetInt32(4),
                r.IsDBNull(5) ? null : r.GetBoolean(5),
                r.GetString(1));
            result.Add((r.GetGuid(0), $"{label} ({r.GetString(7)})", r.GetString(6)));
        }
        return result;
    }

    public static async Task<string?> LabelAsync(NpgsqlConnection conn, Guid itemId, int? revisionNumber, NpgsqlTransaction? tx = null)
    {
        if (revisionNumber is null)
            return null;
        await using var cmd = new NpgsqlCommand("SELECT revision_label(@id, @rev);", conn, tx);
        cmd.Parameters.AddWithValue("id", itemId);
        cmd.Parameters.AddWithValue("rev", revisionNumber.Value);
        return await cmd.ExecuteScalarAsync() as string;
    }
}
