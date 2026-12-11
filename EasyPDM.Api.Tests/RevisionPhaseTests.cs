using System.Net;
using System.Net.Http.Json;
using System.Text.Json;

namespace EasyPDM.Api.Tests;

// ePDM-uk: revision phases R / Y / G (migration 082, RevisionPhases.cs). The label is the phase
// with a counter that restarts when the phase changes; the phase only moves forward; purchased,
// standard and client-supplied items are always G; an assembly in Y or G cannot contain R.
[Collection("ePDM database")]
public class RevisionPhaseTests
{
    private const string AdminUsername = "admin";
    private const string AdminPassword = "admin";

    private static async Task<Guid> CreateItemAsync(HttpClient client, Guid projectId, string name,
        string itemType = "part", string rodzaj = "Wykonywana", string? phase = null, Guid? parentId = null)
    {
        var response = await client.PostAsJsonAsync($"/api/projects/{projectId}/nodes", new
        {
            name,
            itemType,
            properties = new { rodzaj },
            parentId,
            phase,
        });
        response.EnsureSuccessStatusCode();
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        return body.GetProperty("id").GetGuid();
    }

    private static async Task<(string? Label, string? Phase)> RevisionAsync(HttpClient client, Guid itemId)
    {
        var body = await client.GetFromJsonAsync<JsonElement>($"/api/items/{itemId}");
        return (body.GetProperty("revisionLabel").GetString(), body.GetProperty("revisionPhase").GetString());
    }

    private static Task<HttpResponseMessage> SetStatusAsync(HttpClient client, Guid itemId, string status,
        string? phase = null, bool promoteChildren = false) =>
        client.PatchAsJsonAsync($"/api/items/{itemId}/status", new { status, phase, promoteChildren });

    private static Task<HttpResponseMessage> SetPhaseAsync(HttpClient client, Guid itemId, string phase,
        bool correction = false, int? phaseSeq = null) =>
        client.PatchAsJsonAsync($"/api/items/{itemId}/phase", new { phase, correction, phaseSeq });

    private static async Task ReleaseAsync(HttpClient client, Guid itemId)
    {
        (await SetStatusAsync(client, itemId, "sprawdzany")).EnsureSuccessStatusCode();
        (await SetStatusAsync(client, itemId, "wydany")).EnsureSuccessStatusCode();
    }

    private static async Task<HttpResponseMessage> UploadAsync(HttpClient client, Guid itemId, string fileName, string? phase,
        string role = "cad")
    {
        using var form = new MultipartFormDataContent();
        form.Add(new ByteArrayContent("data"u8.ToArray()), "file", fileName);
        form.Add(new StringContent(role), "role");
        if (phase is not null)
            form.Add(new StringContent(phase), "phase");
        return await client.PostAsync($"/api/items/{itemId}/attachments", form);
    }

    [Fact]
    public async Task Nowy_element_dostaje_R1_Y1_albo_G1()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");

        var made = await CreateItemAsync(client, projectId, "Кронштейн");
        Assert.Equal(("R1", "R"), await RevisionAsync(client, made));

        var preSeries = await CreateItemAsync(client, projectId, "Корпус", phase: "Y");
        Assert.Equal(("Y1", "Y"), await RevisionAsync(client, preSeries));

        // Purchased: always G, a different phase is refused before anything is created.
        var bought = await CreateItemAsync(client, projectId, "Підшипник", rodzaj: "Zakupowa");
        Assert.Equal(("G1", "G"), await RevisionAsync(client, bought));
        var refused = await client.PostAsJsonAsync($"/api/projects/{projectId}/nodes",
            new { name = "Гвинт", itemType = "part", properties = new { rodzaj = "Normalia" }, phase = "R" });
        Assert.Equal(HttpStatusCode.BadRequest, refused.StatusCode);
    }

    [Fact]
    public async Task Licznik_rosnie_w_fazie_i_zaczyna_od_1_po_zmianie_fazy()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");
        var item = await CreateItemAsync(client, projectId, "Вал");

        // Released R1 -> back to work: R2 (same phase, counter + 1).
        await ReleaseAsync(client, item);
        (await SetStatusAsync(client, item, "w_pracy")).EnsureSuccessStatusCode();
        Assert.Equal(("R2", "R"), await RevisionAsync(client, item));

        // The uploader moves the open revision straight to G: G1.
        (await UploadAsync(client, item, "Вал.G1.SLDPRT", "G")).EnsureSuccessStatusCode();
        Assert.Equal(("G1", "G"), await RevisionAsync(client, item));

        // Released G1 -> back to work: going back to R is refused, staying in G gives G2.
        await ReleaseAsync(client, item);
        var back = await SetStatusAsync(client, item, "w_pracy", phase: "R");
        Assert.Equal(HttpStatusCode.BadRequest, back.StatusCode);
        Assert.Equal(("G1", "G"), await RevisionAsync(client, item));
        (await SetStatusAsync(client, item, "w_pracy")).EnsureSuccessStatusCode();
        Assert.Equal(("G2", "G"), await RevisionAsync(client, item));
        Assert.Equal(HttpStatusCode.BadRequest, (await SetPhaseAsync(client, item, "Y")).StatusCode);
    }

    [Fact]
    public async Task Faze_nowej_rewizji_mozna_wybrac_przy_powrocie_do_pracy()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");
        var item = await CreateItemAsync(client, projectId, "Плита");

        await ReleaseAsync(client, item);
        var response = await SetStatusAsync(client, item, "w_pracy", phase: "Y");
        response.EnsureSuccessStatusCode();
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("Y1", body.GetProperty("revisionLabel").GetString());

        // A phase only goes with returning to work, not with other transitions.
        Assert.Equal(HttpStatusCode.BadRequest, (await SetStatusAsync(client, item, "sprawdzany", phase: "G")).StatusCode);
    }

    [Fact]
    public async Task Poza_praca_faze_zmienia_tylko_korekta_administratora()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var admin = factory.CreateClient();
        await admin.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await admin.CreateProjectAsync($"Фази {Guid.NewGuid()}");
        var item = await CreateItemAsync(admin, projectId, "Стійка");
        await ReleaseAsync(admin, item);

        Assert.Equal(HttpStatusCode.BadRequest, (await SetPhaseAsync(admin, item, "G")).StatusCode);

        // Correction of data from before the phases: any status, explicit counter.
        (await SetPhaseAsync(admin, item, "G", correction: true, phaseSeq: 3)).EnsureSuccessStatusCode();
        Assert.Equal(("G3", "G"), await RevisionAsync(admin, item));
    }

    [Fact]
    public async Task Zlozenie_Y_lub_G_nie_moze_zawierac_R()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");

        var assembly = await CreateItemAsync(client, projectId, "Рама", itemType: "assembly", rodzaj: "Wykonywane", phase: "Y");
        var partR = await CreateItemAsync(client, projectId, "Стрижень", parentId: assembly);
        var partG = await CreateItemAsync(client, projectId, "Шайба", rodzaj: "Zakupowa", parentId: assembly);
        (await SetStatusAsync(client, partR, "sprawdzany")).EnsureSuccessStatusCode();
        (await SetStatusAsync(client, partG, "sprawdzany")).EnsureSuccessStatusCode();

        var precheck = await client.GetFromJsonAsync<JsonElement>($"/api/items/{assembly}/status-precheck?target=sprawdzany");
        Assert.False(precheck.GetProperty("ok").GetBoolean());
        Assert.Equal(partR, precheck.GetProperty("phaseConflicts").EnumerateArray().Single().GetProperty("id").GetGuid());

        Assert.Equal(HttpStatusCode.BadRequest, (await SetStatusAsync(client, assembly, "sprawdzany")).StatusCode);
        Assert.Equal(("Y1", "Y"), await RevisionAsync(client, assembly));

        // Component brought to Y (back to work, phase chosen there): the assembly may go on.
        (await SetStatusAsync(client, partR, "w_pracy")).EnsureSuccessStatusCode();
        (await SetPhaseAsync(client, partR, "Y")).EnsureSuccessStatusCode();
        (await SetStatusAsync(client, partR, "sprawdzany")).EnsureSuccessStatusCode();
        (await SetStatusAsync(client, assembly, "sprawdzany")).EnsureSuccessStatusCode();
    }

    [Fact]
    public async Task Zlozenie_R_moze_zawierac_Y_i_G()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");

        var assembly = await CreateItemAsync(client, projectId, "Стенд", itemType: "assembly", rodzaj: "Wykonywane");
        var partY = await CreateItemAsync(client, projectId, "Кришка", phase: "Y", parentId: assembly);
        var partG = await CreateItemAsync(client, projectId, "Болт", rodzaj: "Normalia", parentId: assembly);
        (await SetStatusAsync(client, partY, "sprawdzany")).EnsureSuccessStatusCode();
        (await SetStatusAsync(client, partG, "sprawdzany")).EnsureSuccessStatusCode();

        (await SetStatusAsync(client, assembly, "sprawdzany")).EnsureSuccessStatusCode();
    }

    [Fact]
    public async Task Pdf_step_i_obraz_dostaja_w_nazwie_biezaca_rewizje()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");
        var item = await CreateItemAsync(client, projectId, "Кронштейн", phase: "Y");

        // An older macro still names the PDF with a letter; the server stores the current label.
        var pdf = await UploadAsync(client, item, "7(Кронштейн).A.pdf", null, role: "pdf");
        pdf.EnsureSuccessStatusCode();
        // v1.0.1: "<record>_<label>_<dd-MM-yyyy>.<ext>" -- brackets and dots become "_".
        // The date is the server's (Kyiv) calendar day, so only its shape is checked.
        const string date = @"_[0-9]{2}-[0-9]{2}-20[0-9]{2}";
        Assert.Matches($@"^7_Кронштейн_Y1{date}\.pdf$", (await pdf.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("fileName").GetString());

        var step = await UploadAsync(client, item, "7(Кронштейн).step", null, role: "step");
        Assert.Matches($@"^7_Кронштейн_Y1{date}\.step$", (await step.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("fileName").GetString());

        // IGES / STL exports go in the 3D slot under the same naming.
        var stl = await UploadAsync(client, item, "7(Кронштейн).Y1.stl", null, role: "step");
        Assert.Matches($@"^7_Кронштейн_Y1{date}\.stl$", (await stl.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("fileName").GetString());

        // CAD files keep the name they were sent with -- assemblies refer to them by it.
        var cad = await UploadAsync(client, item, "7(Кронштейн).A.SLDPRT", null);
        Assert.Equal("7(Кронштейн).A.SLDPRT", (await cad.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("fileName").GetString());
    }

    [Fact]
    public async Task Pdf_poprzednich_rewizji_zostaje_a_CAD_jest_jeden()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Фази {Guid.NewGuid()}");
        var item = await CreateItemAsync(client, projectId, "Плита");

        (await UploadAsync(client, item, "8(Плита).SLDPRT", null)).EnsureSuccessStatusCode();
        (await UploadAsync(client, item, "8(Плита).pdf", null, role: "pdf")).EnsureSuccessStatusCode();
        await ReleaseAsync(client, item);
        (await SetStatusAsync(client, item, "w_pracy", phase: "G")).EnsureSuccessStatusCode();
        (await UploadAsync(client, item, "8(Плита).SLDPRT", null)).EnsureSuccessStatusCode();
        (await UploadAsync(client, item, "8(Плита).R1.pdf", null, role: "pdf")).EnsureSuccessStatusCode();
        // The same revision sent again replaces its own PDF only.
        (await UploadAsync(client, item, "8(Плита).pdf", null, role: "pdf")).EnsureSuccessStatusCode();

        var attachments = await client.GetFromJsonAsync<JsonElement>($"/api/items/{item}/attachments");
        var byRole = attachments.EnumerateArray()
            .GroupBy(a => a.GetProperty("role").GetString())
            .ToDictionary(g => g.Key ?? "", g => g.Select(a => a.GetProperty("fileName").GetString()).OrderBy(n => n).ToList());
        Assert.Equal(new List<string?> { "8(Плита).SLDPRT" }, byRole["cad"]);
        var pdfs = byRole["pdf"];
        Assert.Equal(2, pdfs.Count);
        Assert.Matches(@"^8_Плита_G1_[0-9]{2}-[0-9]{2}-20[0-9]{2}\.pdf$", pdfs[0]);
        Assert.Matches(@"^8_Плита_R1_[0-9]{2}-[0-9]{2}-20[0-9]{2}\.pdf$", pdfs[1]);
    }

    [Fact]
    public async Task Nazwa_pliku_CAD_jest_unikalna_w_bazie()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync(AdminUsername, AdminPassword);
        var projectId = await client.CreateProjectAsync($"Назви {Guid.NewGuid()}");
        var first = await CreateItemAsync(client, projectId, "Кронштейн");
        var second = await CreateItemAsync(client, projectId, "Пластина");
        var code = $"KR-{Guid.NewGuid():N}"[..12];

        (await UploadAsync(client, first, $"{code}.SLDPRT", null)).EnsureSuccessStatusCode();
        // The same item sends its own name again: allowed (a new version replaces the old one).
        (await UploadAsync(client, first, $"{code}.SLDPRT", null)).EnsureSuccessStatusCode();
        // Another item, the same name -- also in another letter case: refused.
        Assert.Equal(HttpStatusCode.Conflict, (await UploadAsync(client, second, $"{code.ToLowerInvariant()}.sldprt", null)).StatusCode);
        // A drawing of the same code is another name (other extension).
        (await UploadAsync(client, first, $"{code}.SLDDRW", null, role: "drawing")).EnsureSuccessStatusCode();
    }
}
