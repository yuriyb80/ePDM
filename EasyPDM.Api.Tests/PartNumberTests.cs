using System.Net;
using System.Net.Http.Json;
using System.Text.Json;

namespace EasyPDM.Api.Tests;

// "Призначення номерів": losowy, unikalny 5-cyfrowy numer części z przyrostkiem typu
// (E -- element elektryczny, P -- część kupowana), kody projektów zapamiętywane do ponownego
// wyboru, usuwanie rezerwacji tylko przez administratora.
[Collection("ePDM database")]
public class PartNumberTests
{
    private static object Body(string type, string project, string? number = null) => new
    {
        type,
        projectCode = project,
        name = "кронштейн",
        engineer = "Юрій Б.",
        date = "2026-11-01",
        note = (string?)null,
        number,
    };

    [Fact]
    public void Kod_czesci_to_piec_cyfr_z_przyrostkiem_typu()
    {
        Assert.Equal("01002", PartNumberEndpoints.PartCode(1002, "manufacturing"));
        Assert.Equal("01002E", PartNumberEndpoints.PartCode(1002, "electro"));
        Assert.Equal("00403P", PartNumberEndpoints.PartCode(403, "purchased"));
        Assert.Equal("99999", PartNumberEndpoints.FormatNumber(99999));
    }

    [Theory]
    [InlineData("BLB_1", true)]
    [InlineData("Q1-1", true)]
    [InlineData("БЛБ", false)]
    [InlineData("1AB", false)]
    [InlineData("A B", false)]
    public void Kod_projektu_tylko_lacinka(string code, bool valid) =>
        Assert.Equal(valid, PartNumberEndpoints.IsValidProjectCode(PartNumberEndpoints.NormalizeProjectCode(code)));

    [Fact]
    public async Task Rezerwacja_zapisuje_numer_i_kod_projektu()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync("admin", "admin");
        var project = "T" + Guid.NewGuid().ToString("N")[..8].ToUpperInvariant();

        var next = await client.GetFromJsonAsync<JsonElement>("/api/part-numbers/next");
        var preview = next.GetProperty("number").GetString()!;
        Assert.Matches("^[0-9]{5}$", preview);

        var response = await client.PostAsJsonAsync("/api/part-numbers", Body("electro", project.ToLowerInvariant(), preview));
        Assert.Equal(HttpStatusCode.Created, response.StatusCode);
        var created = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal(preview, created.GetProperty("number").GetString());
        Assert.Equal(preview + "E", created.GetProperty("partCode").GetString());
        Assert.Equal(project, created.GetProperty("projectCode").GetString());

        Assert.Contains(project, await client.GetFromJsonAsync<List<string>>("/api/part-numbers/projects") ?? []);
        var list = await client.GetFromJsonAsync<JsonElement>("/api/part-numbers");
        Assert.Contains(list.EnumerateArray(), r => r.GetProperty("partCode").GetString() == preview + "E");

        // Ten sam numer z inną literą nie może powstać -- serwer daje inny, wolny numer.
        var second = await client.PostAsJsonAsync("/api/part-numbers", Body("manufacturing", project, preview));
        Assert.Equal(HttpStatusCode.Created, second.StatusCode);
        var secondBody = await second.Content.ReadFromJsonAsync<JsonElement>();
        Assert.NotEqual(preview, secondBody.GetProperty("number").GetString());
    }

    [Theory]
    [InlineData("", "BLB_1")]
    [InlineData("electro", "БЛБ")]
    [InlineData("electro", "")]
    public async Task Niepoprawne_dane_sa_odrzucane(string type, string project)
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var client = factory.CreateClient();
        await client.LoginAsync("admin", "admin");

        var response = await client.PostAsJsonAsync("/api/part-numbers", Body(type, project));
        Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
    }

    [Fact]
    public async Task Tylko_administrator_usuwa_rezerwacje()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var admin = factory.CreateClient();
        await admin.LoginAsync("admin", "admin");
        var username = "pn" + Guid.NewGuid().ToString("N")[..8];
        await admin.CreateUserAsync(username, "Haslo-123456");
        using var user = factory.CreateClient();
        await user.LoginAsync(username, "Haslo-123456");

        var response = await user.PostAsJsonAsync("/api/part-numbers", Body("purchased", "PN"));
        Assert.Equal(HttpStatusCode.Created, response.StatusCode);
        var id = (await response.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("id").GetInt32();

        Assert.Equal(HttpStatusCode.Forbidden, (await user.DeleteAsync($"/api/part-numbers/{id}")).StatusCode);
        (await admin.DeleteAsync($"/api/part-numbers/{id}")).EnsureSuccessStatusCode();
        Assert.Equal(HttpStatusCode.NotFound, (await admin.DeleteAsync($"/api/part-numbers/{id}")).StatusCode);
    }
}
