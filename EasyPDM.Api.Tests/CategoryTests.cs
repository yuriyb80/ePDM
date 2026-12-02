using System.Net;
using System.Net.Http.Json;
using System.Text.Json;

namespace EasyPDM.Api.Tests;

// ePDM: класифікатор категорій (міграція 084) і поле properties.category картки елемента.
[Collection("ePDM database")]
public class CategoryTests
{
    private static async Task<JsonElement> ItemAsync(HttpClient client, Guid id) =>
        await client.GetFromJsonAsync<JsonElement>($"/api/items/{id}");

    [Fact]
    public async Task Catalog_lists_the_seeded_categories_in_order()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var admin = factory.CreateClient();
        await admin.LoginAsync("admin", "admin");

        var list = (await admin.GetFromJsonAsync<JsonElement>("/api/item-categories")).EnumerateArray()
            .Select(c => c.GetProperty("code").GetString()).ToList();
        Assert.Equal("MET", list[0]);
        Assert.Contains("3D_pnt", list);
        Assert.Contains("PRD", list);
    }

    [Fact]
    public async Task Category_is_stored_as_the_catalog_code_and_unknown_is_refused()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var admin = factory.CreateClient();
        await admin.LoginAsync("admin", "admin");
        var projectId = await admin.CreateProjectAsync($"Kategorie {Guid.NewGuid()}");
        var part = await admin.CreateNodeAsync(projectId, "Kronshtein", "part");

        (await admin.PatchAsJsonAsync($"/api/items/{part}/properties", new { category = " met " })).EnsureSuccessStatusCode();
        Assert.Equal("MET", (await ItemAsync(admin, part)).GetProperty("properties").GetProperty("category").GetString());

        var unknown = await admin.PatchAsJsonAsync($"/api/items/{part}/properties", new { category = "XYZ" });
        Assert.Equal(HttpStatusCode.BadRequest, unknown.StatusCode);
        Assert.Equal("MET", (await ItemAsync(admin, part)).GetProperty("properties").GetProperty("category").GetString());

        (await admin.PatchAsJsonAsync($"/api/items/{part}/properties", new { category = "" })).EnsureSuccessStatusCode();
        Assert.Equal("", (await ItemAsync(admin, part)).GetProperty("properties").GetProperty("category").GetString());
    }

    [Fact]
    public async Task Price_keys_are_no_longer_written()
    {
        await using var factory = new EasyPDMWebApplicationFactory();
        using var admin = factory.CreateClient();
        await admin.LoginAsync("admin", "admin");
        var projectId = await admin.CreateProjectAsync($"Cena {Guid.NewGuid()}");
        var part = await admin.CreateNodeAsync(projectId, "Vtulka", "part");

        (await admin.PatchAsJsonAsync($"/api/items/{part}/properties", new { price = "12.5", currency = "EUR", notes = "x" })).EnsureSuccessStatusCode();
        var props = (await ItemAsync(admin, part)).GetProperty("properties");
        Assert.False(props.TryGetProperty("price", out _));
        Assert.False(props.TryGetProperty("currency", out _));
        Assert.Equal("x", props.GetProperty("notes").GetString());
    }
}
