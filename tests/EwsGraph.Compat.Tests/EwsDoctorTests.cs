using EwsDoctor;

namespace EwsGraph.Compat.Tests;

public class EwsDoctorTests
{
    private static List<Site> Scan(string fixture) =>
        new Scanner(new ShimSurface(typeof(GraphCompatOptions).Assembly)).Scan(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture));

    [Fact]
    public void Classifies_a_legacy_mail_job()
    {
        var sites = Scan("legacy");
        Assert.Contains(sites, s => s.Member == "WebCredentials..ctor" && s.Status == SiteStatus.Setup);
        Assert.Contains(sites, s => s.Member == "ExchangeServiceBase.Credentials" && s.Status == SiteStatus.Setup);
        Assert.Contains(sites, s => s.Member == "ExchangeService.FindItems" && s.Status == SiteStatus.Refused && s.Note!.Contains("AQS"));
        Assert.Contains(sites, s => s.Member == "ExchangeService.FindItems" && s.Status == SiteStatus.Supported && s.Op == "FindItem");
        Assert.Contains(sites, s => s.Member == "ExchangeService.ResolveName" && s.Status == SiteStatus.Missing && s.Op == "ResolveNames");
        Assert.Contains(sites, s => s.Member == "Item.Update" && s.Status == SiteStatus.Supported);
        Assert.Contains(sites, s => s.Member == "EmailMessage.IsRead" && s.Status == SiteStatus.Supported);
    }

    [Fact]
    public void Lookalike_types_outside_the_EWS_namespace_are_ignored()
    {
        Assert.Empty(Scan("lookalike"));
    }

    [Fact]
    public void Coverage_excludes_setup_lines()
    {
        var r = Report.Build("x", Scan("legacy"));
        Assert.Equal(r.Summary.Sites - r.Summary.Setup, r.Summary.Supported + r.Summary.Differs + r.Summary.Refused + r.Summary.Missing);
        Assert.True(r.Summary.CoveragePercent < 100);
    }
}

public class LexicalScannerTests
{
    [Fact]
    public void Finds_ews_javascript_api_calls()
    {
        var sites = LexicalScanner.Scan(Path.Combine(AppContext.BaseDirectory, "Fixtures", "node"));
        Assert.Contains(sites, s => s.Member == "new ExchangeService");
        Assert.Contains(sites, s => s.Member == "FindItems");
        Assert.Contains(sites, s => s.Member == "Load");
        Assert.All(sites, s => Assert.Equal("node", s.Kind));
    }

    [Fact]
    public void Ignores_csharp_that_uses_the_managed_api()
    {
        Assert.Empty(LexicalScanner.Scan(Path.Combine(AppContext.BaseDirectory, "Fixtures", "legacy")));
    }
}
