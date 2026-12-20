// Fixture: names that look like EWS but are not (must produce zero sites).
namespace Contoso.Mail
{
    public class ExchangeService { public void FindItems(string q) { } }
    public class Job { public void Run() { new ExchangeService().FindItems("x"); } }
}
