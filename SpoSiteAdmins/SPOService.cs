using System;
using System.Linq;
using System.Threading.Tasks;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using CSOM = Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client;
using Microsoft.Identity.Client;

namespace SpoSiteAdmins
{
    class SPOService
    {
        private readonly IConfiguration _configuration;
        private readonly ILogger<SPOService> _logger;

        public SPOService(IConfiguration configuration, ILogger<SPOService> logger)
        {
            _configuration = configuration;
            _logger = logger;
        }

        public async Task GetSiteAdminInfoAsync()
        {
            try
            {
                var clientId = _configuration["SharePoint:ClientId"];
                var siteUrl  = _configuration["SharePoint:SiteUrl"];
                var tenantId = _configuration["SharePoint:TenantId"];
                var thumbprint = _configuration["SharePoint:CertThumbprint"]?
                    .Replace(" ", "", StringComparison.OrdinalIgnoreCase);

                // Load cert from CurrentUser\My by thumbprint
                X509Certificate2 cert;
                using (var store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
                {
                    store.Open(OpenFlags.ReadOnly);
                    var matches = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, validOnly: false);
                    if (matches.Count == 0)
                        throw new InvalidOperationException($"Certificate with thumbprint {thumbprint} not found in CurrentUser\\My.");
                    cert = matches[0];
                }

                // Acquire app-only token for SharePoint
                var authority = $"https://login.microsoftonline.com/{tenantId}";
                var resourceHost = new Uri(siteUrl).Host; // e.g., contoso.sharepoint.com
                var scopes = new[] { $"https://{resourceHost}/.default" };

                var app = ConfidentialClientApplicationBuilder.Create(clientId)
                    .WithCertificate(cert)
                    .WithAuthority(new Uri(authority))
                    .Build();

                var token = await app.AcquireTokenForClient(scopes).ExecuteAsync();

                // CSOM with bearer token
                using (var context = new ClientContext(siteUrl))
                {
                    context.ExecutingWebRequest += (sender, args) =>
                    {
                        args.WebRequestExecutor.RequestHeaders["Authorization"] = $"Bearer {token.AccessToken}";
                    };

                    Site site = context.Site;
                    UserCollection siteUsers = site.RootWeb.SiteUsers;

                    context.Load(siteUsers, users => users.Include(
                        u => u.Email,
                        u => u.IsSiteAdmin,
                        u => u.PrincipalType,
                        u => u.LoginName
                    ));

                    await context.ExecuteQueryAsync();

                    IEnumerable<string> siteAdmins = siteUsers
                        .Where(u => u.IsSiteAdmin && !string.IsNullOrEmpty(u.Email))
                        .Select(u => u.Email)
                        .ToList();

                    _logger.LogInformation("Site Admins email: {Emails}, Number of Admins {count}", string.Join(", ", siteAdmins), siteAdmins.Count());

                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error connecting to SharePoint: {Message}", ex.Message);
                throw;
            }
        }
    }
}