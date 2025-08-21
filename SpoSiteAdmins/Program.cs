using Microsoft.SharePoint.Client;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using System;
using System.Security;
using System.Threading.Tasks;

namespace SpoSiteAdmins {
    class Program {
        static async Task Main(string[] args)
        {

            // Setup config file for the project
            var configuration = new ConfigurationBuilder()
                .AddJsonFile("appsettings.json", optional: false)
                .Build();

            // Setup dependency injection
            var services = new ServiceCollection()
                .AddLogging(builder => builder.AddConsole())
                .AddSingleton<IConfiguration>(configuration)
                .AddSingleton<SPOService>()
                .BuildServiceProvider();

            var logger = services.GetRequiredService<ILogger<Program>>();
            var spoService = services.GetRequiredService<SPOService>();

            try
            {
                logger.LogInformation("Starting SPO Admin Tool....");

                // Get the site Admin
                await spoService.GetSiteAdminInfoAsync();

                logger.LogInformation("SPO Admin Tool completed successfully");
            }
            catch (Exception ex)
            {
                logger.LogError(ex, "An error occurred while getting the site admin info");
            }
        }
    }
}