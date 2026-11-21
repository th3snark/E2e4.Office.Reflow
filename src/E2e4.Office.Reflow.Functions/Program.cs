using Azure.Core;
using Azure.Identity;
using Azure.Storage.Blobs;

using E2e4.Office.Reflow;
using E2e4.Office.Reflow.Functions;
using E2e4.Office.Reflow.Functions.Jobs;
using E2e4.Office.Reflow.Graph;

using Microsoft.Azure.Functions.Worker.Builder;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;

FunctionsApplicationBuilder builder = FunctionsApplication.CreateBuilder(args);
builder.ConfigureFunctionsWebApplication();

ReflowSettings settings = builder.Configuration.GetSection("Reflow").Get<ReflowSettings>() ?? new ReflowSettings();
GraphOptions graphOptions = new() { Drive = settings.Drive, JobFolder = settings.JobFolder };
TokenCredential graphCredential = Startup.CreateGraphCredential(settings);

builder.Services.AddSingleton(settings);
builder.Services.AddSingleton(TimeProvider.System);
builder.Services.AddSingleton(new HttpClient());
builder.Services.AddSingleton<IReflowService>(services => new GraphConverter(services.GetRequiredService<HttpClient>(), graphCredential, graphOptions));
builder.Services.AddSingleton(services => new ExcelRecalculator(services.GetRequiredService<HttpClient>(), graphCredential, graphOptions));
builder.Services.AddSingleton(services => new GraphJobCleaner(services.GetRequiredService<HttpClient>(), graphCredential, graphOptions));
builder.Services.AddSingleton<IReflowOperations, GraphReflowOperations>();
builder.Services.AddSingleton<IJobStore>(new BlobJobStore(Startup.CreateJobContainer(builder.Configuration)));
builder.Services.AddSingleton<JobRunner>();

await builder.Build().RunAsync();

internal static class Startup
{
    public const string JobContainerName = "reflow-jobs";

    /// <summary>
    /// The app's managed identity in Azure; on a developer's machine, a browser sign-in with the dev app registration when
    /// <see cref="ReflowSettings.DeveloperClientId"/> is set.
    /// </summary>
    public static TokenCredential CreateGraphCredential(ReflowSettings settings)
    {
        if (!string.IsNullOrWhiteSpace(settings.DeveloperClientId))
        {
            return new InteractiveBrowserCredential(new InteractiveBrowserCredentialOptions
            {
                ClientId = settings.DeveloperClientId,
                TenantId = settings.DeveloperTenantId,
                RedirectUri = new Uri("http://localhost"),
            });
        }
        return string.IsNullOrWhiteSpace(settings.ManagedIdentityClientId)
            ? new ManagedIdentityCredential(ManagedIdentityId.SystemAssigned)
            : new ManagedIdentityCredential(ManagedIdentityId.FromUserAssignedClientId(settings.ManagedIdentityClientId));
    }

    /// <summary>
    /// The job container in the app's own storage account, configured the way the Functions host is: a connection string in
    /// <c>AzureWebJobsStorage</c> (Azurite locally), or <c>AzureWebJobsStorage__blobServiceUri</c> or <c>__accountName</c> with a managed
    /// identity (<c>__clientId</c> for a user-assigned one).
    /// </summary>
    public static BlobContainerClient CreateJobContainer(IConfiguration configuration)
    {
        string? connectionString = configuration["AzureWebJobsStorage"];
        if (!string.IsNullOrWhiteSpace(connectionString))
        {
            return new BlobContainerClient(connectionString, JobContainerName);
        }

        string? serviceUri = configuration["AzureWebJobsStorage:blobServiceUri"];
        string? accountName = configuration["AzureWebJobsStorage:accountName"];
        if (string.IsNullOrWhiteSpace(serviceUri) && !string.IsNullOrWhiteSpace(accountName))
        {
            serviceUri = "https://" + accountName + ".blob.core.windows.net";
        }
        if (string.IsNullOrWhiteSpace(serviceUri))
        {
            throw new InvalidOperationException("AzureWebJobsStorage is not configured: set a connection string, or __blobServiceUri or __accountName.");
        }

        string? clientId = configuration["AzureWebJobsStorage:clientId"];
        ManagedIdentityCredential credential = string.IsNullOrWhiteSpace(clientId)
            ? new ManagedIdentityCredential(ManagedIdentityId.SystemAssigned)
            : new ManagedIdentityCredential(ManagedIdentityId.FromUserAssignedClientId(clientId));
        return new BlobServiceClient(new Uri(serviceUri), credential).GetBlobContainerClient(JobContainerName);
    }
}
