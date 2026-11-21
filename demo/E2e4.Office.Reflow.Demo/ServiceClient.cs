using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;

/// <summary>Sends jobs to the Functions host: submits the file, polls the status, downloads the result.</summary>
internal static class ServiceClient
{
    private static readonly TimeSpan PollInterval = TimeSpan.FromSeconds(2);
    private static readonly TimeSpan Timeout = TimeSpan.FromMinutes(15);

    //userToken gets a token for the API, sent with recalc jobs; null sends none.
    public static async Task<int> RunAsync(Uri service, string? key, Func<CancellationToken, Task<string>>? userToken, string input, string? docxOutput, string? pdfOutput, string? recalcOutput)
    {
        using HttpClient http = new() { BaseAddress = service };
        if (!string.IsNullOrWhiteSpace(key))
        {
            http.DefaultRequestHeaders.Add("x-functions-key", key);
        }

        byte[] file = await File.ReadAllBytesAsync(input);
        string fileName = Path.GetFileName(input);
        (string Operation, string? Output)[] jobs = [("recalc", recalcOutput), ("docx", docxOutput), ("pdf", pdfOutput)];
        foreach ((string operation, string? output) in jobs)
        {
            string? bearer = operation == "recalc" && userToken != null ? await userToken(CancellationToken.None) : null;
            if (output != null && !await RunJobAsync(http, operation, file, fileName, output, bearer))
            {
                return 1;
            }
        }
        return 0;
    }

    private static async Task<bool> RunJobAsync(HttpClient http, string operation, byte[] file, string fileName, string output, string? bearer)
    {
        using ByteArrayContent content = new(file);
        content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
        string submitPath = "jobs?operation=" + operation + "&fileName=" + Uri.EscapeDataString(fileName);
        using HttpRequestMessage submit = new(HttpMethod.Post, new Uri(submitPath, UriKind.Relative)) { Content = content };
        if (bearer != null)
        {
            submit.Headers.Authorization = new AuthenticationHeaderValue("Bearer", bearer);
        }
        using HttpResponseMessage submitted = await http.SendAsync(submit);
        if (submitted.StatusCode != HttpStatusCode.Accepted || submitted.Headers.Location == null)
        {
            Console.Error.WriteLine(string.Format(CultureInfo.InvariantCulture, "The service refused the {0} job: {1} {2}",
                operation, (int)submitted.StatusCode, await submitted.Content.ReadAsStringAsync()));
            return false;
        }

        Uri statusUri = submitted.Headers.Location;
        Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Submitted the {0} job: {1}", operation, statusUri));
        Stopwatch elapsed = Stopwatch.StartNew();
        while (true)
        {
            await Task.Delay(PollInterval);
            using JsonDocument status = JsonDocument.Parse(await http.GetStringAsync(statusUri));
            string state = status.RootElement.GetProperty("state").GetString() ?? string.Empty;
            if (state == "succeeded")
            {
                byte[] result = await http.GetByteArrayAsync(new Uri(statusUri + "/result"));
                await File.WriteAllBytesAsync(output, result);
                Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Wrote {0} ({1:N0} bytes){2}.", output, result.Length, Details(status.RootElement)));
                if (status.RootElement.TryGetProperty("warnings", out JsonElement warnings))
                {
                    foreach (JsonElement warning in warnings.EnumerateArray())
                    {
                        Console.WriteLine("  Warning: " + warning.GetString());
                    }
                }
                return true;
            }
            if (state == "failed")
            {
                Console.Error.WriteLine("The " + operation + " job failed: " + status.RootElement.GetProperty("error").GetString());
                return false;
            }
            if (elapsed.Elapsed > Timeout)
            {
                Console.Error.WriteLine("Gave up waiting for the " + operation + " job; it is still " + state + ".");
                return false;
            }
        }
    }

    private static string Details(JsonElement status)
    {
        if (!status.TryGetProperty("conversions", out JsonElement conversions))
        {
            return string.Empty;
        }
        bool stable = !status.TryGetProperty("stable", out JsonElement value) || value.GetBoolean();
        return string.Format(CultureInfo.InvariantCulture, " after {0} conversion(s){1}", conversions.GetInt32(), stable ? string.Empty : "; the results were still changing");
    }
}
