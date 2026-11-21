using System.Text.Json;
using System.Text.Json.Serialization;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>What a job does.</summary>
public enum JobOperation
{
    /// <summary>Converts to PDF. A Word document is reflowed first, so its body fields are right in the PDF.</summary>
    Pdf,

    /// <summary>Reflows a Word document: fills in its TOC, PAGEREF and body PAGE/NUMPAGES results.</summary>
    Docx,

    /// <summary>Recalculates every formula in an Excel workbook.</summary>
    Recalc,
}

/// <summary>Where a job is.</summary>
public enum JobState
{
    /// <summary>Waiting in the queue, or waiting to be tried again.</summary>
    Queued,

    /// <summary>Being worked on.</summary>
    Running,

    /// <summary>Finished; the result can be downloaded.</summary>
    Succeeded,

    /// <summary>Given up on; <see cref="JobStatus.Error"/> says why.</summary>
    Failed,
}

/// <summary>A job's status, as stored and as returned by <c>GET /api/jobs/{id}</c>.</summary>
public sealed record JobStatus
{
    public required string Id { get; init; }

    public required JobOperation Operation { get; init; }

    /// <summary>The name of the file that was sent.</summary>
    public required string FileName { get; init; }

    /// <summary>The name to save the result under.</summary>
    public required string ResultFileName { get; init; }

    public JobState State { get; init; }

    public DateTimeOffset Created { get; init; }

    public DateTimeOffset Updated { get; init; }

    /// <summary>How many times the job has been tried.</summary>
    public int Attempts { get; init; }

    /// <summary>Why the job failed, or why the last attempt did when it is to be tried again.</summary>
    public string? Error { get; init; }

    /// <summary>For a reflow: how many PDF conversions it took.</summary>
    public int? Conversions { get; init; }

    /// <summary>For a reflow: false if the page numbers were still changing after the last pass.</summary>
    public bool? Stable { get; init; }

    /// <summary>For a reflow: what could not be filled in, or may not match Word.</summary>
    public IReadOnlyList<string> Warnings { get; init; } = [];
}

/// <summary>The message the queue carries for each job: only its id, since the input is in blob storage.</summary>
public sealed record JobMessage(string Id);

/// <summary>The JSON form of statuses, in storage and over HTTP: camelCase, with enums as camelCase strings.</summary>
public static class JobJson
{
    public static JsonSerializerOptions Options { get; } = new(JsonSerializerDefaults.Web)
    {
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase) },
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    };
}
