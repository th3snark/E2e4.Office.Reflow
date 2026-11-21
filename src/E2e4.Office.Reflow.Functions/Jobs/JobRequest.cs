using System.Buffers;
using System.Globalization;

using E2e4.Office.Reflow.Graph;

using Microsoft.AspNetCore.Http;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>A job request that has been checked: the operation, the file name and the largest body it may have.</summary>
public sealed record JobRequest(JobOperation Operation, string FileName, string ResultFileName, long MaximumSize)
{
    /// <summary>The largest workbook accepted for recalculation: Azure Functions caps HTTP request bodies at 100 MB.</summary>
    public const long MaximumWorkbookSize = 100L * 1024 * 1024;

    private static readonly string[] WordExtensions = [".docx", ".docm"];

    //What Graph converts to PDF without a reflow (from the driveItem: get content format documentation).
    private static readonly string[] OtherPdfExtensions = [".doc", ".dot", ".dotx", ".dotm", ".odt", ".rtf", ".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".odp", ".xls", ".xlsx", ".xlsm", ".ods", ".csv"];

    private static readonly string[] WorkbookExtensions = [".xlsx", ".xlsm"];

    //Characters OneDrive and SharePoint do not allow in a file name, as well as the path separators.
    private static readonly SearchValues<char> InvalidNameCharacters = SearchValues.Create("\"*:<>?/\\|");

    /// <summary>True if the file is reflowed (rather than converted as it is) by <see cref="JobOperation.Pdf"/>.</summary>
    public static bool IsWordDocument(string fileName)
    {
        return WordExtensions.Contains(Path.GetExtension(fileName), StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>Checks the <c>operation</c> and <c>fileName</c> of a request.</summary>
    /// <returns>Null when the request is acceptable, or the status code and message to answer with.</returns>
    public static JobRequestError? TryCreate(string? operation, string? fileName, out JobRequest? request)
    {
        request = null;
        if (!Enum.TryParse(operation, ignoreCase: true, out JobOperation parsed) || !Enum.IsDefined(parsed) || int.TryParse(operation, out _))
        {
            return new JobRequestError(StatusCodes.Status400BadRequest, "The operation query parameter must be pdf, docx or recalc.");
        }
        if (string.IsNullOrWhiteSpace(fileName) || fileName.Length > 200 || fileName.AsSpan().ContainsAny(InvalidNameCharacters)
            || fileName.Any(char.IsControl) || fileName.Trim() != fileName || fileName.EndsWith('.'))
        {
            return new JobRequestError(StatusCodes.Status400BadRequest,
                "The fileName query parameter must be a plain file name (no folders, at most 200 characters, none of \" * : < > ? / \\ |).");
        }

        string extension = Path.GetExtension(fileName);
        switch (parsed)
        {
            case JobOperation.Pdf when WordExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase)
                || OtherPdfExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase):
                request = new JobRequest(parsed, fileName, Path.ChangeExtension(fileName, ".pdf"), GraphConverter.MaximumDocumentSize);
                return null;
            case JobOperation.Docx when WordExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase):
                request = new JobRequest(parsed, fileName, fileName, GraphConverter.MaximumDocumentSize);
                return null;
            case JobOperation.Recalc when WorkbookExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase):
                request = new JobRequest(parsed, fileName, fileName, MaximumWorkbookSize);
                return null;
            default:
                return new JobRequestError(StatusCodes.Status415UnsupportedMediaType, string.Format(CultureInfo.InvariantCulture,
                    "The {0} operation does not take {1} files.", parsed.ToString().ToLowerInvariant(), extension.Length == 0 ? "extensionless" : extension));
        }
    }

    /// <summary>The message for a body over <see cref="MaximumSize"/>.</summary>
    public string TooLargeMessage()
    {
        return string.Format(CultureInfo.InvariantCulture, "The {0} operation takes files of up to {1:N0} bytes.", Operation.ToString().ToLowerInvariant(), MaximumSize);
    }
}

/// <summary>Why a request was refused: the HTTP status code and a message for the caller.</summary>
public sealed record JobRequestError(int StatusCode, string Message);
