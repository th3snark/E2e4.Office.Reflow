using System.Globalization;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>What a job's status tells its caller about a failure.</summary>
/// <remarks>
/// A <see cref="ReflowException"/> of Reflow's own (a document that is too large, say) is something the caller can act on, so its message
/// is passed on. One from a Graph answer quotes that answer, which holds request ids and can hold paths in the host's drive, so the
/// caller gets only the status and Graph's error code; the full message goes to the logs with the exception.
/// </remarks>
public static class JobError
{
    /// <summary>The message for a job that failed unexpectedly.</summary>
    public const string Unexpected = "The job failed unexpectedly; the function app's logs have the details.";

    /// <summary>The message to store in the job's status for <paramref name="exception"/>.</summary>
    public static string ForCaller(Exception exception)
    {
        ArgumentNullException.ThrowIfNull(exception);
        if (exception is not ReflowException reflow)
        {
            return Unexpected;
        }
        if (reflow.StatusCode is not { } status)
        {
            return reflow.Message;
        }
        return string.Format(CultureInfo.InvariantCulture, "Microsoft Graph refused a step: {0}{1}. The function app's logs have the details.",
            (int)status, reflow.GraphErrorCode == null ? string.Empty : " " + reflow.GraphErrorCode);
    }
}
