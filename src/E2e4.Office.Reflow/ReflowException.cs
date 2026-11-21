using System.Net;

namespace E2e4.Office.Reflow;

/// <summary>
/// A document could not be reflowed: it is too large, or Microsoft Graph refused or failed the request.
/// </summary>
public class ReflowException : Exception
{
    /// <summary>Creates an exception with no message.</summary>
    public ReflowException()
    {
    }

    /// <summary>Creates an exception with a message.</summary>
    public ReflowException(string message)
        : base(message)
    {
    }

    /// <summary>Creates an exception with a message and the exception that caused it.</summary>
    public ReflowException(string message, Exception innerException)
        : base(message, innerException)
    {
    }

    /// <summary>Creates an exception for a failed Graph request.</summary>
    public ReflowException(string message, HttpStatusCode statusCode)
        : base(message)
    {
        StatusCode = statusCode;
    }

    /// <summary>The HTTP status Graph returned, when the failure came from Graph.</summary>
    public HttpStatusCode? StatusCode { get; }
}
