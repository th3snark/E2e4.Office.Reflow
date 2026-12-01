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

    /// <summary>Creates an exception for a failed Graph request, with the error code from Graph's answer.</summary>
    public ReflowException(string message, HttpStatusCode statusCode, string? graphErrorCode)
        : base(message)
    {
        StatusCode = statusCode;
        GraphErrorCode = graphErrorCode;
    }

    /// <summary>The HTTP status Graph returned, when the failure came from Graph.</summary>
    public HttpStatusCode? StatusCode { get; }

    /// <summary>
    /// The <c>error.code</c> of Graph's answer (such as <c>itemNotFound</c> or <c>accessDenied</c>), when the failure came from Graph
    /// and the answer had one. Unlike <see cref="Exception.Message"/>, which quotes Graph's answer, it holds no request ids or paths.
    /// </summary>
    public string? GraphErrorCode { get; }
}
