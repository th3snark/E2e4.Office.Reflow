using E2e4.Office.Reflow.Functions;
using E2e4.Office.Reflow.Functions.Jobs;
using E2e4.Office.Reflow.Graph;

namespace E2e4.Office.Reflow.Test;

public sealed class JobRequestTest
{
    [Theory]
    [InlineData("pdf", "Report.docx", JobOperation.Pdf, "Report.pdf")]
    [InlineData("PDF", "slides.pptx", JobOperation.Pdf, "slides.pdf")]
    [InlineData("docx", "Report 1.docx", JobOperation.Docx, "Report 1.docx")]
    [InlineData("recalc", "Book.xlsm", JobOperation.Recalc, "Book.xlsm")]
    public void TryCreate_AcceptsAnOperationWithAFileItTakes(string operation, string fileName, JobOperation expected, string resultFileName)
    {
        Assert.Null(JobRequest.TryCreate(operation, fileName, out JobRequest? request));
        Assert.NotNull(request);
        Assert.Equal(expected, request.Operation);
        Assert.Equal(resultFileName, request.ResultFileName);
        Assert.Equal(expected == JobOperation.Recalc ? JobRequest.MaximumWorkbookSize : GraphConverter.MaximumDocumentSize, request.MaximumSize);
    }

    [Theory]
    [InlineData(null, "a.docx", 400)]
    [InlineData("print", "a.docx", 400)]
    [InlineData("1", "a.docx", 400)]
    [InlineData("pdf", null, 400)]
    [InlineData("pdf", "folder/a.docx", 400)]
    [InlineData("pdf", "..\\a.docx", 400)]
    [InlineData("pdf", "a?.docx", 400)]
    [InlineData("pdf", " a.docx", 400)]
    [InlineData("docx", "a.doc", 415)]
    [InlineData("recalc", "a.docx", 415)]
    [InlineData("pdf", "a.exe", 415)]
    [InlineData("pdf", "noextension", 415)]
    public void TryCreate_RefusesABadRequest(string? operation, string? fileName, int statusCode)
    {
        JobRequestError? error = JobRequest.TryCreate(operation, fileName, out JobRequest? request);

        Assert.Null(request);
        Assert.NotNull(error);
        Assert.Equal(statusCode, error.StatusCode);
    }

    [Theory]
    [InlineData("0123456789abcdef0123456789abcdef", true)]
    [InlineData("0123456789ABCDEF0123456789ABCDEF", false)]
    [InlineData("0123456789abcdef0123456789abcde", false)]
    [InlineData("../../../../../../../../status.js", false)]
    [InlineData(null, false)]
    public void IsJobId_AcceptsOnlyTheIdsTheApiHandsOut(string? id, bool expected)
    {
        Assert.Equal(expected, JobFunctions.IsJobId(id));
    }
}
