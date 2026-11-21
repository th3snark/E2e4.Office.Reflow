using System.Net;
using System.Text.Json;

using Azure;
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>
/// Keeps jobs in a blob container: <c>{id}/input</c>, <c>{id}/status.json</c> and <c>{id}/result</c>. The function app's own storage
/// account is used, so nothing else needs creating or granting.
/// </summary>
public sealed class BlobJobStore : IJobStore
{
    private const string StatusName = "status.json";
    private const string InputName = "input";
    private const string ResultName = "result";

    private readonly BlobContainerClient _container;
    private volatile bool _created;

    public BlobJobStore(BlobContainerClient container)
    {
        ArgumentNullException.ThrowIfNull(container);
        _container = container;
    }

    public async Task CreateAsync(JobStatus status, byte[] input, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(status);
        await EnsureContainerAsync(cancellationToken).ConfigureAwait(false);
        await Blob(status.Id, InputName).UploadAsync(BinaryData.FromBytes(input), overwrite: true, cancellationToken).ConfigureAwait(false);
        await SetStatusAsync(status, cancellationToken).ConfigureAwait(false);
    }

    public async Task<JobStatus?> GetStatusAsync(string id, CancellationToken cancellationToken)
    {
        try
        {
            BlobDownloadResult download = await Blob(id, StatusName).DownloadContentAsync(cancellationToken).ConfigureAwait(false);
            return download.Content.ToObjectFromJson<JobStatus>(JobJson.Options);
        }
        catch (RequestFailedException e) when (e.Status == (int)HttpStatusCode.NotFound)
        {
            return null;
        }
    }

    public async Task SetStatusAsync(JobStatus status, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(status);
        BinaryData json = BinaryData.FromBytes(JsonSerializer.SerializeToUtf8Bytes(status, JobJson.Options));
        await Blob(status.Id, StatusName).UploadAsync(json, overwrite: true, cancellationToken).ConfigureAwait(false);
    }

    public async Task<byte[]> ReadInputAsync(string id, CancellationToken cancellationToken)
    {
        BlobDownloadResult download = await Blob(id, InputName).DownloadContentAsync(cancellationToken).ConfigureAwait(false);
        return download.Content.ToArray();
    }

    public async Task WriteResultAsync(string id, byte[] result, CancellationToken cancellationToken)
    {
        await Blob(id, ResultName).UploadAsync(BinaryData.FromBytes(result), overwrite: true, cancellationToken).ConfigureAwait(false);
    }

    public async Task<Stream?> OpenResultAsync(string id, CancellationToken cancellationToken)
    {
        try
        {
            return await Blob(id, ResultName).OpenReadAsync(cancellationToken: cancellationToken).ConfigureAwait(false);
        }
        catch (RequestFailedException e) when (e.Status == (int)HttpStatusCode.NotFound)
        {
            return null;
        }
    }

    public async Task<int> DeleteOlderThanAsync(DateTimeOffset cutoff, CancellationToken cancellationToken)
    {
        await EnsureContainerAsync(cancellationToken).ConfigureAwait(false);

        //The status is written last, so a job is as old as its status blob. A job whose status was never written (its creation failed
        //part-way) is judged by its other blobs.
        Dictionary<string, DateTimeOffset> newest = new(StringComparer.Ordinal);
        List<string> names = [];
        await foreach (BlobItem blob in _container.GetBlobsAsync(cancellationToken: cancellationToken).ConfigureAwait(false))
        {
            int slash = blob.Name.IndexOf('/', StringComparison.Ordinal);
            if (slash <= 0)
            {
                continue;
            }
            string id = blob.Name[..slash];
            DateTimeOffset modified = blob.Properties.LastModified ?? DateTimeOffset.MinValue;
            newest[id] = newest.TryGetValue(id, out DateTimeOffset seen) && seen > modified ? seen : modified;
            names.Add(blob.Name);
        }

        HashSet<string> stale = [.. newest.Where(job => job.Value < cutoff).Select(job => job.Key)];
        foreach (string name in names.Where(name => stale.Contains(name[..name.IndexOf('/', StringComparison.Ordinal)])))
        {
            await _container.DeleteBlobIfExistsAsync(name, cancellationToken: cancellationToken).ConfigureAwait(false);
        }
        return stale.Count;
    }

    private BlobClient Blob(string id, string name)
    {
        return _container.GetBlobClient(id + "/" + name);
    }

    private async Task EnsureContainerAsync(CancellationToken cancellationToken)
    {
        if (!_created)
        {
            await _container.CreateIfNotExistsAsync(cancellationToken: cancellationToken).ConfigureAwait(false);
            _created = true;
        }
    }
}
