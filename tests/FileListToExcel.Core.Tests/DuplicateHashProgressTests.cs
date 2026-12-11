using System.Diagnostics;
using System.Security.Cryptography;
using FileListToExcel.Core;
using Xunit;

namespace FileListToExcel.Core.Tests;

public sealed class DuplicateHashProgressTests : IDisposable
{
    private readonly string directory = Path.Combine(Path.GetTempPath(), "FileListToExcel.HashProgress", Guid.NewGuid().ToString("N"));
    public DuplicateHashProgressTests() => Directory.CreateDirectory(directory);
    public void Dispose() => Directory.Delete(directory, true);
    private string Source(string name, long length)
    {
        string path = Path.Combine(directory, name);
        using var file = File.Create(path);
        file.SetLength(length);
        return path;
    }

    [Fact]
    public async Task ReaderReportsThrottledActualBytesAndFinalVerifiedLength()
    {
        const long length = 9L * FileContentHasher.StreamBufferSize + 123;
        var source = Source("긴 이름 & file.bin", length);
        var samples = new List<long>();
        var time = Stopwatch.StartNew();
        var hash = await new FileContentHasher().FullAsync(source, CancellationToken.None, (read, total) =>
        {
            Assert.Equal(length, total);
            samples.Add(read);
        });
        time.Stop();
        Assert.Equal(0L, samples[0]);
        Assert.InRange(samples[1], 1, length - 1);
        Assert.Equal(length, samples[^1]);
        Assert.True(samples.SequenceEqual(samples.Distinct().Order()));
        // Start, first data and EOF are immediate. Other notifications are at most five per second.
        Assert.InRange(samples.Count, 3, 3 + (int)(time.ElapsedMilliseconds / 200));
        Assert.Equal(length, hash.BytesRead);
        using var input = File.OpenRead(source);
        Assert.Equal(Convert.ToHexString(SHA256.HashData(input)), hash.Hash);
    }

    [Fact]
    public async Task TwoReadersKeepSeparateProgressAndWarmCacheReportsNoReads()
    {
        const long length = 2L * FileContentHasher.StreamBufferSize + 1;
        string first = Source("첫 번째", length), second = Source("두 번째", length);
        var entries = new FileScanner().Enumerate(new([first, second], ScanMode.SelectedItems))
            .Select(item => item.Entry!).ToArray();
        using var cache = new SqliteHashCache(Path.Combine(directory, "cache.sqlite"));
        using var hasher = new SynchronizedHasher();
        var detector = new DuplicateDetector(cache, hasher);
        var snapshots = new Observer();
        var result = await detector.DetectAsync(entries, progress: snapshots);
        Assert.Single(result.Groups);
        Assert.Contains(snapshots.Values, p => p.ActiveFullReads.Count == 2 && p.ActiveFullReads.All(f => f.BytesRead > 0 && f.BytesRead < length));
        foreach (string path in new[] { first, second })
        {
            var samples = snapshots.Values.SelectMany(p => p.ActiveFullReads.Where(f => f.Path == path)).ToArray();
            Assert.All(samples, f => Assert.Equal(length, f.TotalBytes));
            Assert.Equal(0L, samples[0].BytesRead);
            Assert.Equal(length, samples[^1].BytesRead);
            Assert.True(samples.Select(f => f.BytesRead).SequenceEqual(samples.Select(f => f.BytesRead).Order()));
        }
        Assert.Empty(snapshots.Values[^1].ActiveFullReads);
        Assert.Equal(2, result.Stats.FullHashCount);
        Assert.Equal(2, result.Stats.QuickHashCount);
        Assert.Equal(2 * length + 6L * FileContentHasher.QuickBlockSize, result.Stats.BytesRead);
        snapshots.Values.Clear();
        var warm = await detector.DetectAsync(entries, progress: snapshots);
        Assert.Single(warm.Groups);
        Assert.All(snapshots.Values, report => Assert.Empty(report.ActiveFullReads));
        Assert.Equal(2, warm.Stats.CacheHitCount);
        Assert.Equal(0, warm.Stats.FullHashCount);
        Assert.Equal(0, warm.Stats.BytesRead);
    }

    [Fact]
    public async Task CancelAtFirstPartialReadDoesNotReportCompletionAndReleasesHandle()
    {
        const long length = 3L * FileContentHasher.StreamBufferSize;
        var source = Source("취소", length);
        long last = 0;
        using var cancellation = new CancellationTokenSource();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            new FileContentHasher().FullAsync(source, cancellation.Token, (current, total) =>
            {
                last = current;
                if (current > 0 && current < total) cancellation.Cancel();
            }));
        Assert.InRange(last, 1, length - 1);
        using var exclusive = new FileStream(source, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Assert.Equal(length, exclusive.Length);
    }

    private sealed class Observer : IProgress<DuplicateProgress>
    {
        public List<DuplicateProgress> Values { get; } = [];
        public void Report(DuplicateProgress value) => Values.Add(value);
    }

    private sealed class SynchronizedHasher : IFileContentHasher, IDisposable
    {
        private readonly Barrier both = new(2);
        private readonly FileContentHasher inner = new();
        public void Dispose() => both.Dispose();
        public Task<ContentHash> QuickAsync(string path, long size, CancellationToken token) => inner.QuickAsync(path, size, token);
        public Task<ContentHash> FullAsync(string path, CancellationToken token) => inner.FullAsync(path, token);
        public Task<ContentHash> FullAsync(string path, CancellationToken token, Action<long, long> reportRead)
        {
            bool waited = false;
            return inner.FullAsync(path, token, (read, total) =>
            {
                reportRead(read, total);
                if (waited || read == 0 || read == total) return;
                waited = true;
                if (!both.SignalAndWait(TimeSpan.FromSeconds(30), token)) throw new TimeoutException();
            });
        }
    }
}
