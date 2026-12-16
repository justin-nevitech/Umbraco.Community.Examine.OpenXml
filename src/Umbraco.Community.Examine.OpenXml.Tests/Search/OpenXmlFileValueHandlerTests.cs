using Microsoft.Extensions.Logging;
using Moq;

namespace Umbraco.Community.Examine.OpenXml.Tests;

public class OpenXmlFileValueHandlerTests
{
    private readonly WordProcessingDocumentTextExtractor _wordExtractor = new();
    private readonly PresentationDocumentTextExtractor _presentationExtractor = new();
    private readonly SpreadsheetDocumentTextExtractor _spreadsheetExtractor = new();
    private readonly OpenXmlFileValueHandler _handler;

    public OpenXmlFileValueHandlerTests()
    {
        var factory = new OpenXmlTextExtractorFactory(_wordExtractor, _presentationExtractor, _spreadsheetExtractor);
        _handler = new OpenXmlFileValueHandler(factory, Mock.Of<ILogger<OpenXmlFileValueHandler>>());
    }

    [Theory]
    [InlineData(".docx")]
    [InlineData(".pptx")]
    [InlineData(".xlsx")]
    [InlineData(".DOCX")]
    [InlineData(".PptX")]
    [InlineData(".Xlsx")]
    public void CanHandle_SupportedExtension_ReturnsTrue(string extension)
    {
        Assert.True(_handler.CanHandle(extension));
    }

    [Theory]
    [InlineData(".doc")]
    [InlineData(".pdf")]
    [InlineData(".docm")]
    [InlineData("docx")]
    [InlineData("")]
    public void CanHandle_UnsupportedExtension_ReturnsFalse(string extension)
    {
        Assert.False(_handler.CanHandle(extension));
    }

    [Fact]
    public void CanHandle_Null_ReturnsFalse()
    {
        Assert.False(_handler.CanHandle(null!));
    }

    [Theory]
    [InlineData("test.docx")]
    [InlineData("test.pptx")]
    [InlineData("test.xlsx")]
    public async Task GetFileContentsAsync_SampleFile_MatchesExtractorOutput(string fileName)
    {
        var expected = ExtractDirectly(fileName);

        using var stream = TestHelper.GetTestFileStream(fileName);
        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.NotEmpty(result);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("test.docx")]
    [InlineData("test.pptx")]
    [InlineData("test.xlsx")]
    public async Task GetFileContentsAsync_NonSeekableStream_MatchesExtractorOutput(string fileName)
    {
        var expected = ExtractDirectly(fileName);

        using var stream = new NonSeekableStream(TestHelper.GetTestFileStream(fileName));
        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.NotEmpty(result);
        Assert.Equal(expected, result);
    }

    [Fact]
    public async Task GetFileContentsAsync_SeekableStreamOverSizeLimit_ReturnsEmpty()
    {
        using var stream = new FakeLengthStream(OpenXmlIndexConstants.MaxFileSize + 1);

        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.Equal(string.Empty, result);
        Assert.Equal(0, stream.BytesRead);
    }

    [Fact]
    public async Task GetFileContentsAsync_NonSeekableStreamOverSizeLimit_ReturnsEmpty()
    {
        using var stream = new NonSeekableStream(new ZeroStream(OpenXmlIndexConstants.MaxFileSize + 1));

        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public async Task GetFileContentsAsync_CorruptFile_ReturnsEmptyWithoutThrowing()
    {
        var bytes = new byte[4096];
        new Random(42).NextBytes(bytes);
        using var stream = new MemoryStream(bytes);

        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public async Task GetFileContentsAsync_EmptyStream_ReturnsEmptyWithoutThrowing()
    {
        using var stream = new MemoryStream();

        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public async Task GetFileContentsAsync_ZipWithoutContentTypes_ReturnsEmpty()
    {
        using var stream = new MemoryStream();
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
        {
            var entry = archive.CreateEntry("readme.txt");
            using var writer = new StreamWriter(entry.Open());
            writer.Write("not an office document");
        }
        stream.Position = 0;

        var result = await _handler.GetFileContentsAsync(stream, CancellationToken.None);

        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public async Task GetFileContentsAsync_CancelledToken_Throws()
    {
        using var stream = TestHelper.GetTestFileStream("test.docx");
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => _handler.GetFileContentsAsync(stream, cts.Token));
    }

    [Fact]
    public async Task GetFileContentsAsync_CancelledWhileBuffering_Throws()
    {
        using var cts = new CancellationTokenSource();
        using var stream = new NonSeekableStream(new ZeroStream(OpenXmlIndexConstants.MaxFileSize, afterFirstRead: cts.Cancel));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => _handler.GetFileContentsAsync(stream, cts.Token));
    }

    private string ExtractDirectly(string fileName)
    {
        using var stream = TestHelper.GetTestFileStream(fileName);

        return Path.GetExtension(fileName) switch
        {
            ".docx" => _wordExtractor.GetText(stream),
            ".pptx" => _presentationExtractor.GetText(stream),
            ".xlsx" => _spreadsheetExtractor.GetText(stream),
            _ => throw new NotSupportedException()
        };
    }

    /// <summary>Wraps a stream and hides its ability to seek, as a network or blob stream might.</summary>
    private sealed class NonSeekableStream : Stream
    {
        private readonly Stream _inner;

        public NonSeekableStream(Stream inner) => _inner = inner;

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
            => _inner.ReadAsync(buffer, cancellationToken);
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _inner.Dispose();
            }

            base.Dispose(disposing);
        }
    }

    /// <summary>Reports a length without holding the bytes, and records whether anything was read.</summary>
    private sealed class FakeLengthStream : Stream
    {
        private readonly long _length;

        public FakeLengthStream(long length) => _length = length;

        public long BytesRead { get; private set; }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position { get; set; }

        public override int Read(byte[] buffer, int offset, int count)
        {
            BytesRead += count;
            return 0;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => Position = offset;
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    /// <summary>Produces a fixed number of zero bytes without allocating them up front.</summary>
    private sealed class ZeroStream : Stream
    {
        private readonly Action? _afterFirstRead;
        private long _remaining;
        private bool _hasRead;

        public ZeroStream(long length, Action? afterFirstRead = null)
        {
            _remaining = length;
            _afterFirstRead = afterFirstRead;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            var read = (int)Math.Min(count, _remaining);
            Array.Clear(buffer, offset, read);
            _remaining -= read;

            if (!_hasRead)
            {
                _hasRead = true;
                _afterFirstRead?.Invoke();
            }

            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
