using System.Text;
using ExcelController.Ipc;
using Xunit;

namespace ExcelController.Ipc.Tests;

public class MessageFramingTests
{
    private static MemoryStream Framed(params string[] bodies)
    {
        var stream = new MemoryStream();
        foreach (var body in bodies)
        {
            var payload = Encoding.UTF8.GetBytes(body);
            var header = Encoding.ASCII.GetBytes($"Content-Length: {payload.Length}\r\n\r\n");
            stream.Write(header, 0, header.Length);
            stream.Write(payload, 0, payload.Length);
        }
        stream.Position = 0;
        return stream;
    }

    [Fact]
    public async Task ContentLengthCountsUtf8BytesNotCharacters()
    {
        var stream = new MemoryStream();

        await MessageFraming.WriteAsync(stream, "{\"ket_qua\":\"Đã ghi 5 size\"}");

        var written = Encoding.UTF8.GetString(stream.ToArray());
        var separator = written.IndexOf("\r\n\r\n", StringComparison.Ordinal);
        var declared = int.Parse(written[..separator].Split(": ")[1]);
        var bodyBytes = Encoding.UTF8.GetByteCount(written[(separator + 4)..]);
        Assert.Equal(declared, bodyBytes);
    }

    [Fact]
    public async Task ReadsExactlyOneMessageLeavingTheNextIntact()
    {
        var stream = Framed("{\"id\":1}", "{\"id\":2}");

        var first = await MessageFraming.ReadAsync(stream, CancellationToken.None);
        var second = await MessageFraming.ReadAsync(stream, CancellationToken.None);

        Assert.Equal("{\"id\":1}", first);
        Assert.Equal("{\"id\":2}", second);
    }

    [Fact]
    public async Task ReadsAMessageWhoseBodyArrivesInPieces()
    {
        var body = "{\"ket_qua\":\"Đã ghi 5 size\"}";
        var payload = Encoding.UTF8.GetBytes(body);
        var header = Encoding.ASCII.GetBytes($"Content-Length: {payload.Length}\r\n\r\n");
        var stream = new DripStream(header.Concat(payload).ToArray(), chunkSize: 3);

        var message = await MessageFraming.ReadAsync(stream, CancellationToken.None);

        Assert.Equal(body, message);
    }

    [Fact]
    public async Task ReturnsNullWhenTheStreamCloses()
    {
        var message = await MessageFraming.ReadAsync(new MemoryStream(), CancellationToken.None);

        Assert.Null(message);
    }

    [Fact]
    public async Task ReturnsNullWhenTheStreamClosesMidHeader()
    {
        var stream = new MemoryStream(Encoding.ASCII.GetBytes("Content-Length: 8\r\n"));

        var message = await MessageFraming.ReadAsync(stream, CancellationToken.None);

        Assert.Null(message);
    }

    [Fact]
    public async Task ReturnsNullWhenTheBodyIsCutShort()
    {
        var stream = new MemoryStream(Encoding.ASCII.GetBytes("Content-Length: 20\r\n\r\n{\"id\":1}"));

        var message = await MessageFraming.ReadAsync(stream, CancellationToken.None);

        Assert.Null(message);
    }

    [Fact]
    public async Task ARoundTripSurvivesVietnameseText()
    {
        var body = "{\"loi\":\"Chưa đọc được layout thùng của sheet này\"}";
        var stream = new MemoryStream();
        await MessageFraming.WriteAsync(stream, body);
        stream.Position = 0;

        var message = await MessageFraming.ReadAsync(stream, CancellationToken.None);

        Assert.Equal(body, message);
    }

    private sealed class DripStream : Stream
    {
        private readonly byte[] _data;
        private readonly int _chunkSize;
        private int _position;

        public DripStream(byte[] data, int chunkSize)
        {
            _data = data;
            _chunkSize = chunkSize;
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            var remaining = _data.Length - _position;
            if (remaining <= 0) return 0;
            var take = Math.Min(Math.Min(count, _chunkSize), remaining);
            Array.Copy(_data, _position, buffer, offset, take);
            _position += take;
            return take;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => _data.Length;
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
