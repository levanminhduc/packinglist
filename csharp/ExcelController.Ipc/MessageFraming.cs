using System.Text;

namespace ExcelController.Ipc;

public static class MessageFraming
{
    private const string ContentLengthPrefix = "Content-Length: ";
    private static readonly byte[] HeaderSeparator = "\r\n\r\n"u8.ToArray();

    public static async Task WriteAsync(
        Stream stream,
        string body,
        CancellationToken cancellationToken = default)
    {
        var payload = Encoding.UTF8.GetBytes(body);
        var header = Encoding.ASCII.GetBytes($"{ContentLengthPrefix}{payload.Length}\r\n\r\n");

        await stream.WriteAsync(header, cancellationToken).ConfigureAwait(false);
        await stream.WriteAsync(payload, cancellationToken).ConfigureAwait(false);
        await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
    }

    public static async Task<string?> ReadAsync(
        Stream stream,
        CancellationToken cancellationToken)
    {
        var header = await ReadHeaderAsync(stream, cancellationToken).ConfigureAwait(false);
        if (header is null) return null;

        var declared = header[ContentLengthPrefix.Length..];
        if (!int.TryParse(declared, out var length) || length < 0) return null;

        var body = new byte[length];
        var read = 0;
        while (read < length)
        {
            var taken = await stream
                .ReadAsync(body.AsMemory(read, length - read), cancellationToken)
                .ConfigureAwait(false);
            if (taken == 0) return null;
            read += taken;
        }

        return Encoding.UTF8.GetString(body);
    }

    private static async Task<string?> ReadHeaderAsync(
        Stream stream,
        CancellationToken cancellationToken)
    {
        var header = new List<byte>(64);
        var one = new byte[1];

        while (!EndsWithSeparator(header))
        {
            var taken = await stream.ReadAsync(one.AsMemory(0, 1), cancellationToken)
                .ConfigureAwait(false);
            if (taken == 0) return null;
            header.Add(one[0]);
        }

        return Encoding.ASCII.GetString(
            header.ToArray(), 0, header.Count - HeaderSeparator.Length);
    }

    private static bool EndsWithSeparator(List<byte> header)
    {
        if (header.Count < HeaderSeparator.Length) return false;
        for (var i = 0; i < HeaderSeparator.Length; i++)
        {
            if (header[header.Count - HeaderSeparator.Length + i] != HeaderSeparator[i])
            {
                return false;
            }
        }
        return true;
    }
}
