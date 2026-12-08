/// <summary>
/// MTOM ([MS-FSSHTTP] 2.1, [XOP10]) for a client of the cell storage service, with no ASP.NET Core: a request framed as
/// Word frames it, which SharePoint wants, and an answer read by a multipart parser of its own.
/// </summary>
static class Mtom
{
    public const string XopNamespace = "http://www.w3.org/2004/08/xop/include";

    public static XName Include { get; } = XName.Get("Include", XopNamespace);

    /// <summary>
    /// The SOAPAction of a request to the cell storage service, quotes included, as Word sends it.
    /// </summary>
    public const string SoapAction = "\"http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest\"";

    /// <summary>
    /// The Content-ID of the envelope of a request, as Word names it.
    /// </summary>
    public const string StartId = "http://tempuri.org/xml/0";

    /// <summary>
    /// Reads an answer: the envelope, and its binary parts by Content-ID. A body that is not <c>multipart/related</c> is
    /// read as the envelope alone.
    /// </summary>
    /// <exception cref="InvalidDataException">The body is not an MTOM message, or its envelope is not XML.</exception>
    public static MtomMessage Read(ReadOnlyMemory<byte> body, string? contentType)
    {
        var (mediaType, parameters) = ParseContentType(contentType);
        if (!string.Equals(mediaType, "multipart/related", StringComparison.OrdinalIgnoreCase))
        {
            return new(LoadXml(body), new(StringComparer.OrdinalIgnoreCase));
        }

        if (!parameters.TryGetValue("boundary", out var boundary) ||
            boundary.Length == 0)
        {
            throw new InvalidDataException("An MTOM message without a boundary");
        }

        var parts = ReadParts(body, boundary);
        if (parts.Count == 0)
        {
            throw new InvalidDataException("An MTOM message without parts");
        }

        // the envelope is the part of the start parameter, or the first
        var root = parts[0];
        if (parameters.TryGetValue("start", out var start))
        {
            var id = NormalizeContentId(start);
            root = parts.FirstOrDefault(_ => string.Equals(_.ContentId, id, StringComparison.OrdinalIgnoreCase)) ?? root;
        }

        var binary = new Dictionary<string, ReadOnlyMemory<byte>>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in parts)
        {
            if (part != root &&
                part.ContentId != null)
            {
                binary.TryAdd(part.ContentId, part.Data);
            }
        }

        return new(LoadXml(root.Data), binary);
    }

    static XDocument LoadXml(ReadOnlyMemory<byte> data)
    {
        try
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            };
            using var stream = new MemoryStream(data.ToArray(), false);
            using var reader = XmlReader.Create(stream, settings);
            return XDocument.Load(reader);
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException($"Not a SOAP envelope: {exception.Message}", exception);
        }
    }

    /// <summary>
    /// A part of a multipart body: its Content-ID, without the angle brackets, and its data, decoded.
    /// </summary>
    internal sealed record Part(string? ContentId, string? ContentType, ReadOnlyMemory<byte> Data);

    /// <summary>
    /// The parts of a multipart body (RFC 2046 5.1.1): the first delimiter at the start or after a line break, a
    /// preamble before it ignored, header lines up to an empty line, and the data up to the line break before the next
    /// delimiter. Line breaks are CRLF, or LF alone.
    /// </summary>
    internal static List<Part> ReadParts(ReadOnlyMemory<byte> body, string boundary)
    {
        var dashes = Encoding.ASCII.GetBytes($"--{boundary}");
        var span = body.Span;
        var position = FirstDelimiter(span, dashes);
        if (position < 0)
        {
            throw new InvalidDataException($"No boundary {boundary} in the MTOM message");
        }

        var parts = new List<Part>();
        position += dashes.Length;
        while (true)
        {
            // the close delimiter
            if (span[position..].StartsWith("--"u8))
            {
                return parts;
            }

            position = SkipLine(span, position);
            var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            position = ReadHeaders(span, position, headers);
            var end = NextDelimiter(span, position, dashes, out var next);
            if (end < 0)
            {
                throw new InvalidDataException("An MTOM message that ends within a part");
            }

            headers.TryGetValue("Content-ID", out var contentId);
            headers.TryGetValue("Content-Type", out var contentType);
            headers.TryGetValue("Content-Transfer-Encoding", out var encoding);
            var data = body[position..end];
            if (string.Equals(encoding?.Trim(), "base64", StringComparison.OrdinalIgnoreCase))
            {
                data = Base64(data.Span);
            }

            parts.Add(new(contentId == null ? null : NormalizeContentId(contentId), contentType, data));
            position = next + dashes.Length;
            if (position > span.Length)
            {
                throw new InvalidDataException("An MTOM message that ends within a delimiter");
            }
        }
    }

    static byte[] Base64(ReadOnlySpan<byte> data)
    {
        try
        {
            return Convert.FromBase64String(Encoding.ASCII.GetString(data));
        }
        catch (FormatException exception)
        {
            throw new InvalidDataException("An MTOM part that is not base64", exception);
        }
    }

    /// <summary>
    /// The offset of the first delimiter: at the start of the body, or after a line break.
    /// </summary>
    static int FirstDelimiter(ReadOnlySpan<byte> span, byte[] dashes)
    {
        var from = 0;
        while (from <= span.Length - dashes.Length)
        {
            var index = span[from..].IndexOf(dashes);
            if (index < 0)
            {
                return -1;
            }

            var at = from + index;
            if ((at == 0 || span[at - 1] == (byte) '\n') &&
                EndsDelimiter(span, at + dashes.Length))
            {
                return at;
            }

            from = at + 1;
        }

        return -1;
    }

    /// <summary>
    /// Whether the dashes and boundary end at the offset: what follows a delimiter is its close (<c>--</c>), transport
    /// padding, or the line break, not more of a longer boundary.
    /// </summary>
    static bool EndsDelimiter(ReadOnlySpan<byte> span, int offset) =>
        offset >= span.Length ||
        span[offset] is (byte) '-' or (byte) '\r' or (byte) '\n' or (byte) ' ' or (byte) '\t';

    /// <summary>
    /// The end of the data of a part, before the line break of the next delimiter, and in <paramref name="next"/> the
    /// offset of the delimiter's dashes; -1 when there is none.
    /// </summary>
    static int NextDelimiter(ReadOnlySpan<byte> span, int start, byte[] dashes, out int next)
    {
        var from = start;
        while (from <= span.Length - dashes.Length)
        {
            var index = span[from..].IndexOf(dashes);
            if (index < 0)
            {
                break;
            }

            var at = from + index;
            if (at > 0 &&
                span[at - 1] == (byte) '\n' &&
                EndsDelimiter(span, at + dashes.Length))
            {
                next = at;
                var end = at - 1;
                if (at > 1 &&
                    span[at - 2] == (byte) '\r')
                {
                    end = at - 2;
                }

                // an empty part whose delimiter has no line break of its own
                return Math.Max(end, start);
            }

            from = at + 1;
        }

        next = -1;
        return -1;
    }

    /// <summary>
    /// The offset after the line break that ends the line at <paramref name="position"/>: the transport padding after a
    /// delimiter.
    /// </summary>
    static int SkipLine(ReadOnlySpan<byte> span, int position)
    {
        var index = span[position..].IndexOf((byte) '\n');
        if (index < 0)
        {
            throw new InvalidDataException("An MTOM message that ends after a delimiter");
        }

        return position + index + 1;
    }

    static int ReadHeaders(ReadOnlySpan<byte> span, int position, Dictionary<string, string> headers)
    {
        string? last = null;
        while (true)
        {
            var index = span[position..].IndexOf((byte) '\n');
            if (index < 0)
            {
                throw new InvalidDataException("An MTOM message that ends within the headers of a part");
            }

            var line = span.Slice(position, index);
            if (line.EndsWith("\r"u8))
            {
                line = line[..^1];
            }

            position += index + 1;
            if (line.IsEmpty)
            {
                return position;
            }

            var text = Encoding.UTF8.GetString(line);
            // a folded header goes on with the line before
            if (text[0] is ' ' or '\t' &&
                last != null)
            {
                headers[last] += $" {text.Trim()}";
                continue;
            }

            var colon = text.IndexOf(':');
            if (colon <= 0)
            {
                throw new InvalidDataException($"Not a header of an MTOM part: {text}");
            }

            last = text[..colon].Trim();
            headers[last] = text[(colon + 1)..].Trim();
        }
    }

    /// <summary>
    /// A Content-ID as in a part header (<c>&lt;id&gt;</c>), a start parameter, or an XOP reference (<c>cid:id</c>, URL
    /// encoded).
    /// </summary>
    public static string NormalizeContentId(string id)
    {
        var value = id.Trim();
        if (value.StartsWith("cid:", StringComparison.OrdinalIgnoreCase))
        {
            value = Uri.UnescapeDataString(value[4..]);
        }

        return value.Trim('<', '>');
    }

    /// <summary>
    /// The media type of a Content-Type, lower case, and its parameters, quoted values unquoted (RFC 9110 5.6.6).
    /// </summary>
    internal static (string? MediaType, Dictionary<string, string> Parameters) ParseContentType(string? contentType)
    {
        var parameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(contentType))
        {
            return (null, parameters);
        }

        var position = contentType.IndexOf(';');
        if (position < 0)
        {
            return (contentType.Trim().ToLowerInvariant(), parameters);
        }

        var mediaType = contentType[..position].Trim().ToLowerInvariant();
        while (position < contentType.Length)
        {
            // past the ';' and the spaces
            position++;
            while (position < contentType.Length &&
                   contentType[position] is ' ' or '\t' or ';')
            {
                position++;
            }

            var equals = contentType.IndexOf('=', position);
            if (equals < 0)
            {
                break;
            }

            var name = contentType[position..equals].Trim();
            position = equals + 1;
            string value;
            if (position < contentType.Length &&
                contentType[position] == '"')
            {
                var builder = new StringBuilder();
                position++;
                while (position < contentType.Length &&
                       contentType[position] != '"')
                {
                    if (contentType[position] == '\\' &&
                        position + 1 < contentType.Length)
                    {
                        position++;
                    }

                    builder.Append(contentType[position]);
                    position++;
                }

                value = builder.ToString();
                // past the closing quote, to the next ';'
                var semicolon = contentType.IndexOf(';', position);
                if (semicolon < 0)
                {
                    semicolon = contentType.Length;
                }

                position = semicolon;
            }
            else
            {
                var semicolon = contentType.IndexOf(';', position);
                if (semicolon < 0)
                {
                    semicolon = contentType.Length;
                }

                value = contentType[position..semicolon].Trim();
                position = semicolon;
            }

            if (name.Length > 0)
            {
                parameters.TryAdd(name, value);
            }
        }

        return (mediaType, parameters);
    }
}

/// <summary>
/// An MTOM request being written: the envelope, and the binary parts its <c>xop:Include</c> elements reference.
/// </summary>
sealed class MtomWriter
{
    List<(string Id, ReadOnlyMemory<byte> Data)> parts = [];

    /// <summary>
    /// The element that references the data, written as a binary part after the envelope, as Word writes the
    /// FSSHTTPB of a save.
    /// </summary>
    public XElement Include(ReadOnlyMemory<byte> data)
    {
        var id = $"http://tempuri.org/{parts.Count}";
        parts.Add((id, data));
        return new(
            Mtom.Include,
            new XAttribute("href", $"cid:{id}"),
            new XAttribute(XNamespace.Xmlns + "xop", Mtom.XopNamespace));
    }

    /// <summary>
    /// The body and its Content-Type, framed as Word frames them (src/sharepoint-lab/Compare-CellStorage.ps1): a line
    /// break before the first delimiter, without which SharePoint redirects to its error page (docs/fsshttp-notes.md),
    /// the envelope first, and <c>start</c> and <c>start-info</c> in the Content-Type.
    /// </summary>
    public MtomBody Write(XElement envelope, string? boundary = null)
    {
        boundary ??= $"urn:uuid:{Guid.NewGuid()}";
        using var stream = new MemoryStream();
        WriteText(
            stream,
            $"\r\n--{boundary}\r\nContent-ID: <{Mtom.StartId}>\r\nContent-Transfer-Encoding: 8bit\r\nContent-Type: application/xop+xml;charset=utf-8;type=\"text/xml; charset=utf-8\"\r\n\r\n");
        WriteText(stream, envelope.ToString(SaveOptions.DisableFormatting));
        foreach (var (id, data) in parts)
        {
            WriteText(
                stream,
                $"\r\n--{boundary}\r\nContent-ID: <{id}>\r\nContent-Transfer-Encoding: binary\r\nContent-Type: application/octet-stream\r\n\r\n");
            stream.Write(data.Span);
        }

        WriteText(stream, $"\r\n--{boundary}--\r\n");
        var contentType =
            $"multipart/related; type=\"application/xop+xml\"; boundary=\"{boundary}\"; start=\"<{Mtom.StartId}>\"; start-info=\"text/xml; charset=utf-8\"";
        return new(stream.ToArray(), contentType);
    }

    static void WriteText(Stream stream, string text) =>
        stream.Write(Encoding.UTF8.GetBytes(text));
}

/// <summary>
/// The body of an MTOM request, and its Content-Type.
/// </summary>
sealed record MtomBody(byte[] Body, string ContentType);

/// <summary>
/// An MTOM answer: the envelope, and the binary parts by their Content-ID.
/// </summary>
sealed class MtomMessage(XDocument envelope, Dictionary<string, ReadOnlyMemory<byte>> parts)
{
    public XDocument Envelope => envelope;

    public IReadOnlyDictionary<string, ReadOnlyMemory<byte>> Parts => parts;

    /// <summary>
    /// The binary data of an element: the part of its <c>xop:Include</c>, or its text as base64. Null when it has
    /// neither.
    /// </summary>
    /// <exception cref="InvalidDataException">The part is missing, or the text is not base64.</exception>
    public ReadOnlyMemory<byte>? Binary(XElement element)
    {
        var include = element.Element(Mtom.Include);
        if (include != null)
        {
            var href = (string?) include.Attribute("href") ?? "";
            if (!parts.TryGetValue(Mtom.NormalizeContentId(href), out var part))
            {
                throw new InvalidDataException($"No MTOM part {href}");
            }

            return part;
        }

        var text = string.Concat(element.Nodes().OfType<XText>().Select(_ => _.Value)).Trim();
        if (text.Length == 0)
        {
            return null;
        }

        try
        {
            return Convert.FromBase64String(text);
        }
        catch (FormatException exception)
        {
            throw new InvalidDataException("Binary data that is not base64", exception);
        }
    }
}
