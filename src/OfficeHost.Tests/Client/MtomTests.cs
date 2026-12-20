/// <summary>
/// The MTOM of <see cref="CellStorageClient"/>, without ASP.NET Core: the request framed as Word frames it, and answers
/// as SharePoint and OfficeHost write them.
/// </summary>
public class MtomTests
{
    static XNamespace soap = "http://schemas.microsoft.com/sharepoint/soap/";

    static XElement Envelope(params object[] data) =>
        new(
            XName.Get("Envelope", "http://schemas.xmlsoap.org/soap/envelope/"),
            new XElement(XName.Get("Body", "http://schemas.xmlsoap.org/soap/envelope/"), new XElement(soap + "SubRequestData", data)));

    /// <summary>
    /// The request as src/sharepoint-lab/Compare-CellStorage.ps1 frames it, which SharePoint takes: a line break before
    /// the first delimiter, the envelope with its Content-ID, then the binary parts, and the Content-Type with
    /// <c>start</c> and <c>start-info</c>.
    /// </summary>
    [Test]
    public async Task Writer_FramedAsWord()
    {
        var writer = new MtomWriter();
        var include = writer.Include("binary\r\n--b--\r\ndata"u8.ToArray());
        await Assert.That(include.ToString(SaveOptions.DisableFormatting))
            .IsEqualTo("""<xop:Include href="cid:http://tempuri.org/0" xmlns:xop="http://www.w3.org/2004/08/xop/include" />""");
        var body = writer.Write(Envelope(include), "b");
        await Assert.That(body.ContentType)
            .IsEqualTo("multipart/related; type=\"application/xop+xml\"; boundary=\"b\"; start=\"<http://tempuri.org/xml/0>\"; start-info=\"text/xml; charset=utf-8\"");
        await Assert.That(Encoding.UTF8.GetString(body.Body)).IsEqualTo(
            "\r\n--b\r\n" +
            "Content-ID: <http://tempuri.org/xml/0>\r\n" +
            "Content-Transfer-Encoding: 8bit\r\n" +
            "Content-Type: application/xop+xml;charset=utf-8;type=\"text/xml; charset=utf-8\"\r\n" +
            "\r\n" +
            """<Envelope xmlns="http://schemas.xmlsoap.org/soap/envelope/"><Body><SubRequestData xmlns="http://schemas.microsoft.com/sharepoint/soap/"><xop:Include href="cid:http://tempuri.org/0" xmlns:xop="http://www.w3.org/2004/08/xop/include" /></SubRequestData></Body></Envelope>""" +
            "\r\n--b\r\n" +
            "Content-ID: <http://tempuri.org/0>\r\n" +
            "Content-Transfer-Encoding: binary\r\n" +
            "Content-Type: application/octet-stream\r\n" +
            "\r\n" +
            "binary\r\n--b--\r\ndata" +
            "\r\n--b--\r\n");
    }

    /// <summary>
    /// Without a boundary given, a new <c>urn:uuid:</c> one each time, as Word's.
    /// </summary>
    [Test]
    public async Task Writer_NewBoundary()
    {
        var first = new MtomWriter().Write(Envelope());
        var second = new MtomWriter().Write(Envelope());
        await Assert.That(first.ContentType).Matches("boundary=\"urn:uuid:[0-9a-f-]{36}\"");
        await Assert.That(first.ContentType).IsNotEqualTo(second.ContentType);
    }

    /// <summary>
    /// What the writer writes, the reader reads: the envelope, and the binary data of the include, which holds a line
    /// break and dashes, and even the boundary with more after it.
    /// </summary>
    [Test]
    public async Task Writer_ReadBack()
    {
        var writer = new MtomWriter();
        var binary = Enumerable.Range(0, 256).Select(_ => (byte) _).Concat("\r\n--b\r\n--bbx--"u8.ToArray()).Concat(Zips.Random(5000, 1)).ToArray();
        var body = writer.Write(Envelope(writer.Include(binary), writer.Include(ReadOnlyMemory<byte>.Empty)), "bb");
        var message = Mtom.Read(body.Body, body.ContentType);
        var data = message.Envelope.Descendants(soap + "SubRequestData").Single();
        await Assert.That(message.Binary(data)!.Value.ToArray().SameAs(binary)).IsTrue();
        await Assert.That(message.Parts["http://tempuri.org/1"].Length).IsEqualTo(0);
    }

    /// <summary>
    /// An answer as SharePoint Server 2016 writes it (its cellstorage.svc is WCF, docs/fsshttp-notes.md): a boundary of
    /// WCF's form, <c>uuid:{guid}+id={n}</c>, the body starting with it, the envelope by the start parameter, inline
    /// base64 for one Cell and a binary part for another, referenced by a URL-encoded <c>cid:</c>.
    /// </summary>
    [Test]
    public async Task Reader_SharePointAnswer()
    {
        var boundary = "uuid:6f1c1a9d-2d6b-4f5e-9a3c-7b8e0d1f2a3b+id=1";
        var part = Zips.Random(3000, 2);
        var inline = Zips.Random(100, 3);
        var envelope =
            $$"""<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body><ResponseVersion Version="2" MinorVersion="3" xmlns="http://schemas.microsoft.com/sharepoint/soap/"/><ResponseCollection WebUrl="https://sharepoint" xmlns="http://schemas.microsoft.com/sharepoint/soap/"><Response Url="https://sharepoint/Shared Documents/doc.docx" RequestToken="1" HealthScore="0"><SubResponse SubRequestToken="1" ErrorCode="Success" HResult="0"><SubResponseData Etag="&quot;{1},1&quot;">{{Convert.ToBase64String(inline)}}</SubResponseData></SubResponse><SubResponse SubRequestToken="2" ErrorCode="Success" HResult="0"><SubResponseData><xop:Include href="cid:http%3A%2F%2Ftempuri.org%2F1%2F638700000000000000" xmlns:xop="http://www.w3.org/2004/08/xop/include"/></SubResponseData></SubResponse></Response></ResponseCollection></s:Body></s:Envelope>""";
        byte[] body =
        [
            .. Encoding.UTF8.GetBytes($"--{boundary}\r\nContent-ID: <http://tempuri.org/1/638700000000000000>\r\nContent-Transfer-Encoding: binary\r\nContent-Type: application/octet-stream\r\n\r\n"),
            .. part,
            .. Encoding.UTF8.GetBytes($"\r\n--{boundary}\r\nContent-ID: <http://tempuri.org/0>\r\nContent-Transfer-Encoding: 8bit\r\nContent-Type: application/xop+xml;charset=utf-8;type=\"text/xml\"\r\n\r\n{envelope}\r\n--{boundary}--\r\n")
        ];
        var contentType = $"multipart/related; type=\"application/xop+xml\"; start=\"<http://tempuri.org/0>\"; boundary=\"{boundary}\"; start-info=\"text/xml\"";

        var message = Mtom.Read(body, contentType);
        var data = message.Envelope.Descendants(soap + "SubResponseData").ToList();
        await Assert.That((string?) data[0].Attribute("Etag")).IsEqualTo("\"{1},1\"");
        await Assert.That(message.Binary(data[0])!.Value.ToArray().SameAs(inline)).IsTrue();
        await Assert.That(message.Binary(data[1])!.Value.ToArray().SameAs(part)).IsTrue();
    }

    /// <summary>
    /// An answer as OfficeHost writes it (<see cref="MtomResponse"/>), with no line break before the first delimiter.
    /// </summary>
    [Test]
    public async Task Reader_OfficeHostAnswer()
    {
        var mtom = new MtomResponse();
        var binary = Zips.Random(2000, 4);
        var include = mtom.Include(binary);
        var context = new DefaultHttpContext
        {
            Response =
            {
                Body = new MemoryStream()
            }
        };
        await mtom.Write(context.Response, Envelope(include), Cancel.None);
        var body = ((MemoryStream) context.Response.Body).ToArray();
        await Assert.That(body[0]).IsEqualTo((byte) '-');

        var message = Mtom.Read(body, context.Response.ContentType);
        var data = message.Envelope.Descendants(soap + "SubRequestData").Single();
        await Assert.That(message.Binary(data)!.Value.ToArray().SameAs(binary)).IsTrue();
    }

    /// <summary>
    /// Line breaks of LF alone, a preamble, transport padding after a delimiter, a folded header, a base64 part, and the
    /// envelope first when there is no start parameter.
    /// </summary>
    [Test]
    public async Task Reader_Lenient()
    {
        var envelope = Envelope(new XElement(XName.Get("Include", Mtom.XopNamespace), new XAttribute("href", "cid:part"))).ToString(SaveOptions.DisableFormatting);
        var body = Encoding.UTF8.GetBytes(
            $"a preamble\n--b  \nContent-Type: application/xop+xml\n\n{envelope}\n--b\nContent-ID:\n <part>\nContent-Transfer-Encoding: base64\n\n{Convert.ToBase64String("hello"u8)}\n--b--");
        var message = Mtom.Read(body, "Multipart/Related; boundary=b");
        var data = message.Envelope.Descendants(soap + "SubRequestData").Single();
        await Assert.That(Encoding.UTF8.GetString(message.Binary(data)!.Value.Span)).IsEqualTo("hello");
    }

    /// <summary>
    /// A body that is not multipart is the envelope alone, as a SOAP answer without MTOM.
    /// </summary>
    [Test]
    public async Task Reader_PlainXml()
    {
        var message = Mtom.Read("<a><b>aGVsbG8=</b></a>"u8.ToArray(), "text/xml; charset=utf-8");
        await Assert.That(message.Envelope.Root!.Name.LocalName).IsEqualTo("a");
        await Assert.That(message.Parts).IsEmpty();
        await Assert.That(message.Binary(message.Envelope.Root.Element("b")!)!.Value.ToArray().SameAs("hello"u8.ToArray())).IsTrue();
        await Assert.That(message.Binary(message.Envelope.Root)).IsNull();
    }

    /// <summary>
    /// What is not an MTOM message, or not a complete one, is refused: no boundary, no delimiter, a part cut short, the
    /// headers cut short, an envelope that is not XML or has a DTD, a missing part, data that is not base64.
    /// </summary>
    [Test]
    public async Task Reader_Refused()
    {
        var envelope = Envelope(new XElement(XName.Get("Include", Mtom.XopNamespace), new XAttribute("href", "cid:missing"))).ToString(SaveOptions.DisableFormatting);
        Assert.Throws<InvalidDataException>(() => Mtom.Read("x"u8.ToArray(), "multipart/related"));
        Assert.Throws<InvalidDataException>(() => Mtom.Read("x"u8.ToArray(), "multipart/related; boundary=b"));
        Assert.Throws<InvalidDataException>(() => Mtom.Read(Encoding.UTF8.GetBytes($"--b\r\n\r\n{envelope}"), "multipart/related; boundary=b"));
        Assert.Throws<InvalidDataException>(() => Mtom.Read("--b\r\nContent-ID: <a>"u8.ToArray(), "multipart/related; boundary=b"));
        Assert.Throws<InvalidDataException>(() => Mtom.Read("--b--\r\n"u8.ToArray(), "multipart/related; boundary=b"));
        Assert.Throws<InvalidDataException>(() => Mtom.Read("--b\r\n\r\nnot xml\r\n--b--"u8.ToArray(), "multipart/related; boundary=b"));
        Assert.Throws<InvalidDataException>(() => Mtom.Read("<!DOCTYPE a [<!ENTITY e \"x\">]><a>&e;</a>"u8.ToArray(), "text/xml"));

        var message = Mtom.Read(Encoding.UTF8.GetBytes($"--b\r\n\r\n{envelope}\r\n--b--"), "multipart/related; boundary=b");
        Assert.Throws<InvalidDataException>(() => message.Binary(message.Envelope.Descendants(soap + "SubRequestData").Single()));
        var notBase64 = Mtom.Read("<a>not base64!</a>"u8.ToArray(), "text/xml");
        Assert.Throws<InvalidDataException>(() => notBase64.Binary(notBase64.Envelope.Root!));
    }

    /// <summary>
    /// The parameters of a Content-Type: quoted, with escapes and semicolons in quotes, unquoted, names of any case.
    /// </summary>
    [Test]
    public async Task ContentType_Parameters()
    {
        var (mediaType, parameters) = Mtom.ParseContentType("Multipart/Related; TYPE=\"application/xop+xml\";boundary=\"uuid:1+id=1\"; start=\"<a;b>\"; x=\"q\\\"uote\"; plain = value ;");
        await Assert.That(mediaType).IsEqualTo("multipart/related");
        await Assert.That(parameters["type"]).IsEqualTo("application/xop+xml");
        await Assert.That(parameters["boundary"]).IsEqualTo("uuid:1+id=1");
        await Assert.That(parameters["start"]).IsEqualTo("<a;b>");
        await Assert.That(parameters["x"]).IsEqualTo("q\"uote");
        await Assert.That(parameters["plain"]).IsEqualTo("value");
        await Assert.That(Mtom.ParseContentType(null).MediaType).IsNull();
        await Assert.That(Mtom.ParseContentType("text/xml").MediaType).IsEqualTo("text/xml");
    }

    /// <summary>
    /// A Content-ID as a header, a start parameter or an XOP reference names the same part.
    /// </summary>
    [Test]
    public async Task ContentId_Normalized()
    {
        await Assert.That(Mtom.NormalizeContentId(" <http://tempuri.org/1/2> ")).IsEqualTo("http://tempuri.org/1/2");
        await Assert.That(Mtom.NormalizeContentId("cid:http%3A%2F%2Ftempuri.org%2F1%2F2")).IsEqualTo("http://tempuri.org/1/2");
        await Assert.That(Mtom.NormalizeContentId("CID:http://tempuri.org/0")).IsEqualTo("http://tempuri.org/0");
    }
}
