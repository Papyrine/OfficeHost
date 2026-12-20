namespace OfficeHost;

/// <summary>
/// A client of the cell storage service of SharePoint ([MS-FSSHTTP], <c>{web}/_vti_bin/cellstorage.svc/CellStorageService</c>)
/// for one document, that does what desktop Word does: it takes the shared lock of coauthoring (Coauth
/// JoinCoauthoring under Word's SchemaLockID), opens the document with Query Changes, and saves it under the lock with
/// a Put Changes of the whole file against the server's Storage Index, which it queries before each save, so that a save
/// after another's fails coherency rather than overwriting it. With no ASP.NET Core: a browser app (Blazor WebAssembly)
/// can use it, its <see cref="HttpClient"/> sending the user's sign-in cookie.
/// </summary>
/// <remarks>
/// Requests are MTOM framed as Word frames them, which SharePoint wants (docs/fsshttp-notes.md). Whether the client
/// holds the lock is measured on its own clock: the timeout of the join, in whole minutes, from the last join or
/// refresh. Open and save run one at a time; the lock operations may run alongside them.
/// </remarks>
public sealed class CellStorageClient
{
    /// <summary>
    /// The SchemaLockID of desktop Word, which Office for the web shares: a client under it coauthors with them.
    /// </summary>
    public const string WordSchemaLockId = "{29358EC1-E813-4793-8E70-ED0344E7B73C}";

    /// <summary>
    /// The timeout of the Coauth requests sent before a join.
    /// </summary>
    static readonly TimeSpan defaultTimeout = TimeSpan.FromHours(1);

    /// <summary>
    /// The maximum of a Query Changes answer, as Word asks: a larger file comes in partial answers.
    /// </summary>
    const ulong maxDataElements = 3670016;

    /// <summary>
    /// Partial answers before an open gives up: some 7 GB at Word's maximum.
    /// </summary>
    const int maxQueries = 2000;

    static XNamespace soap = "http://schemas.microsoft.com/sharepoint/soap/";
    static XNamespace envelope = "http://schemas.xmlsoap.org/soap/envelope/";

    // the user agent and protocol version of Word's FSSHTTPB requests (docs/fsshttp-notes.md)
    static UserAgent userAgent = new(new("1984108C-4B93-4EEB-B320-919432D6E593"), "msword", "win", 1);
    const ushort protocolVersion = 14;

    static FrozenSet<string> lapsedErrorCodes = new[]
    {
        "FileAlreadyLockedOnServer",
        "FileNotLockedOnServer",
        "InvalidCoauthSession"
    }.ToFrozenSet(StringComparer.Ordinal);

    HttpClient http;
    TimeProvider time;
    Uri serviceUri;
    IdAllocator ids = new(Guid.NewGuid());
    SemaphoreSlim contentGate = new(1, 1);
    // the cell storage and knowledge of the last Query Changes: after a save, those it was against, so that the next
    // query brings the save as the server keeps it
    CellStorage? content;
    Knowledge knowledge = Knowledge.Empty;
    // the SHA-256 of the file the client last opened or saved: a save is against that file only, or the file of a put
    // whose answer did not come, which the server may have applied
    byte[]? fileHash;
    byte[]? unansweredHash;
    TimeSpan? lockTimeout;
    DateTimeOffset lockExpires;

    /// <param name="http">Sends the requests, signed in as the user.</param>
    /// <param name="serviceUrl">The cell storage service of the document's web,
    /// <c>{web}/_vti_bin/cellstorage.svc/CellStorageService</c>: absolute, or relative to the
    /// <see cref="HttpClient.BaseAddress"/>.</param>
    /// <param name="documentUrl">The absolute URL of the document, the Url of the Request.</param>
    /// <param name="time">The clock the lock's timeout is measured on, the system's by default.</param>
    public CellStorageClient(HttpClient http, string serviceUrl, string documentUrl, TimeProvider? time = null)
    {
        ArgumentNullException.ThrowIfNull(http);
        ArgumentException.ThrowIfNullOrEmpty(serviceUrl);
        ArgumentException.ThrowIfNullOrEmpty(documentUrl);
        if (!Uri.TryCreate(documentUrl, UriKind.Absolute, out _))
        {
            throw new ArgumentException($"The document URL is not absolute: {documentUrl}", nameof(documentUrl));
        }

        var uri = new Uri(serviceUrl, UriKind.RelativeOrAbsolute);
        if (!uri.IsAbsoluteUri)
        {
            if (http.BaseAddress == null)
            {
                throw new ArgumentException($"The service URL is relative and the HttpClient has no BaseAddress: {serviceUrl}", nameof(serviceUrl));
            }

            uri = new(http.BaseAddress, uri);
        }

        this.http = http;
        this.time = time ?? TimeProvider.System;
        serviceUri = uri;
        ServiceUrl = uri.ToString();
        DocumentUrl = documentUrl;
    }

    /// <summary>
    /// The absolute URL of the cell storage service.
    /// </summary>
    public string ServiceUrl { get; }

    public string DocumentUrl { get; }

    /// <summary>
    /// The ClientID of every Coauth request of this client: a GUID of its own, in braces.
    /// </summary>
    public string ClientId { get; } = $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}";

    /// <summary>
    /// The SchemaLockID of the shared lock: Word's.
    /// </summary>
    public string SchemaLockId { get; } = WordSchemaLockId;

    /// <summary>
    /// When the lock lapses, on the client's clock: the last join or refresh plus the timeout of the join in whole
    /// minutes. Null when the client has not joined, or exited, or a refresh or save found the lock gone.
    /// </summary>
    public DateTimeOffset? LockExpires
    {
        get
        {
            if (lockTimeout == null)
            {
                return null;
            }

            return lockExpires;
        }
    }

    /// <summary>
    /// Whether the client holds the lock, on its clock (<see cref="LockExpires"/>).
    /// </summary>
    public bool HoldsLock => lockTimeout != null && time.GetUtcNow() < lockExpires;

    /// <summary>
    /// Whether the client opened the document, and so holds a Storage Index to save against.
    /// </summary>
    public bool IsOpen => content != null;

    /// <summary>
    /// How long a lock joined for <paramref name="timeout"/> lasts without a refresh, as <see cref="JoinAsync"/> asks
    /// for and counts it: SharePoint Server 2016 keeps a lock for whole minutes, rounding its timeout down, so 90 seconds
    /// are a minute (docs/fsshttp-notes.md). For a caller that has to know before it joins, as one that plans its
    /// refreshes by it does.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The timeout is less than a minute, which SharePoint Server 2016
    /// refuses, or more than int.MaxValue seconds.</exception>
    public static TimeSpan LockLasts(TimeSpan timeout)
    {
        var seconds = timeout.TotalSeconds;
        if (seconds < 60 ||
            seconds > int.MaxValue)
        {
            throw new ArgumentOutOfRangeException(nameof(timeout), timeout, "A lock timeout is from a minute to int.MaxValue seconds");
        }

        return TimeSpan.FromMinutes((int) seconds / 60);
    }

    /// <summary>
    /// Joins the shared lock (Coauth JoinCoauthoring, [MS-FSSHTTP] 3.1.4.3.1), for <paramref name="timeout"/> unless
    /// refreshed. Not <see cref="CoauthStatus.Alone"/> means that others are editing the document. The client holds the
    /// lock when <see cref="JoinResult.Locked"/>: a join can succeed with no lock given.
    /// </summary>
    /// <param name="timeout">How long the lock lasts without a refresh, from a minute: SharePoint takes up to 120000
    /// seconds (excluded). SharePoint Server 2016 keeps a lock for whole minutes, rounding its timeout down, so the client
    /// asks for and counts the whole minutes of it (<see cref="LockLasts"/>): 90 seconds are a minute.</param>
    /// <exception cref="ArgumentOutOfRangeException">The timeout is less than a minute, which SharePoint Server 2016
    /// refuses.</exception>
    /// <exception cref="CellStorageException">The service did not answer as one.</exception>
    public async Task<JoinResult> JoinAsync(TimeSpan timeout, Cancel cancel = default)
    {
        var lasts = LockLasts(timeout);
        var sent = time.GetUtcNow();
        var result = await SendOne(new(), Coauth("JoinCoauthoring", (int) lasts.TotalSeconds), cancel);
        var lockType = LockTypeOf(result.Attribute("LockType"));
        if (result.Succeeded &&
            lockType != CellLockType.None)
        {
            lockTimeout = lasts;
            lockExpires = sent + lasts;
        }
        else
        {
            lockTimeout = null;
        }

        return new(
            result.ErrorCode,
            result.ErrorMessage,
            lockType,
            StatusOf(result.Attribute("CoauthStatus")),
            result.Attribute("TransitionID"));
    }

    /// <summary>
    /// Refreshes the shared lock for the timeout of the join (Coauth RefreshCoauthoring, [MS-FSSHTTP] 3.1.4.3.3). A
    /// lock that lapsed is not refreshed, as the server would take it again as a join, hiding that others could have
    /// taken and saved the document meanwhile: the answer is <see cref="RefreshOutcome.Lapsed"/>, and the caller joins
    /// again. So is a refresh the server answers <c>Success</c> naming no lock (<c>LockType</c> <c>None</c>), as
    /// SharePoint Server 2016 answers a client it dropped from the session: it did not refresh the lock.
    /// </summary>
    /// <exception cref="CellStorageException">The service did not answer as one.</exception>
    public async Task<RefreshResult> RefreshAsync(Cancel cancel = default)
    {
        if (!HoldsLock)
        {
            lockTimeout = null;
            return new(RefreshOutcome.Lapsed, CoauthStatus.Unknown);
        }

        var timeout = lockTimeout!.Value;
        var sent = time.GetUtcNow();
        var result = await SendOne(new(), Coauth("RefreshCoauthoring", (int) timeout.TotalSeconds), cancel);
        var status = StatusOf(result.Attribute("CoauthStatus"));
        if (result.Succeeded &&
            LockTypeOf(result.Attribute("LockType")) != CellLockType.None)
        {
            lockExpires = sent + timeout;
            return new(RefreshOutcome.Refreshed, status, result.ErrorCode, result.ErrorMessage);
        }

        if (result.Succeeded ||
            lapsedErrorCodes.Contains(result.ErrorCode))
        {
            lockTimeout = null;
            return new(RefreshOutcome.Lapsed, status, result.ErrorCode, result.ErrorMessage);
        }

        return new(RefreshOutcome.Failed, status, result.ErrorCode, result.ErrorMessage);
    }

    /// <summary>
    /// Who is in the session (Coauth GetCoauthoringStatus, [MS-FSSHTTP] 3.1.4.3.7), and the lock of the document
    /// (LockStatus, 2.3.1.50). Changes nothing on the client. SharePoint Server 2016 answers <see cref="CoauthStatus.Alone"/>
    /// to a client that is not in the session too, as one whose lock lapsed: whether the client holds the lock is
    /// <see cref="HoldsLock"/>.
    /// </summary>
    /// <exception cref="CellStorageException">The service did not answer as one.</exception>
    public async Task<CoauthStatusResult> StatusAsync(Cancel cancel = default)
    {
        var results = await Send(new(), [Coauth("GetCoauthoringStatus", TimeoutSeconds), SubRequest("LockStatus", "2")], cancel);
        var (coauth, lockStatus) = (results[0], results[1]);
        CellLock? cellLock = null;
        if (lockStatus.Succeeded)
        {
            cellLock = new(LockTypeOf(lockStatus.Attribute("LockType")), lockStatus.Attribute("LockID"), lockStatus.Attribute("LockedBy"));
        }

        return new(coauth.ErrorCode, coauth.ErrorMessage, StatusOf(coauth.Attribute("CoauthStatus")), cellLock);
    }

    /// <summary>
    /// Leaves the session (Coauth ExitCoauthoring, [MS-FSSHTTP] 3.1.4.3.2): the shared lock goes with the last one to
    /// leave. A client that is not in the session succeeds too.
    /// </summary>
    /// <exception cref="CellStorageException">The service did not answer as one.</exception>
    public async Task<CellStorageResult> ExitAsync(Cancel cancel = default)
    {
        var result = await SendOne(new(), Exit(), cancel);
        if (result.Succeeded)
        {
            lockTimeout = null;
        }

        return new(result.ErrorCode, result.ErrorMessage);
    }

    /// <summary>
    /// The request of <see cref="ExitAsync"/> as plain values, for a browser to send with <c>fetch</c> and
    /// <c>keepalive</c> as the page goes away (its body is text): POST <see cref="CellStorageRequest.Body"/> to
    /// <see cref="CellStorageRequest.Url"/> with <see cref="CellStorageRequest.Headers"/>. Changes nothing on the client.
    /// </summary>
    public CellStorageRequest ExitRequest()
    {
        var body = new MtomWriter().Write(Envelope(Exit()));
        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["Content-Type"] = body.ContentType,
            ["SOAPAction"] = Mtom.SoapAction
        };
        return new(ServiceUrl, Encoding.UTF8.GetString(body.Body), headers);
    }

    /// <summary>
    /// Opens the document: Query Changes of its content ([MS-FSSHTTPB] 3.1.4.2), again after each partial answer with
    /// the knowledge it gave, until one is complete, as Word does. The client keeps the data elements, the knowledge and
    /// the Storage Index, merging into the Storage Index it has the mappings of the answer's, which SharePoint limits to
    /// those the client's knowledge lacks. Opened again, it is sent what changed since. The file returned is the one the
    /// next <see cref="SaveAsync"/> is against.
    /// </summary>
    /// <returns>The bytes of the file.</returns>
    /// <exception cref="CellStorageException">The service did not answer as one, or refused the query.</exception>
    public async Task<byte[]> OpenAsync(Cancel cancel = default)
    {
        await contentGate.WaitAsync(cancel);
        try
        {
            var file = await Query(cancel);
            fileHash = Hash(file);
            unansweredHash = null;
            return file.ToArray();
        }
        finally
        {
            contentGate.Release();
        }
    }

    /// <summary>
    /// Saves the document under the shared lock, as Word saves: one Cell sub-request with <c>Coalesce</c>,
    /// <c>CoauthVersioning</c>, <c>GetFileProps</c>, <c>BypassLockID</c> and <c>SchemaLockID</c>, whose Put Changes
    /// ([MS-FSSHTTPB] 2.2.2.1.4) has the whole file as the next revision of the server's, expecting the server's Storage
    /// Index to be the one the client holds.
    /// </summary>
    /// <remarks>
    /// The server keeps a save its own way (SharePoint coalesces it into a revision of its own, with data elements of its
    /// own), so the client does not save against its copy of what it sent: each save first queries the changes since the
    /// client's last query, as <see cref="OpenAsync"/> does, its own last save among them, and the put is against what
    /// that answer gives. When the file it gives is not the one the client opened or last saved, another client saved
    /// since (or the server changed the file): the save is a <see cref="SaveOutcome.CoherencyFailure"/> with no
    /// ErrorCode, and nothing is put, until <see cref="OpenAsync"/> reads the server's file. One saved between that query
    /// and the put is refused by the server: a coherency failure on OfficeHost. The file of a save whose answer did not
    /// come (the save threw) counts as the client's, as the server may have applied it. A file the server already has is
    /// not put again.
    /// </remarks>
    /// <param name="file">The bytes of the file, copied.</param>
    /// <exception cref="InvalidOperationException">The document is not open.</exception>
    /// <exception cref="CellStorageException">The service did not answer as one, or refused the query.</exception>
    public async Task<SaveResult> SaveAsync(ReadOnlyMemory<byte> file, Cancel cancel = default)
    {
        await contentGate.WaitAsync(cancel);
        try
        {
            if (content == null)
            {
                throw new InvalidOperationException("The document is not open: a save is against the Storage Index of the open");
            }

            if (!HoldsLock)
            {
                lockTimeout = null;
                return new(SaveOutcome.Lapsed);
            }

            var current = Hash(await Query(cancel));
            if (!current.AsSpan().SequenceEqual(fileHash) &&
                !current.AsSpan().SequenceEqual(unansweredHash))
            {
                return new(
                    SaveOutcome.CoherencyFailure,
                    ErrorMessage: $"{DocumentUrl} changed since the client opened or last saved it: open it again");
            }

            fileHash = current;
            unansweredHash = null;
            // the data elements hold slices of the file, which must not change after
            var bytes = file.ToArray();
            var update = FileCell.Write(bytes, content, ids, ChunkingOptions.Default);
            if (update.Added.Count == 0)
            {
                // the server has these bytes
                return new(SaveOutcome.Saved);
            }

            // a Storage Index of a new id, and the Storage Index the client expects, under a new id too, with Serial
            // Numbers of its own for the mappings, and null Serial Numbers on the data elements, as Word puts
            // (docs/fsshttp-notes.md, "Serial Numbers and the expected Storage Index")
            var index = update.Storage.StorageIndex with
            {
                Id = ids.NewId()
            };
            var expected = content.StorageIndex with
            {
                Id = ids.NewId(),
                Entries = content.StorageIndex.Entries.Select(Remap).ToList()
            };
            var package = update.Added
                .Where(_ => _ is not StorageIndex)
                .Append(index)
                .Append(expected)
                .Select(_ => _ with { SerialNumber = SerialNumber.Null })
                .ToList();
            var put = new PutChangesRequest(1, index.Id, expected.Id, 0x49, new byte[3], new byte[] { 4, 0, 0 }, ClientKnowledge: knowledge);
            var request = new FssHttpBRequest(userAgent, [put], new(package), ProtocolVersion: protocolVersion).ToArray();
            var writer = new MtomWriter();
            // the server's file may be this one, even if no answer comes: a later save takes it for the client's
            var hash = SHA256.HashData(bytes);
            unansweredHash = hash;
            var result = await SendOne(
                writer,
                Cell(
                    request,
                    writer,
                    new("Coalesce", "true"),
                    new("CoauthVersioning", "true"),
                    new("GetFileProps", "true"),
                    new("BypassLockID", SchemaLockId),
                    new("SchemaLockID", SchemaLockId)),
                cancel);
            if (result.Binary == null)
            {
                // an error of the sub-request, with no FSSHTTPB: the lock, the access
                var outcome = SaveOutcome.Failed;
                if (lapsedErrorCodes.Contains(result.ErrorCode))
                {
                    lockTimeout = null;
                    outcome = SaveOutcome.Lapsed;
                }

                if (result.Succeeded)
                {
                    return new(outcome, result.ErrorCode, "No FSSHTTPB in the answer to the save");
                }

                return new(outcome, result.ErrorCode, result.ErrorMessage);
            }

            var response = ReadFssHttpB(result.Binary.Value);
            if (result.Succeeded &&
                response.Error == null &&
                response.SubResponses.SingleOrDefault() is PutChangesResponse)
            {
                // the storage and knowledge stay those of the query, which the next one is sent the save against
                fileHash = hash;
                unansweredHash = null;
                return new(SaveOutcome.Saved);
            }

            var message = result.ErrorMessage ?? Describe(response) ?? "No Put Changes sub-response";
            if (response.SubResponses.SingleOrDefault() is FailedSubResponse { Error: { Type: ResponseErrorType.Cell, Code: (uint) CellErrorCode.CoherencyFailure } })
            {
                return new(SaveOutcome.CoherencyFailure, result.ErrorCode, message);
            }

            return new(SaveOutcome.Failed, result.ErrorCode, message);
        }
        finally
        {
            contentGate.Release();
        }
    }

    /// <summary>
    /// Queries the changes of the content since the client's knowledge, until an answer is not partial, and keeps the
    /// storage and knowledge of the answers once complete.
    /// </summary>
    /// <returns>The tree of the file.</returns>
    async Task<FileNode> Query(Cancel cancel)
    {
        var storage = content ?? CellStorage.Create([], ExtendedGuid.Null);
        var known = knowledge;
        for (var query = 0; ; query++)
        {
            if (query >= maxQueries)
            {
                throw new CellStorageException($"The query of {DocumentUrl} had {maxQueries} partial answers");
            }

            var writer = new MtomWriter();
            // Word's query of the content (FssHttpBVectors.WordRequests[2] of the tests): the storage manifest and the
            // cell changes, up to its maximum, with the cell roundtrip options, in protocol version 14
            var request = new FssHttpBRequest(
                    userAgent,
                    [new QueryChangesRequest(1, 0, 2, new(3, CellId.Null), maxDataElements, Knowledge: known)],
                    new([]),
                    CellRoundtripOptions: 1,
                    ProtocolVersion: protocolVersion)
                .ToArray();
            var result = await SendOne(writer, Cell(request, null, new XAttribute("GetFileProps", "true")), cancel);
            var response = CellResponse(result, "Query Changes");
            if (response.SubResponses.SingleOrDefault() is not QueryChangesResponse answer)
            {
                throw new CellStorageException(
                    $"Query Changes of {DocumentUrl} failed: {Describe(response) ?? "no Query Changes sub-response"}",
                    errorCode: result.ErrorCode);
            }

            known = answer.Knowledge;
            try
            {
                storage = storage.WithChanges(response.DataElements?.Elements ?? [], answer.StorageIndex);
                if (answer.Partial)
                {
                    continue;
                }

                var file = FileCell.Read(storage).Root;
                content = storage;
                knowledge = known;
                return file;
            }
            catch (Exception exception) when (exception is FssHttpDException or FssHttpBException)
            {
                throw new CellStorageException($"The content of {DocumentUrl} is not a file stream: {exception.Message}", inner: exception);
            }
        }
    }

    static byte[] Hash(FileNode file)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach (var segment in file.Segments())
        {
            hash.AppendData(segment.Span);
        }

        return hash.GetHashAndReset();
    }

    /// <summary>
    /// The timeout of the Coauth requests other than the join, in seconds: that of the join, as
    /// src/sharepoint-lab/Compare-CellStorage.ps1 sends one with each.
    /// </summary>
    int TimeoutSeconds => (int) (lockTimeout ?? defaultTimeout).TotalSeconds;

    XElement Exit() => Coauth("ExitCoauthoring", TimeoutSeconds);

    XElement Coauth(string type, int timeout) =>
        SubRequest(
            "Coauth",
            "1",
            new(
                soap + "SubRequestData",
                new XAttribute("CoauthRequestType", type),
                new XAttribute("SchemaLockID", SchemaLockId),
                new XAttribute("ClientID", ClientId),
                new XAttribute("Timeout", timeout)));

    /// <summary>
    /// A Cell sub-request: its FSSHTTPB inline as base64, as Word sends a query, or as a binary part of the writer, as
    /// Word sends a save.
    /// </summary>
    static XElement Cell(byte[] fssHttpB, MtomWriter? parts, params XAttribute[] attributes)
    {
        object binary = Convert.ToBase64String(fssHttpB);
        if (parts != null)
        {
            binary = parts.Include(fssHttpB);
        }

        return SubRequest(
            "Cell",
            "1",
            new(soap + "SubRequestData", attributes, new XAttribute("BinaryDataSize", fssHttpB.Length), binary));
    }

    static XElement SubRequest(string type, string token, XElement? data = null)
    {
        var element = new XElement(soap + "SubRequest", new XAttribute("Type", type), new XAttribute("SubRequestToken", token));
        if (data != null)
        {
            element.Add(data);
        }

        return element;
    }

    /// <summary>
    /// The envelope of one Request for the document, as src/sharepoint-lab/Compare-CellStorage.ps1 writes it.
    /// </summary>
    XElement Envelope(params XElement[] subRequests) =>
        new(
            envelope + "Envelope",
            new XAttribute(XNamespace.Xmlns + "s", envelope.NamespaceName),
            new XElement(
                envelope + "Body",
                new XElement(
                    soap + "RequestVersion",
                    new XAttribute("Version", "2"),
                    new XAttribute("MinorVersion", "2"),
                    new XAttribute("xmlns", soap.NamespaceName)),
                new XElement(
                    soap + "RequestCollection",
                    new XAttribute("CorrelationId", $"{{{Guid.NewGuid()}}}"),
                    new XAttribute("xmlns", soap.NamespaceName),
                    new XElement(
                        soap + "Request",
                        new XAttribute("Url", DocumentUrl),
                        new XAttribute("RequestToken", "1"),
                        subRequests))));

    async Task<SubResult> SendOne(MtomWriter writer, XElement subRequest, Cancel cancel) =>
        (await Send(writer, [subRequest], cancel))[0];

    /// <summary>
    /// Sends the sub-requests in one Request, and reads their SubResponses from the answer, in their order.
    /// </summary>
    async Task<List<SubResult>> Send(MtomWriter writer, XElement[] subRequests, Cancel cancel)
    {
        var body = writer.Write(Envelope(subRequests));
        using var request = new HttpRequestMessage(HttpMethod.Post, serviceUri);
        request.Content = new ByteArrayContent(body.Body);
        request.Content.Headers.TryAddWithoutValidation("Content-Type", body.ContentType);
        request.Headers.TryAddWithoutValidation("SOAPAction", Mtom.SoapAction);
        using var response = await http.SendAsync(request, cancel);
        var bytes = await response.Content.ReadAsByteArrayAsync(cancel);
        if (!response.IsSuccessStatusCode)
        {
            throw new CellStorageException($"The cell storage service answered {(int) response.StatusCode} {response.ReasonPhrase}", response.StatusCode);
        }

        string? contentType = null;
        if (response.Content.Headers.NonValidated.TryGetValues("Content-Type", out var values))
        {
            contentType = values.ToString();
        }

        MtomMessage message;
        try
        {
            message = Mtom.Read(bytes, contentType);
        }
        catch (InvalidDataException exception)
        {
            throw new CellStorageException($"The cell storage service did not answer with SOAP ({contentType}): {exception.Message}", inner: exception);
        }

        return Results(message, subRequests);
    }

    /// <summary>
    /// The SubResponse of each sub-request, by its token. A sub-request with none takes the error of its Response, or of
    /// the ResponseVersion, as SharePoint answers a Request it refuses as a whole.
    /// </summary>
    static List<SubResult> Results(MtomMessage message, XElement[] subRequests)
    {
        var document = message.Envelope;
        if (document.Descendants().FirstOrDefault(_ => _.Name.LocalName == "Fault") is { } fault)
        {
            var reason = fault.Descendants().FirstOrDefault(_ => _.Name.LocalName is "faultstring" or "Text")?.Value;
            throw new CellStorageException($"The cell storage service answered a SOAP fault: {reason}");
        }

        var version = document.Descendants(soap + "ResponseVersion").FirstOrDefault() ??
                      throw new CellStorageException("The cell storage service answered with no ResponseVersion");
        var responseElement = document.Descendants(soap + "Response").FirstOrDefault();
        var subResponses = document.Descendants(soap + "SubResponse")
            .GroupBy(_ => (string?) _.Attribute("SubRequestToken") ?? "")
            .ToDictionary(_ => _.Key, _ => _.First());
        var results = new List<SubResult>();
        foreach (var subRequest in subRequests)
        {
            var token = (string) subRequest.Attribute("SubRequestToken")!;
            if (subResponses.TryGetValue(token, out var subResponse))
            {
                var data = subResponse.Element(soap + "SubResponseData") ?? new XElement(soap + "SubResponseData");
                ReadOnlyMemory<byte>? binary = null;
                if ((string?) subRequest.Attribute("Type") == "Cell")
                {
                    try
                    {
                        binary = message.Binary(data);
                    }
                    catch (InvalidDataException exception)
                    {
                        throw new CellStorageException($"The answer to a Cell sub-request has no FSSHTTPB: {exception.Message}", inner: exception);
                    }
                }

                results.Add(new((string?) subResponse.Attribute("ErrorCode") ?? "", (string?) subResponse.Attribute("ErrorMessage"), data, binary));
                continue;
            }

            var source = responseElement;
            if ((string?) source?.Attribute("ErrorCode") == null)
            {
                source = version;
            }

            var errorCode = (string?) source.Attribute("ErrorCode") ??
                            throw new CellStorageException($"The cell storage service did not answer the sub-request {token}");
            results.Add(new(errorCode, (string?) source.Attribute("ErrorMessage"), new(soap + "SubResponseData"), null));
        }

        return results;
    }

    /// <summary>
    /// The FSSHTTPB answer of a Cell sub-request that must succeed, as a query.
    /// </summary>
    FssHttpBResponse CellResponse(SubResult result, string operation)
    {
        if (result.Binary == null)
        {
            var error = result.ErrorCode;
            if (result.ErrorMessage != null)
            {
                error += $": {result.ErrorMessage}";
            }

            if (result.Succeeded)
            {
                error = "no FSSHTTPB in the answer";
            }

            throw new CellStorageException($"{operation} of {DocumentUrl} failed: {error}", errorCode: result.ErrorCode);
        }

        return ReadFssHttpB(result.Binary.Value);
    }

    static FssHttpBResponse ReadFssHttpB(ReadOnlyMemory<byte> binary)
    {
        try
        {
            return FssHttpBResponse.Read(binary);
        }
        catch (FssHttpBException exception)
        {
            throw new CellStorageException($"The FSSHTTPB of the answer is not valid: {exception.Message}", inner: exception);
        }
    }

    /// <summary>
    /// The error of an FSSHTTPB answer, as text, or null when it has none.
    /// </summary>
    static string? Describe(FssHttpBResponse response)
    {
        var error = response.Error ??
                    response.SubResponses.OfType<FailedSubResponse>().FirstOrDefault()?.Error;
        if (error == null)
        {
            return null;
        }

        var text = $"{error.Type} error {error.Code}";
        if (error.Type == ResponseErrorType.Cell &&
            Enum.IsDefined((CellErrorCode) error.Code))
        {
            text = $"{text} ({(CellErrorCode) error.Code})";
        }

        if (error.SupplementalInfo != null)
        {
            text = $"{text}: {error.SupplementalInfo}";
        }

        return text;
    }

    static CoauthStatus StatusOf(string? value) =>
        value switch
        {
            "None" => CoauthStatus.None,
            "Alone" => CoauthStatus.Alone,
            "Coauthoring" => CoauthStatus.Coauthoring,
            _ => CoauthStatus.Unknown
        };

    /// <summary>
    /// A LockType by its name ([MS-FSSHTTP] 2.2.5.9), or its number, as SharePoint answers LockStatus (0 none, 1 shared,
    /// 2 exclusive).
    /// </summary>
    static CellLockType LockTypeOf(string? value) =>
        value switch
        {
            "SchemaLock" or "1" => CellLockType.SchemaLock,
            "ExclusiveLock" or "2" => CellLockType.ExclusiveLock,
            _ => CellLockType.None
        };

    StorageIndexEntry Remap(StorageIndexEntry entry) =>
        entry switch
        {
            StorageIndexManifestMapping value => value with { MappingSerialNumber = ids.NewSerialNumber() },
            StorageIndexCellMapping value => value with { MappingSerialNumber = ids.NewSerialNumber() },
            StorageIndexRevisionMapping value => value with { MappingSerialNumber = ids.NewSerialNumber() },
            _ => entry
        };

    /// <summary>
    /// A SubResponse: its error code and message, its data, and the FSSHTTPB of a Cell sub-request.
    /// </summary>
    sealed record SubResult(string ErrorCode, string? ErrorMessage, XElement Data, ReadOnlyMemory<byte>? Binary)
    {
        public bool Succeeded => ErrorCode == CellStorageResult.Success;

        public string? Attribute(string name) => (string?) Data.Attribute(name);
    }
}
