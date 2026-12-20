/// <summary>
/// The desktop site of OfficeHost answering for the content and the shared lock of one file as SharePoint Server 2016
/// answers a browser editor where <see cref="CellStorageClient"/> depends on it (docs/fsshttp-notes.md, "A browser page
/// takes the shared lock"), between the client and the site:
/// - the Storage Index of a Query Changes answer has only the mappings whose Serial Numbers the client's knowledge
///   lacks;
/// - a save with <c>Coalesce</c> is kept the server's way: once it is applied, the server holds a revision of its own of
///   the bytes saved, with data elements of its own and none of the put's, under the Storage Index and Storage Manifest
///   it had;
/// - a Put Changes whose Storage Index, or expected Storage Index, reaches a data element that neither its package nor
///   the server has is refused with Cell error 16 (referenced data element not found), before coherency is checked;
/// - the shared lock is kept, and its Coauth requests answered, as <see cref="SharePointLock"/> says, which the clients
///   of the document share.
/// </summary>
sealed class SharePointCells(TestServerHost host, string fileId, SharePointLock sharedLock) : DelegatingHandler(host.CreateHandler())
{
    static XNamespace soap = "http://schemas.microsoft.com/sharepoint/soap/";
    static XNamespace envelope = "http://schemas.xmlsoap.org/soap/envelope/";

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, Cancel cancel)
    {
        var message = Mtom.Read(await request.Content!.ReadAsByteArrayAsync(cancel), ContentType(request.Content));
        var subRequests = message.Envelope.Descendants(soap + "SubRequest").ToList();
        if (subRequests.FirstOrDefault(_ => (string?) _.Attribute("Type") == "Coauth") is { } coauth)
        {
            return await sharedLock.Coauth(request, coauth, () => base.SendAsync(request, cancel), cancel);
        }

        await sharedLock.Apply(cancel);
        var cell = subRequests.SingleOrDefault(_ => (string?) _.Attribute("Type") == "Cell");
        if (cell == null)
        {
            return await base.SendAsync(request, cancel);
        }

        var data = cell.Element(soap + "SubRequestData")!;
        var fssHttpB = FssHttpBRequest.Read(message.Binary(data)!.Value);
        switch (fssHttpB.SubRequests.Single())
        {
            case QueryChangesRequest query:
                return await LeaveOutKnownMappings(await base.SendAsync(request, cancel), query.Knowledge, cancel);
            case PutChangesRequest put:
                if (await ReachesMissing(fssHttpB, put))
                {
                    return NotFound(request, put, (string) cell.Attribute("SubRequestToken")!);
                }

                var response = await base.SendAsync(request, cancel);
                var bytes = await response.Content.ReadAsByteArrayAsync(cancel);
                if ((string?) data.Attribute("Coalesce") == "true" &&
                    Applied(Mtom.Read(bytes, ContentType(response.Content))))
                {
                    await Coalesce();
                }

                return response;
            default:
                return await base.SendAsync(request, cancel);
        }
    }

    public static string? ContentType(HttpContent content)
    {
        if (content.Headers.NonValidated.TryGetValues("Content-Type", out var values))
        {
            return values.ToString();
        }

        return null;
    }

    static IEnumerable<XElement> BinaryData(XDocument document) =>
        document.Descendants(soap + "SubResponseData").Where(_ => _.Element(Mtom.Include) != null);

    static bool Applied(MtomMessage message) =>
        message.Envelope.Descendants(soap + "SubResponse").Single().Attribute("ErrorCode")?.Value == "Success" &&
        BinaryData(message.Envelope).Single() is var data &&
        FssHttpBResponse.Read(message.Binary(data)!.Value).SubResponses.Single() is PutChangesResponse;

    /// <summary>
    /// The answer with the Storage Index of its Query Changes reduced to the mappings the client's knowledge lacks.
    /// </summary>
    static async Task<HttpResponseMessage> LeaveOutKnownMappings(HttpResponseMessage response, Knowledge? knowledge, Cancel cancel)
    {
        var message = Mtom.Read(await response.Content.ReadAsByteArrayAsync(cancel), ContentType(response.Content));
        var known = SerialNumberSet.Of(knowledge);
        var writer = new MtomWriter();
        foreach (var data in BinaryData(message.Envelope).ToList())
        {
            var fssHttpB = FssHttpBResponse.Read(message.Binary(data)!.Value);
            if (fssHttpB is { SubResponses: [QueryChangesResponse { StorageIndex.IsNull: false } answer], DataElements: { } package })
            {
                fssHttpB = fssHttpB with
                {
                    DataElements = new(
                        package.Elements
                            .Select(_ =>
                            {
                                if (_ is StorageIndex index && index.Id == answer.StorageIndex)
                                {
                                    return index with
                                    {
                                        Entries = index.Entries.Where(_ => !known.Contains(_.MappingSerialNumber)).ToList()
                                    };
                                }

                                return _;
                            })
                            .ToList())
                };
            }

            data.RemoveNodes();
            data.Add(writer.Include(fssHttpB.ToArray()));
        }

        response.Dispose();
        return Answer(response.RequestMessage, writer, message.Envelope.Root!);
    }

    async Task<CellState> Content() =>
        (await host.Service<FssHttpCells>().GetContent(fileId))!.State;

    /// <summary>
    /// Whether the Storage Index of the put, or its expected one, reaches a data element neither the package nor the
    /// server has.
    /// </summary>
    async Task<bool> ReachesMissing(FssHttpBRequest request, PutChangesRequest put)
    {
        var current = (await Content()).Storage!;
        var package = request.DataElements?.Elements ?? [];
        foreach (var id in (ExtendedGuid[]) [put.StorageIndex, put.ExpectedStorageIndex])
        {
            if (id.IsNull)
            {
                continue;
            }

            try
            {
                if (current.With(package, id).HasMissing())
                {
                    return true;
                }
            }
            catch (FssHttpDException)
            {
                return true;
            }
        }

        return false;
    }

    static HttpResponseMessage NotFound(HttpRequestMessage request, PutChangesRequest put, string token)
    {
        var writer = new MtomWriter();
        var fssHttpB = new FssHttpBResponse(
            [new FailedSubResponse(put.RequestId, RequestType.PutChanges, ResponseError.Cell(CellErrorCode.ReferencedDataElementNotFound))]);
        var answer = Envelope(
            new XElement(
                soap + "SubResponse",
                new XAttribute("SubRequestToken", token),
                new XAttribute("ErrorCode", "CellRequestFail"),
                new XElement(soap + "SubResponseData", writer.Include(fssHttpB.ToArray()))));
        return Answer(request, writer, answer);
    }

    /// <summary>
    /// The answer to a Request of one sub-request.
    /// </summary>
    public static XElement Envelope(XElement subResponse) =>
        new(
            envelope + "Envelope",
            new XAttribute(XNamespace.Xmlns + "s", envelope.NamespaceName),
            new XElement(
                envelope + "Body",
                new XElement(soap + "ResponseVersion", new XAttribute("Version", "2"), new XAttribute("MinorVersion", "3")),
                new XElement(
                    soap + "ResponseCollection",
                    new XElement(
                        soap + "Response",
                        new XAttribute("RequestToken", "1"),
                        subResponse))));

    public static HttpResponseMessage Answer(HttpRequestMessage? request, MtomWriter writer, XElement answer)
    {
        var body = writer.Write(answer);
        var content = new ByteArrayContent(body.Body);
        content.Headers.TryAddWithoutValidation("Content-Type", body.ContentType);
        return new(HttpStatusCode.OK)
        {
            Content = content,
            RequestMessage = request
        };
    }

    /// <summary>
    /// Replaces the revision the save made with one of the server's own, of the same bytes: new Object Groups, Revision
    /// Manifest and Cell Manifest, under the Storage Index and Storage Manifest the server had, all with Serial Numbers
    /// the client has not seen, but the Storage Manifest mapping, which is unchanged.
    /// </summary>
    async Task Coalesce()
    {
        var cells = host.Service<FssHttpCells>();
        var cell = (await cells.GetContent(fileId))!;
        var storage = cell.State.Storage!;
        var ids = cell.State.Ids();
        var own = FileCell.Write(FileCell.Read(storage).Root.ToArray(), null, ids, ChunkingOptions.Default);
        var manifest = storage.StorageIndex.Entries.OfType<StorageIndexManifestMapping>().Single();
        var index = new StorageIndex(
            storage.StorageIndexId,
            ids.NewSerialNumber(),
            own.Storage.StorageIndex.Entries
                .Select(_ =>
                {
                    if (_ is StorageIndexManifestMapping)
                    {
                        return manifest;
                    }

                    return _;
                })
                .ToList());
        var elements = own.Added
            .Where(_ => _ is not StorageIndex and not StorageManifest)
            .Append(storage.Get<StorageManifest>(manifest.MappingId))
            .Append(index);
        var state = cell.State with
        {
            Storage = CellStorage.Create(elements, index.Id),
            NextId = ids.Next
        };
        if (await cells.TryUpdate(fileId, FssHttpCells.ContentPartition, cell.Version, state) == null)
        {
            throw new InvalidOperationException("The cell changed while it was coalesced");
        }
    }
}
