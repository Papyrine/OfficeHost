/// <summary>
/// The shared lock of one document as SharePoint Server 2016 keeps it, where OfficeHost keeps it otherwise
/// (docs/fsshttp-notes.md, "A browser page takes the shared lock"), for the <see cref="SharePointCells"/> of the
/// document's clients, on the host's clock. OfficeHost's coauthoring session holds the lock and answers the Coauth
/// requests; this keeps each client in the session only as long as SharePoint would, and changes the answers where
/// SharePoint answers otherwise:
/// - a join or refresh keeps the client for its <c>Timeout</c> rounded down to whole minutes, or for longer when it asked
///   for longer before. Once that passed, the client is taken out of the session, and the lock goes with the last one.
///   OfficeHost keeps a client an hour at least, and <c>GetCoauthoringStatus</c> keeps it there, not here;
/// - a client whose refreshes come less than 30 seconds after its join or refresh before is dropped at the sixth: that
///   refresh, and every join or refresh of the client after, is answered <c>Success</c> with <c>LockType</c> and
///   <c>CoauthStatus</c> <c>None</c>, and keeps it no longer. It stays in the session, holding the lock, until its time
///   is up, but no longer counts as coauthoring. SharePoint dropped a client refreshing every 20 seconds at its sixth
///   refresh, some two minutes in, and kept one refreshing every 40 seconds: the 30 seconds and the sixth are this
///   stand-in's rule for that, not one SharePoint is known to follow;
/// - <c>GetCoauthoringStatus</c> answers <c>Alone</c> with nobody else in the session, also to a client that is not in
///   it, where OfficeHost answers <c>None</c> with nobody in it, as SharePoint Server SE does.
/// </summary>
sealed class SharePointLock(TestServerHost host, string fileId)
{
    static XNamespace soap = "http://schemas.microsoft.com/sharepoint/soap/";

    static readonly TimeSpan fast = TimeSpan.FromSeconds(30);
    const int dropAt = 6;

    TimeProvider time = host.Service<TimeProvider>();
    SemaphoreSlim gate = new(1, 1);
    Dictionary<string, Member> members = new(StringComparer.Ordinal);
    HashSet<string> dropped = new(StringComparer.Ordinal);

    /// <summary>
    /// The lock of the document once the clients whose time is up are out of the session: OfficeHost's, with the expiry
    /// SharePoint gives the shared lock, the latest of its clients'.
    /// </summary>
    public async Task<OfficeLock?> Lock(Cancel cancel = default)
    {
        await gate.WaitAsync(cancel);
        try
        {
            await Expire(cancel);
            var current = await host.Service<IOfficeLockStore>().Get(fileId, cancel);
            if (current == null ||
                members.Count == 0)
            {
                return current;
            }

            return current with
            {
                Expires = members.Values.Max(_ => _.Expires)
            };
        }
        finally
        {
            gate.Release();
        }
    }

    /// <summary>
    /// Takes the clients whose time is up out of the session, before a request that is not a Coauth one.
    /// </summary>
    public async Task Apply(Cancel cancel)
    {
        await gate.WaitAsync(cancel);
        try
        {
            await Expire(cancel);
        }
        finally
        {
            gate.Release();
        }
    }

    /// <summary>
    /// Answers a request with a Coauth sub-request as SharePoint Server 2016 does: <paramref name="send"/> sends it to
    /// OfficeHost, unless it is the join or refresh of a client SharePoint dropped.
    /// </summary>
    public async Task<HttpResponseMessage> Coauth(HttpRequestMessage request, XElement subRequest, Func<Task<HttpResponseMessage>> send, Cancel cancel)
    {
        await gate.WaitAsync(cancel);
        try
        {
            await Expire(cancel);
            var data = subRequest.Element(soap + "SubRequestData")!;
            var type = (string?) data.Attribute("CoauthRequestType");
            var clientId = (string?) data.Attribute("ClientID") ?? "";
            var token = (string) subRequest.Attribute("SubRequestToken")!;
            var now = time.GetUtcNow();
            var locking = type is "JoinCoauthoring" or "RefreshCoauthoring";
            if (locking &&
                Dropped(clientId, type, now))
            {
                return SharePointCells.Answer(
                    request,
                    new(),
                    SharePointCells.Envelope(
                        new XElement(
                            soap + "SubResponse",
                            new XAttribute("SubRequestToken", token),
                            new XAttribute("ErrorCode", "Success"),
                            new XAttribute("HResult", "0"),
                            new XElement(soap + "SubResponseData", new XAttribute("LockType", "None"), new XAttribute("CoauthStatus", "None")))));
            }

            var response = await send();
            var message = Mtom.Read(await response.Content.ReadAsByteArrayAsync(cancel), SharePointCells.ContentType(response.Content));
            var subResponse = message.Envelope.Descendants(soap + "SubResponse").Single(_ => (string?) _.Attribute("SubRequestToken") == token);
            if ((string?) subResponse.Attribute("ErrorCode") == "Success")
            {
                if (locking)
                {
                    Keep(clientId, (int) data.Attribute("Timeout")!, now);
                }
                else if (type == "ExitCoauthoring")
                {
                    members.Remove(clientId);
                }
            }

            var answer = subResponse.Element(soap + "SubResponseData");
            var status = (string?) answer?.Attribute("CoauthStatus");
            var sharePoint = Status(type, clientId, status);
            if (sharePoint == status)
            {
                return response;
            }

            answer!.SetAttributeValue("CoauthStatus", sharePoint);
            response.Dispose();
            return SharePointCells.Answer(request, new(), message.Envelope.Root!);
        }
        finally
        {
            gate.Release();
        }
    }

    /// <summary>
    /// Whether SharePoint dropped the client, at this refresh or before.
    /// </summary>
    bool Dropped(string clientId, string? type, DateTimeOffset now)
    {
        if (dropped.Contains(clientId))
        {
            return true;
        }

        if (type != "RefreshCoauthoring" ||
            !members.TryGetValue(clientId, out var member))
        {
            return false;
        }

        member.FastRefreshes = now - member.Last < fast ? member.FastRefreshes + 1 : 0;
        member.Last = now;
        if (member.FastRefreshes < dropAt)
        {
            return false;
        }

        dropped.Add(clientId);
        return true;
    }

    /// <summary>
    /// Keeps the client for the whole minutes of its timeout from now, unless it asked for longer before.
    /// </summary>
    void Keep(string clientId, int seconds, DateTimeOffset now)
    {
        var expires = now + TimeSpan.FromMinutes(seconds / 60);
        if (!members.TryGetValue(clientId, out var member))
        {
            members[clientId] = new()
            {
                Expires = expires,
                Last = now
            };
            return;
        }

        member.Last = now;
        if (expires > member.Expires)
        {
            member.Expires = expires;
        }
    }

    /// <summary>
    /// The CoauthStatus SharePoint answers for OfficeHost's: <c>Alone</c> when the others in the session were all
    /// dropped, and to a <c>GetCoauthoringStatus</c> with nobody in it.
    /// </summary>
    string? Status(string? type, string clientId, string? status)
    {
        if (status == "Coauthoring" &&
            !members.Keys.Any(_ => _ != clientId && !dropped.Contains(_)))
        {
            return "Alone";
        }

        if (type == "GetCoauthoringStatus" &&
            status == "None")
        {
            return "Alone";
        }

        return status;
    }

    /// <summary>
    /// Takes the clients whose time is up out of OfficeHost's session: the lock goes with the last.
    /// </summary>
    async Task Expire(Cancel cancel)
    {
        var now = time.GetUtcNow();
        var lapsed = members
            .Where(_ => _.Value.Expires <= now)
            .Select(_ => _.Key)
            .ToHashSet(StringComparer.Ordinal);
        if (lapsed.Count == 0)
        {
            return;
        }

        foreach (var clientId in lapsed)
        {
            members.Remove(clientId);
        }

        var result = await host.Service<CoauthSessions>().Change(
            fileId,
            _ => new("Success", _ with
            {
                Clients = _.Clients.Where(_ => !lapsed.Contains(_.ClientId)).ToList(),
                Editors = _.Editors.Where(_ => !lapsed.Contains(_.ClientId)).ToList()
            }),
            null,
            cancel);
        if (result.ErrorCode != "Success")
        {
            throw new InvalidOperationException($"The session of {fileId} did not change: {result.ErrorCode}");
        }
    }

    sealed class Member
    {
        public DateTimeOffset Expires;
        public DateTimeOffset Last;
        public int FastRefreshes;
    }
}
