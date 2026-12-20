/// <summary>
/// <see cref="CellStorageClient"/> against the desktop site of OfficeHost, as a browser editor would use it on
/// SharePoint: the shared lock, the open, the save against the Storage Index of the open, and the exit as the page goes.
/// </summary>
public class CellStorageClientTests
{
    static readonly TimeSpan timeout = TimeSpan.FromMinutes(30);

    static byte[] Zip(string text) => Zips.Create(("word/document.xml", Zips.Text(text)), ("large.bin", Zips.Random(10_000, 1)));

    static async Task<(TestServerHost Host, string FileId, string Token)> Start(byte[]? content = null, TimeProvider? time = null)
    {
        var host = await TestServerHost.Start(time: time);
        await File.WriteAllBytesAsync(host.PathOf("doc.docx"), content ?? Zip("start"));
        var (fileId, token) = await host.Open("doc.docx");
        return (host, fileId, token);
    }

    /// <summary>
    /// A client of the site of a token, on the client of the host: the service as the HttpClient's BaseAddress relative
    /// URL, the document by the name of the file in the site.
    /// </summary>
    static CellStorageClient Client(TestServerHost host, string token, TimeProvider? time = null) =>
        new(host.Client, $"/fsshttp/{token}/_vti_bin/cellstorage.svc/CellStorageService", $"http://localhost/fsshttp/{token}/doc.docx", time);

    static Task<byte[]> FileOf(TestServerHost host) =>
        File.ReadAllBytesAsync(host.PathOf("doc.docx"));

    static Task<OfficeLock?> LockOf(TestServerHost host, string fileId) =>
        host.Service<IOfficeLockStore>().Get(fileId);

    /// <summary>
    /// Join, alone, open, save, save again, open again to the bytes saved, exit: the shared lock is Word's, and it goes
    /// with the exit.
    /// </summary>
    [Test]
    public async Task JoinOpenSaveExit()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var client = Client(host, token);
        await Assert.That(client.ServiceUrl).IsEqualTo($"http://localhost/fsshttp/{token}/_vti_bin/cellstorage.svc/CellStorageService");
        await Assert.That(client.ClientId).Matches("^\\{[0-9A-F-]{36}\\}$");

        var join = await client.JoinAsync(timeout);
        await Assert.That(join.Succeeded).IsTrue();
        await Assert.That(join.LockType).IsEqualTo(CellLockType.SchemaLock);
        await Assert.That(join.CoauthStatus).IsEqualTo(CoauthStatus.Alone);
        await Assert.That(join.TransitionId).IsNotNull();
        await Assert.That(client.HoldsLock).IsTrue();
        await Assert.That((await LockOf(host, fileId))!.Id).IsEqualTo($"fsshttp-schema:{CellStorageClient.WordSchemaLockId}");

        var status = await client.StatusAsync();
        await Assert.That(status.Succeeded).IsTrue();
        await Assert.That(status.CoauthStatus).IsEqualTo(CoauthStatus.Alone);
        await Assert.That(status.Lock).IsEqualTo(new(CellLockType.SchemaLock, "29358ec1-e813-4793-8e70-ed0344e7b73c", "Alice"));

        await Assert.That((await client.OpenAsync()).SameAs(Zip("start"))).IsTrue();
        await Assert.That(client.IsOpen).IsTrue();
        await Assert.That(await client.SaveAsync(Zip("edited"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("edited"))).IsTrue();
        // against the server's revision of the save, which the client queries first; and the same bytes again, not put
        await Assert.That(await client.SaveAsync(Zip("edited twice"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That(await client.SaveAsync(Zip("edited twice"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("edited twice"))).IsTrue();
        await Assert.That((await client.OpenAsync()).SameAs(Zip("edited twice"))).IsTrue();
        await Assert.That((await Client(host, token).OpenAsync()).SameAs(Zip("edited twice"))).IsTrue();

        var exit = await client.ExitAsync();
        await Assert.That(exit.Succeeded).IsTrue();
        await Assert.That(client.HoldsLock).IsFalse();
        await Assert.That(client.LockExpires).IsNull();
        await Assert.That(await LockOf(host, fileId)).IsNull();
        var after = await Client(host, token).StatusAsync();
        await Assert.That(after.CoauthStatus).IsEqualTo(CoauthStatus.None);
        await Assert.That(after.Lock).IsEqualTo(new(CellLockType.None, null, null));
        // and a save after the exit is not sent
        await Assert.That(await client.SaveAsync(Zip("after the exit"))).IsEqualTo(new(SaveOutcome.Lapsed));
        await Assert.That((await FileOf(host)).SameAs(Zip("edited twice"))).IsTrue();
    }

    /// <summary>
    /// The example of the readme.
    /// </summary>
    [Test]
    public async Task Usage()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var http = host.Client;
        var serviceUrl = $"/fsshttp/{token}/_vti_bin/cellstorage.svc/CellStorageService";
        var documentUrl = $"http://localhost/fsshttp/{token}/doc.docx";
        var edited = Zip("edited");

        // begin-snippet: CellStorageClient
        // the cell storage service of the document's web ({web}/_vti_bin/cellstorage.svc/CellStorageService),
        // the document's absolute URL, and an HttpClient that sends the user's sign-in cookie
        var client = new CellStorageClient(http, serviceUrl, documentUrl);

        // the shared lock of Word and Office for the web: not Alone when they edit the document too, and
        // FileAlreadyLockedOnServer, with the holder in the ErrorMessage, when another lock holds it.
        // Locked, not only Succeeded: SharePoint can answer Success giving no lock
        var join = await client.JoinAsync(TimeSpan.FromMinutes(30));
        var editable = join is
        {
            Locked: true,
            CoauthStatus: CoauthStatus.Alone
        };

        // the file, which the next save is against
        var bytes = await client.OpenAsync();

        // Saved; CoherencyFailure when another saved since the open or the last save (open again);
        // Lapsed when the client no longer holds the lock (join again); Failed, with the ErrorCode
        // and ErrorMessage. Each save queries the server's file first, its last save as the server
        // keeps it, and is against that
        var save = await client.SaveAsync(edited);

        // within the timeout of the join; Lapsed once it passed, without taking the lock again, or
        // when the server answers with no lock
        var refresh = await client.RefreshAsync();

        // as the page goes away, for fetch with keepalive: POST exit.Body to exit.Url with exit.Headers
        var exit = client.ExitRequest();

        // or, while the page is there
        await client.ExitAsync();
        // end-snippet

        await Assert.That(editable).IsTrue();
        await Assert.That(bytes.SameAs(Zip("start"))).IsTrue();
        await Assert.That(save.Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That(refresh.Outcome).IsEqualTo(RefreshOutcome.Refreshed);
        await Assert.That(exit.Headers.Count).IsEqualTo(2);
        await Assert.That(await LockOf(host, fileId)).IsNull();
        await Assert.That((await FileOf(host)).SameAs(edited)).IsTrue();
    }

    /// <summary>
    /// A second client joining, as Word opening the document after the browser editor: the session is no longer
    /// <c>Alone</c>, for either.
    /// </summary>
    [Test]
    public async Task SecondClient_NotAlone()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var bobToken = await host.Token(TestServerHost.Access(fileId, userId: "bob"));
        var alice = Client(host, token);
        var bob = Client(host, bobToken);
        await Assert.That((await alice.JoinAsync(timeout)).CoauthStatus).IsEqualTo(CoauthStatus.Alone);

        var join = await bob.JoinAsync(timeout);
        await Assert.That(join.Succeeded).IsTrue();
        await Assert.That(join.CoauthStatus).IsEqualTo(CoauthStatus.Coauthoring);
        await Assert.That((await alice.StatusAsync()).CoauthStatus).IsEqualTo(CoauthStatus.Coauthoring);
        var refresh = await alice.RefreshAsync();
        await Assert.That(refresh.Outcome).IsEqualTo(RefreshOutcome.Refreshed);
        await Assert.That(refresh.CoauthStatus).IsEqualTo(CoauthStatus.Coauthoring);

        // the lock stays with the one left
        await bob.ExitAsync();
        await Assert.That((await alice.StatusAsync()).CoauthStatus).IsEqualTo(CoauthStatus.Alone);
        await Assert.That(await LockOf(host, fileId)).IsNotNull();
    }

    /// <summary>
    /// Another client saving after the open makes the save a coherency failure, found by the query before the put, which
    /// is not sent; opened again, the client saves.
    /// </summary>
    [Test]
    public async Task OtherSavedFirst_CoherencyFailure()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var bobToken = await host.Token(TestServerHost.Access(fileId, userId: "bob"));
        var alice = Client(host, token);
        var bob = Client(host, bobToken);
        await alice.JoinAsync(timeout);
        await bob.JoinAsync(timeout);
        await alice.OpenAsync();
        await bob.OpenAsync();
        await Assert.That((await bob.SaveAsync(Zip("bob"))).Outcome).IsEqualTo(SaveOutcome.Saved);

        var save = await alice.SaveAsync(Zip("alice"));
        await Assert.That(save.Outcome).IsEqualTo(SaveOutcome.CoherencyFailure);
        await Assert.That(save.ErrorCode).IsNull();
        await Assert.That(save.ErrorMessage).IsEqualTo($"http://localhost/fsshttp/{token}/doc.docx changed since the client opened or last saved it: open it again");
        await Assert.That((await FileOf(host)).SameAs(Zip("bob"))).IsTrue();
        // still refused until opened again
        await Assert.That((await alice.SaveAsync(Zip("alice"))).Outcome).IsEqualTo(SaveOutcome.CoherencyFailure);

        await Assert.That((await alice.OpenAsync()).SameAs(Zip("bob"))).IsTrue();
        await Assert.That((await alice.SaveAsync(Zip("alice"))).Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That((await FileOf(host)).SameAs(Zip("alice"))).IsTrue();
    }

    /// <summary>
    /// Another client saving between the query of a save and its put: the server refuses the put with a coherency
    /// failure, and the file stays the other's.
    /// </summary>
    [Test]
    public async Task OtherSavedBeforePut_CoherencyFailure()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var bob = Client(host, await host.Token(TestServerHost.Access(fileId, userId: "bob")));
        var hook = new PutHook(host.CreateHandler());
        using var http = new HttpClient(hook);
        var alice = SiteClient(http, token);
        await alice.JoinAsync(timeout);
        await bob.JoinAsync(timeout);
        await alice.OpenAsync();
        await bob.OpenAsync();
        hook.Before = async () => await Assert.That((await bob.SaveAsync(Zip("bob"))).Outcome).IsEqualTo(SaveOutcome.Saved);

        var save = await alice.SaveAsync(Zip("alice"));
        await Assert.That(save).IsEqualTo(new(SaveOutcome.CoherencyFailure, "CellRequestFail", "Cell error 12 (CoherencyFailure)"));
        await Assert.That((await FileOf(host)).SameAs(Zip("bob"))).IsTrue();
        await Assert.That((await alice.SaveAsync(Zip("alice"))).Outcome).IsEqualTo(SaveOutcome.CoherencyFailure);
    }

    /// <summary>
    /// A save whose answer is lost after the server applied it throws; the next save finds the file of that save on the
    /// server, takes it for the client's, and saves, where it would otherwise be a coherency failure.
    /// </summary>
    [Test]
    public async Task AnswerLost_SavesAfter()
    {
        var (host, _, token) = await Start();
        await using var _ = host;
        var hook = new PutHook(host.CreateHandler());
        using var http = new HttpClient(hook);
        var client = SiteClient(http, token);
        await client.JoinAsync(timeout);
        await client.OpenAsync();

        hook.LoseAnswer = true;
        await Assert.ThrowsAsync<HttpRequestException>(() => client.SaveAsync(Zip("lost")));
        await Assert.That((await FileOf(host)).SameAs(Zip("lost"))).IsTrue();
        await Assert.That(await client.SaveAsync(Zip("after"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("after"))).IsTrue();
        await Assert.That(await client.SaveAsync(Zip("after again"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("after again"))).IsTrue();
    }

    /// <summary>
    /// A client of the site of a token through a handler of the test's own.
    /// </summary>
    static CellStorageClient SiteClient(HttpClient http, string token, TimeProvider? time = null) =>
        new(http, $"http://localhost/fsshttp/{token}/_vti_bin/cellstorage.svc/CellStorageService", $"http://localhost/fsshttp/{token}/doc.docx", time);

    /// <summary>
    /// Saves twice against a server that keeps a save its own way, as SharePoint Server 2016 does
    /// (<see cref="SharePointCells"/>): each save is against the server's revision of the one before, which the client
    /// queries first, not against its copy of what it sent, which SharePoint refused with Cell error 16 (referenced data
    /// element not found). Opened again, by the client or another, the file is the one saved.
    /// </summary>
    [Test]
    public async Task SharePoint_SaveTwice()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var sharePoint = new SharePointLock(host, fileId);
        using var http = new HttpClient(new SharePointCells(host, fileId, sharePoint));
        var client = SiteClient(http, token);
        await client.JoinAsync(timeout);
        await Assert.That((await client.OpenAsync()).SameAs(Zip("start"))).IsTrue();

        await Assert.That(await client.SaveAsync(Zip("first"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That(await client.SaveAsync(Zip("second"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("second"))).IsTrue();
        await Assert.That(await client.SaveAsync(Zip("third"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("third"))).IsTrue();
        await Assert.That((await client.OpenAsync()).SameAs(Zip("third"))).IsTrue();
        using var other = new HttpClient(new SharePointCells(host, fileId, sharePoint));
        await Assert.That((await SiteClient(other, token).OpenAsync()).SameAs(Zip("third"))).IsTrue();
    }

    /// <summary>
    /// Opens again after a save, against a server that answers as SharePoint Server 2016: the Storage Index of the answer
    /// has only the mappings that changed, the Storage Manifest mapping not among them, and the client merges them into
    /// the Storage Index it holds rather than taking it for the whole. Then saves against what it read.
    /// </summary>
    [Test]
    public async Task SharePoint_OpenAfterSave()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        using var http = new HttpClient(new SharePointCells(host, fileId, new(host, fileId)));
        var client = SiteClient(http, token);
        await client.JoinAsync(timeout);
        await client.OpenAsync();
        await Assert.That((await client.SaveAsync(Zip("saved"))).Outcome).IsEqualTo(SaveOutcome.Saved);

        await Assert.That((await client.OpenAsync()).SameAs(Zip("saved"))).IsTrue();
        await Assert.That((await client.OpenAsync()).SameAs(Zip("saved"))).IsTrue();
        await Assert.That((await client.SaveAsync(Zip("saved again"))).Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That((await FileOf(host)).SameAs(Zip("saved again"))).IsTrue();
    }

    /// <summary>
    /// Another client saving after the client's save, against a server that answers as SharePoint Server 2016: the
    /// client's next save finds by its query that the file is not the one it saved, and is a coherency failure that puts
    /// nothing, rather than a save over the other's (or Cell error 16, against its copy of what it sent). Opened again,
    /// it has the other's file, and saves.
    /// </summary>
    [Test]
    public async Task SharePoint_OtherSavedBetween_CoherencyFailure()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var sharePoint = new SharePointLock(host, fileId);
        using var aliceHttp = new HttpClient(new SharePointCells(host, fileId, sharePoint));
        using var bobHttp = new HttpClient(new SharePointCells(host, fileId, sharePoint));
        var alice = SiteClient(aliceHttp, token);
        var bob = SiteClient(bobHttp, await host.Token(TestServerHost.Access(fileId, userId: "bob")));
        await alice.JoinAsync(timeout);
        await bob.JoinAsync(timeout);
        await alice.OpenAsync();
        await Assert.That((await alice.SaveAsync(Zip("alice"))).Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That((await bob.OpenAsync()).SameAs(Zip("alice"))).IsTrue();
        await Assert.That((await bob.SaveAsync(Zip("bob"))).Outcome).IsEqualTo(SaveOutcome.Saved);

        var save = await alice.SaveAsync(Zip("alice again"));
        await Assert.That(save.Outcome).IsEqualTo(SaveOutcome.CoherencyFailure);
        await Assert.That(save.ErrorCode).IsNull();
        await Assert.That((await FileOf(host)).SameAs(Zip("bob"))).IsTrue();
        await Assert.That((await alice.SaveAsync(Zip("alice again"))).Outcome).IsEqualTo(SaveOutcome.CoherencyFailure);

        await Assert.That((await alice.OpenAsync()).SameAs(Zip("bob"))).IsTrue();
        await Assert.That((await alice.SaveAsync(Zip("alice again"))).Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That((await FileOf(host)).SameAs(Zip("alice again"))).IsTrue();
    }

    /// <summary>
    /// A server that keeps a lock for whole minutes, the timeout rounded down, as SharePoint Server 2016 does
    /// (<see cref="SharePointLock"/>): a join for 90 seconds is kept a minute, and the client counts a minute. Once it
    /// passed, the lock is gone and the client holds none, though SharePoint still answers it <c>Alone</c>. Its refresh
    /// is not sent, as SharePoint would take it as a join, hiding that the document was free, and a save is not sent.
    /// </summary>
    [Test]
    public async Task SharePoint_WholeMinutes()
    {
        var time = new ManualTime();
        var (host, fileId, token) = await Start(time: time);
        await using var _ = host;
        var sharePoint = new SharePointLock(host, fileId);
        using var http = new HttpClient(new SharePointCells(host, fileId, sharePoint));
        var client = SiteClient(http, token, time);
        await Assert.That((await client.JoinAsync(TimeSpan.FromSeconds(90))).Locked).IsTrue();
        await client.OpenAsync();
        var minute = time.Now + TimeSpan.FromMinutes(1);
        await Assert.That((await sharePoint.Lock())!.Expires).IsEqualTo(minute);
        await Assert.That(client.LockExpires).IsEqualTo(minute);

        time.Advance(TimeSpan.FromSeconds(70));
        await Assert.That(await sharePoint.Lock()).IsNull();
        await Assert.That(client.HoldsLock).IsFalse();
        var status = await client.StatusAsync();
        await Assert.That(status.CoauthStatus).IsEqualTo(CoauthStatus.Alone);
        await Assert.That(status.Lock).IsEqualTo(new(CellLockType.None, null, null));
        await Assert.That((await client.RefreshAsync()).Outcome).IsEqualTo(RefreshOutcome.Lapsed);
        await Assert.That(await sharePoint.Lock()).IsNull();
        await Assert.That(await client.SaveAsync(Zip("lapsed"))).IsEqualTo(new(SaveOutcome.Lapsed));
        await Assert.That((await FileOf(host)).SameAs(Zip("start"))).IsTrue();

        await Assert.That((await client.JoinAsync(TimeSpan.FromSeconds(90))).Locked).IsTrue();
        await Assert.That(await client.SaveAsync(Zip("joined again"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("joined again"))).IsTrue();
    }

    /// <summary>
    /// How long a lock lasts, known before the join: the whole minutes of the timeout, from one, which the join asks for
    /// and counts.
    /// </summary>
    [Test]
    public async Task LockLasts_WholeMinutes()
    {
        await Assert.That(CellStorageClient.LockLasts(TimeSpan.FromSeconds(60))).IsEqualTo(TimeSpan.FromMinutes(1));
        await Assert.That(CellStorageClient.LockLasts(TimeSpan.FromSeconds(119.9))).IsEqualTo(TimeSpan.FromMinutes(1));
        await Assert.That(CellStorageClient.LockLasts(TimeSpan.FromSeconds(2580))).IsEqualTo(TimeSpan.FromMinutes(43));
        await Assert.That(CellStorageClient.LockLasts(TimeSpan.FromSeconds(int.MaxValue))).IsEqualTo(TimeSpan.FromMinutes(int.MaxValue / 60));
        Assert.Throws<ArgumentOutOfRangeException>(() => CellStorageClient.LockLasts(TimeSpan.FromSeconds(59.9)));
        Assert.Throws<ArgumentOutOfRangeException>(() => CellStorageClient.LockLasts(TimeSpan.FromSeconds(int.MaxValue + 1d)));

        var time = new ManualTime();
        var (host, _, token) = await Start(time: time);
        await using var _ = host;
        var client = Client(host, token, time);
        var joined = time.Now;
        await Assert.That((await client.JoinAsync(TimeSpan.FromSeconds(150))).Locked).IsTrue();
        await Assert.That(client.LockExpires).IsEqualTo(joined + CellStorageClient.LockLasts(TimeSpan.FromSeconds(150)));
    }

    /// <summary>
    /// A client refreshing every 20 seconds, which SharePoint Server 2016 drops from the session at its sixth refresh
    /// (<see cref="SharePointLock"/>, docs/fsshttp-notes.md): it answers that refresh, and the client's joins after,
    /// <c>Success</c> with <c>LockType</c> and <c>CoauthStatus</c> <c>None</c>, and refreshes nothing. The refresh is
    /// lapsed, the join not locked, and a save is not sent, though the server would take it. The lock runs out at the
    /// expiry of the last refresh SharePoint kept. A new client of the same user, joining before that, takes the lock
    /// alone, and keeps it refreshing every 40 seconds.
    /// </summary>
    [Test]
    public async Task SharePoint_RefreshedTooOften_Dropped()
    {
        var time = new ManualTime();
        var (host, fileId, token) = await Start(time: time);
        await using var _ = host;
        var sharePoint = new SharePointLock(host, fileId);
        using var http = new HttpClient(new SharePointCells(host, fileId, sharePoint));
        var client = SiteClient(http, token, time);
        var minute = TimeSpan.FromMinutes(1);
        await Assert.That((await client.JoinAsync(minute)).Locked).IsTrue();
        await client.OpenAsync();
        for (var refresh = 1; refresh <= 5; refresh++)
        {
            time.Advance(TimeSpan.FromSeconds(20));
            await Assert.That((await client.RefreshAsync()).Outcome).IsEqualTo(RefreshOutcome.Refreshed);
        }

        var kept = time.Now + minute;
        time.Advance(TimeSpan.FromSeconds(20));
        var dropped = await client.RefreshAsync();
        await Assert.That(dropped).IsEqualTo(new(RefreshOutcome.Lapsed, CoauthStatus.None, "Success"));
        await Assert.That(client.HoldsLock).IsFalse();
        await Assert.That(client.LockExpires).IsNull();
        await Assert.That((await sharePoint.Lock())!.Expires).IsEqualTo(kept);
        await Assert.That(await client.SaveAsync(Zip("dropped"))).IsEqualTo(new(SaveOutcome.Lapsed));

        var join = await client.JoinAsync(minute);
        await Assert.That(join.Succeeded).IsTrue();
        await Assert.That(join.LockType).IsEqualTo(CellLockType.None);
        await Assert.That(join.Locked).IsFalse();
        await Assert.That(client.HoldsLock).IsFalse();
        await Assert.That((await client.RefreshAsync()).Outcome).IsEqualTo(RefreshOutcome.Lapsed);
        await Assert.That(await client.SaveAsync(Zip("dropped"))).IsEqualTo(new(SaveOutcome.Lapsed));
        await Assert.That((await FileOf(host)).SameAs(Zip("start"))).IsTrue();
        await Assert.That((await sharePoint.Lock())!.Expires).IsEqualTo(kept);

        time.Advance(TimeSpan.FromSeconds(20));
        var again = SiteClient(http, token, time);
        var rejoin = await again.JoinAsync(minute);
        await Assert.That(rejoin.Locked).IsTrue();
        await Assert.That(rejoin.CoauthStatus).IsEqualTo(CoauthStatus.Alone);
        await again.OpenAsync();
        for (var refresh = 1; refresh <= 8; refresh++)
        {
            time.Advance(TimeSpan.FromSeconds(40));
            await Assert.That((await again.RefreshAsync()).Outcome).IsEqualTo(RefreshOutcome.Refreshed);
        }

        await Assert.That(await again.SaveAsync(Zip("joined again"))).IsEqualTo(new(SaveOutcome.Saved));
        await Assert.That((await FileOf(host)).SameAs(Zip("joined again"))).IsTrue();
        await again.ExitAsync();
        await Assert.That(await sharePoint.Lock()).IsNull();
    }

    /// <summary>
    /// A refresh after the timeout of the join passed reports the lock as lapsed, without taking it again, and a save
    /// is not sent: the server let the lock go, and another could have taken the document meanwhile. A join takes it
    /// again.
    /// </summary>
    [Test]
    public async Task Refresh_AfterTimeout_Lapsed()
    {
        var time = new ManualTime();
        var (host, fileId, token) = await Start(time: time);
        await using var _ = host;
        var client = Client(host, token, time);
        await client.JoinAsync(timeout);
        await client.OpenAsync();
        await Assert.That(client.LockExpires).IsEqualTo(time.Now + timeout);
        time.Advance(TimeSpan.FromMinutes(20));
        await Assert.That((await client.RefreshAsync()).Outcome).IsEqualTo(RefreshOutcome.Refreshed);
        await Assert.That(client.LockExpires).IsEqualTo(time.Now + timeout);

        // past the timeout of the join, and past the hour the service keeps a client
        time.Advance(TimeSpan.FromHours(2));
        await Assert.That(await LockOf(host, fileId)).IsNull();
        await Assert.That(client.HoldsLock).IsFalse();
        var refresh = await client.RefreshAsync();
        await Assert.That(refresh).IsEqualTo(new(RefreshOutcome.Lapsed, CoauthStatus.Unknown));
        await Assert.That(await LockOf(host, fileId)).IsNull();
        await Assert.That(await client.SaveAsync(Zip("lapsed"))).IsEqualTo(new(SaveOutcome.Lapsed));
        await Assert.That((await FileOf(host)).SameAs(Zip("start"))).IsTrue();

        await Assert.That((await client.JoinAsync(timeout)).Succeeded).IsTrue();
        await Assert.That((await client.SaveAsync(Zip("joined again"))).Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That((await FileOf(host)).SameAs(Zip("joined again"))).IsTrue();
    }

    /// <summary>
    /// A lock the server let go before the client's clock says so, and another took: the refresh and the save are
    /// refused with the lock of the other, and reported as lapsed. A join is then refused, with the holder named.
    /// </summary>
    [Test]
    public async Task LockTakenByAnother_Lapsed()
    {
        var time = new ManualTime();
        var (host, fileId, token) = await Start(time: time);
        await using var _ = host;
        // the client's clock does not move
        var client = Client(host, token, new ManualTime());
        await client.JoinAsync(TimeSpan.FromHours(2));
        await client.OpenAsync();
        time.Advance(TimeSpan.FromHours(3));
        using (var wopi = await host.Post(fileId, token, "LOCK", ("X-WOPI-Lock", "wopi-lock")))
        {
            await Assert.That(wopi.StatusCode).IsEqualTo(HttpStatusCode.OK);
        }

        await Assert.That(client.HoldsLock).IsTrue();
        var save = await client.SaveAsync(Zip("refused"));
        await Assert.That(save.Outcome).IsEqualTo(SaveOutcome.Lapsed);
        await Assert.That(save.ErrorCode).IsEqualTo("FileAlreadyLockedOnServer");
        await Assert.That(client.HoldsLock).IsFalse();
        await Assert.That((await FileOf(host)).SameAs(Zip("start"))).IsTrue();

        await Assert.That((await client.JoinAsync(timeout)).ErrorCode).IsEqualTo("FileAlreadyLockedOnServer");
        await Assert.That(client.HoldsLock).IsFalse();
        await Assert.That((await client.RefreshAsync()).Outcome).IsEqualTo(RefreshOutcome.Lapsed);
    }

    /// <summary>
    /// A refresh the server refuses with the lock of another: lapsed, with the server's error.
    /// </summary>
    [Test]
    public async Task Refresh_LockTakenByAnother_Lapsed()
    {
        var time = new ManualTime();
        var (host, fileId, token) = await Start(time: time);
        await using var _ = host;
        var client = Client(host, token, new ManualTime());
        await client.JoinAsync(TimeSpan.FromHours(2));
        time.Advance(TimeSpan.FromHours(3));
        using (await host.Post(fileId, token, "LOCK", ("X-WOPI-Lock", "wopi-lock")))
        {
        }

        var refresh = await client.RefreshAsync();
        await Assert.That(refresh.Outcome).IsEqualTo(RefreshOutcome.Lapsed);
        await Assert.That(refresh.ErrorCode).IsEqualTo("FileAlreadyLockedOnServer");
        await Assert.That(client.LockExpires).IsNull();
    }

    /// <summary>
    /// The exit as plain values, posted as a browser's <c>fetch</c> would post them as the page goes away: the session
    /// ends, and the lock with it.
    /// </summary>
    [Test]
    public async Task ExitRequest_EndsSession()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        var client = Client(host, token);
        await client.JoinAsync(timeout);
        await Assert.That(await LockOf(host, fileId)).IsNotNull();

        var exit = client.ExitRequest();
        await Assert.That(exit.Url).IsEqualTo(client.ServiceUrl);
        await Assert.That(exit.Headers.Keys).IsEquivalentTo(["Content-Type", "SOAPAction"]);
        await Assert.That(exit.Headers["SOAPAction"]).IsEqualTo("\"http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest\"");
        await Assert.That(exit.Headers["Content-Type"]).StartsWith("multipart/related; type=\"application/xop+xml\"; boundary=\"urn:uuid:");
        await Assert.That(exit.Body).StartsWith("\r\n--urn:uuid:");
        await Assert.That(exit.Body).Contains($"CoauthRequestType=\"ExitCoauthoring\" SchemaLockID=\"{CellStorageClient.WordSchemaLockId}\" ClientID=\"{client.ClientId}\"");
        // it changes nothing on the client
        await Assert.That(client.HoldsLock).IsTrue();

        using var request = new HttpRequestMessage(HttpMethod.Post, exit.Url);
        request.Content = new StringContent(exit.Body);
        request.Content.Headers.Remove("Content-Type");
        foreach (var (name, value) in exit.Headers)
        {
            if (!request.Headers.TryAddWithoutValidation(name, value))
            {
                request.Content.Headers.TryAddWithoutValidation(name, value);
            }
        }

        using var response = await host.Client.SendAsync(request);
        await Assert.That(response.StatusCode).IsEqualTo(HttpStatusCode.OK);
        await Assert.That(await response.Content.ReadAsStringAsync()).Contains("ErrorCode=\"Success\"");
        await Assert.That(await LockOf(host, fileId)).IsNull();
        await Assert.That((await Client(host, token).StatusAsync()).CoauthStatus).IsEqualTo(CoauthStatus.None);
    }

    /// <summary>
    /// A document larger than the maximum of a Query Changes answer opens in partial answers, as Word opens it.
    /// </summary>
    [Test]
    public async Task Open_InPartialAnswers()
    {
        var file = Zips.Create(CompressionLevel.NoCompression, ("a.bin", Zips.Random(3_000_000, 1)), ("b.bin", Zips.Random(3_000_000, 2)));
        var (host, _, token) = await Start(file);
        await using var _ = host;
        var handler = new Forwarding(host.CreateHandler());
        using var http = new HttpClient(handler);
        var client = new CellStorageClient(http, $"http://localhost/fsshttp/{token}/_vti_bin/cellstorage.svc/CellStorageService", $"http://localhost/fsshttp/{token}/doc.docx");
        await Assert.That((await client.OpenAsync()).SameAs(file)).IsTrue();
        await Assert.That(handler.Requests).IsGreaterThan(1);

        await client.JoinAsync(timeout);
        var edited = Zips.Create(CompressionLevel.NoCompression, ("a.bin", Zips.Random(3_000_000, 1)), ("b.bin", Zips.Random(3_000_000, 3)));
        await Assert.That((await client.SaveAsync(edited)).Outcome).IsEqualTo(SaveOutcome.Saved);
        await Assert.That((await FileOf(host)).SameAs(edited)).IsTrue();
    }

    /// <summary>
    /// The refusals a browser editor shows: a join while a WOPI client holds the document, a join with read-only access,
    /// and a save before the open; and a join for less than a minute.
    /// </summary>
    [Test]
    public async Task Refusals()
    {
        var (host, fileId, token) = await Start();
        await using var _ = host;
        using (await host.Post(fileId, token, "LOCK", ("X-WOPI-Lock", "wopi-lock")))
        {
        }

        var client = Client(host, token);
        var join = await client.JoinAsync(timeout);
        await Assert.That(join.Succeeded).IsFalse();
        await Assert.That(join.ErrorCode).IsEqualTo("FileAlreadyLockedOnServer");
        await Assert.That(join.LockType).IsEqualTo(CellLockType.None);
        await Assert.That(client.HoldsLock).IsFalse();
        await Assert.That((await client.StatusAsync()).Lock!.Type).IsEqualTo(CellLockType.ExclusiveLock);
        using (await host.Post(fileId, token, "UNLOCK", ("X-WOPI-Lock", "wopi-lock")))
        {
        }

        var readOnly = await host.Token(TestServerHost.Access(fileId, Mode.ReadOnly));
        await Assert.That((await Client(host, readOnly).JoinAsync(timeout)).ErrorCode).IsEqualTo("FileUnauthorizedAccess");

        await Assert.ThrowsAsync<InvalidOperationException>(() => client.SaveAsync(Zip("not open")));
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => client.JoinAsync(TimeSpan.Zero));
        // SharePoint Server 2016 refuses a lock of less than a minute (LockRequestFail)
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => client.JoinAsync(TimeSpan.FromSeconds(59)));
    }

    /// <summary>
    /// An answer that comes in small pieces, as SharePoint Server 2016's WCF flushes it write by write, chunked: read
    /// whole.
    /// </summary>
    [Test]
    public async Task ChunkedAnswer()
    {
        var (host, _, token) = await Start();
        await using var _ = host;
        using var http = new HttpClient(new Forwarding(host.CreateHandler(), trickle: true));
        var client = new CellStorageClient(http, $"http://localhost/fsshttp/{token}/_vti_bin/cellstorage.svc/CellStorageService", $"http://localhost/fsshttp/{token}/doc.docx");
        await Assert.That((await client.JoinAsync(timeout)).CoauthStatus).IsEqualTo(CoauthStatus.Alone);
        await Assert.That((await client.OpenAsync()).SameAs(Zip("start"))).IsTrue();
        await Assert.That((await client.SaveAsync(Zip("chunked"))).Outcome).IsEqualTo(SaveOutcome.Saved);
    }

    /// <summary>
    /// What is not a cell storage answer fails as such: an HTTP error, a page that is not SOAP (as SharePoint's error
    /// page after its redirect), a SOAP fault, and a Request refused as a whole, whose error each sub-request takes.
    /// </summary>
    [Test]
    public async Task NotAnAnswer()
    {
        Func<HttpResponseMessage> answer = () => new(HttpStatusCode.OK);
        using var http = new HttpClient(new Answering(() => answer()));
        var client = new CellStorageClient(http, "https://sharepoint/_vti_bin/cellstorage.svc/CellStorageService", "https://sharepoint/Documents/doc.docx");

        answer = () => new(HttpStatusCode.Unauthorized);
        var unauthorized = await Assert.ThrowsAsync<CellStorageException>(() => client.JoinAsync(timeout));
        await Assert.That(unauthorized!.StatusCode).IsEqualTo(HttpStatusCode.Unauthorized);

        answer = () => new(HttpStatusCode.OK)
        {
            Content = new StringContent("<html><body>Sorry, something went wrong</body>", Encoding.UTF8, "text/html")
        };
        await Assert.ThrowsAsync<CellStorageException>(() => client.JoinAsync(timeout));

        answer = () => new(HttpStatusCode.OK)
        {
            Content = new StringContent("""<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body><s:Fault><faultcode>s:Client</faultcode><faultstring>Bad request</faultstring></s:Fault></s:Body></s:Envelope>""", Encoding.UTF8, "text/xml")
        };
        var fault = await Assert.ThrowsAsync<CellStorageException>(() => client.StatusAsync());
        await Assert.That(fault!.Message).Contains("Bad request");

        answer = () => new(HttpStatusCode.OK)
        {
            Content = new StringContent("""<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body><ResponseVersion Version="2" MinorVersion="3" xmlns="http://schemas.microsoft.com/sharepoint/soap/"/><ResponseCollection WebUrl="https://sharepoint" xmlns="http://schemas.microsoft.com/sharepoint/soap/"><Response Url="https://sharepoint/Documents/doc.docx" RequestToken="1" ErrorCode="FileNotExistsOrCannotBeCreated" ErrorMessage="No such file" HealthScore="0"/></ResponseCollection></s:Body></s:Envelope>""", Encoding.UTF8, "text/xml")
        };
        var status = await client.StatusAsync();
        await Assert.That(status.ErrorCode).IsEqualTo("FileNotExistsOrCannotBeCreated");
        await Assert.That(status.ErrorMessage).IsEqualTo("No such file");
        await Assert.That(status.Lock).IsNull();
        var open = await Assert.ThrowsAsync<CellStorageException>(() => client.OpenAsync());
        await Assert.That(open!.ErrorCode).IsEqualTo("FileNotExistsOrCannotBeCreated");
    }

    /// <summary>
    /// For the next save (a Cell sub-request with <c>Coalesce</c>), once: runs <see cref="Before"/> before sending it on,
    /// and with <see cref="LoseAnswer"/>, throws once the server answered, as a connection lost.
    /// </summary>
    sealed class PutHook(HttpMessageHandler inner) : DelegatingHandler(inner)
    {
        public Func<Task>? Before;
        public bool LoseAnswer;

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, Cancel cancel)
        {
            if (!Encoding.UTF8.GetString(await request.Content!.ReadAsByteArrayAsync(cancel)).Contains("Coalesce=\"true\""))
            {
                return await base.SendAsync(request, cancel);
            }

            if (Before is { } before)
            {
                Before = null;
                await before();
            }

            var response = await base.SendAsync(request, cancel);
            if (LoseAnswer)
            {
                LoseAnswer = false;
                response.Dispose();
                throw new HttpRequestException("The connection was lost");
            }

            return response;
        }
    }

    sealed class Answering(Func<HttpResponseMessage> answer) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, Cancel cancel) =>
            Task.FromResult(answer());
    }

    /// <summary>
    /// Sends through another client, counting the requests; with <paramref name="trickle"/>, the answer comes a few
    /// bytes at a time.
    /// </summary>
    sealed class Forwarding(HttpMessageHandler inner, bool trickle = false) : DelegatingHandler(inner)
    {
        public int Requests;

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, Cancel cancel)
        {
            Interlocked.Increment(ref Requests);
            var response = await base.SendAsync(request, cancel);
            if (!trickle)
            {
                return response;
            }

            var content = new StreamContent(new Trickle(await response.Content.ReadAsByteArrayAsync(cancel)));
            foreach (var header in response.Content.Headers)
            {
                content.Headers.TryAddWithoutValidation(header.Key, header.Value);
            }

            content.Headers.ContentLength = null;
            response.Content = content;
            return response;
        }
    }

    /// <summary>
    /// A stream that reads at most 7 bytes at a time.
    /// </summary>
    sealed class Trickle(byte[] data) : MemoryStream(data)
    {
        public override int Read(byte[] buffer, int offset, int count) =>
            base.Read(buffer, offset, Math.Min(count, 7));

        public override int Read(Span<byte> buffer) =>
            base.Read(buffer[..Math.Min(buffer.Length, 7)]);

        public override ValueTask<int> ReadAsync(Memory<byte> buffer, Cancel cancel = default) =>
            base.ReadAsync(buffer[..Math.Min(buffer.Length, 7)], cancel);

        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, Cancel cancel) =>
            base.ReadAsync(buffer, offset, Math.Min(count, 7), cancel);
    }
}
