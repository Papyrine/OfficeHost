/// <summary>
/// The access a test opens a file with.
/// </summary>
public enum Mode
{
    /// <summary>
    /// Write, write relative and rename.
    /// </summary>
    Edit,

    ReadOnly,

    /// <summary>
    /// Read only, and no download.
    /// </summary>
    ViewOnly
}

/// <summary>
/// An application with the WOPI endpoints on a <see cref="TestServer"/>, over a temporary <see cref="FileSystemStorage"/>.
/// </summary>
sealed class TestServerHost : IAsyncDisposable
{
    public const string SigningKey = "the signing key of the tests, long enough";

    TempDirectory folder = new();
    WebApplication app = null!;

    public HttpClient Client { get; private set; } = null!;

    public string StoragePath => Path.Combine(folder, "storage");

    public FileSystemStorage Storage { get; private set; } = null!;

    public TestLog Log { get; } = new();

    /// <summary>
    /// Answers the outgoing requests, as those of the WOPI discovery.
    /// </summary>
    public Func<HttpRequestMessage, Task<HttpResponseMessage>>? Http { get; set; }

    /// <param name="configure">Changes the options, after the defaults of the tests.</param>
    /// <param name="time">The clock of the application, the system one by default.</param>
    /// <param name="wrapStorage">Decorates the storage, to simulate storage behaviours.</param>
    /// <param name="userInfo">Whether an <see cref="IOfficeUserInfoStore"/> is registered.</param>
    /// <param name="kestrel">Runs on Kestrel, on a free local port, rather than on a TestServer.</param>
    /// <param name="endpoints">Maps endpoints of its own, after those of OfficeHost.</param>
    public static async Task<TestServerHost> Start(Action<OfficeHostOptions>? configure = null, TimeProvider? time = null, Func<IOfficeStorage, IOfficeStorage>? wrapStorage = null, bool userInfo = true, Action<IServiceCollection>? services = null, bool kestrel = false, Action<WebApplication>? endpoints = null)
    {
        var host = new TestServerHost();
        await host.Init(configure, time, wrapStorage, userInfo, services, kestrel, endpoints);
        return host;
    }

    async Task Init(Action<OfficeHostOptions>? configure, TimeProvider? time, Func<IOfficeStorage, IOfficeStorage>? wrapStorage, bool userInfo, Action<IServiceCollection>? configureServices, bool kestrel, Action<WebApplication>? endpoints)
    {
        Directory.CreateDirectory(StoragePath);
        Storage = new(StoragePath);
        var builder = WebApplication.CreateSlimBuilder();
        if (kestrel)
        {
            builder.WebHost.UseUrls("http://127.0.0.1:0");
        }
        else
        {
            builder.WebHost.UseTestServer();
        }

        builder.Logging.ClearProviders();
        builder.Logging.SetMinimumLevel(LogLevel.Debug);
        builder.Logging.AddProvider(Log);
        var services = builder.Services;
        if (time != null)
        {
            services.AddSingleton(time);
        }

        services.AddSingleton(wrapStorage?.Invoke(Storage) ?? Storage);
        // the files themselves, as a shadow's documents are in them (FileSystemShadowDocuments)
        services.AddSingleton(Storage);
        if (userInfo)
        {
            services.AddSingleton<IOfficeUserInfoStore, MemoryUserInfoStore>();
        }

        services.AddOfficeHost(
            options =>
            {
                options.SigningKey = SigningKey;
                options.BaseUrl = "http://localhost";
                options.HostEditUrl = (file, _) => $"https://app/edit/{file.Id}";
                options.HostViewUrl = (file, _) => $"https://app/view/{file.Id}";
                configure?.Invoke(options);
            });
        services.AddHttpClient(OfficeHostOptions.HttpClientName)
            .ConfigurePrimaryHttpMessageHandler(() => new Handler(this));
        configureServices?.Invoke(services);
        app = builder.Build();
        app.MapOfficeHost();
        app.MapFssHttp();
        app.MapGroup("/pages").MapOfficePages(PageAccess);
        endpoints?.Invoke(app);
        await app.StartAsync();
        if (kestrel)
        {
            var address = app.Services.GetRequiredService<IServer>().Features.Get<IServerAddressesFeature>()!.Addresses.First();
            Client = new()
            {
                BaseAddress = new(address)
            };
            return;
        }

        Client = app.GetTestClient();
    }

    /// <summary>
    /// The access of the pages of <see cref="OfficeHostExtensions.MapOfficePages"/>: refused for a file id of
    /// <c>forbidden</c>.
    /// </summary>
    static ValueTask<OfficeAccess?> PageAccess(HttpContext context, string fileId, string action)
    {
        if (fileId == "forbidden")
        {
            return ValueTask.FromResult<OfficeAccess?>(null);
        }

        return ValueTask.FromResult<OfficeAccess?>(Access(fileId));
    }

    /// <summary>
    /// Records the exchanges of <see cref="Client"/> from now on to a folder, as one user (<see cref="RecordingHandler"/>).
    /// </summary>
    public void Record(string folder, string user = "alice")
    {
        var previous = Client;
        Client = new(new RecordingHandler(folder, user, Service<TimeProvider>())
        {
            InnerHandler = app.GetTestServer().CreateHandler()
        })
        {
            BaseAddress = previous.BaseAddress
        };
        previous.Dispose();
    }

    /// <summary>
    /// A handler that sends to the TestServer, for an <see cref="HttpClient"/> of a test's own.
    /// </summary>
    public HttpMessageHandler CreateHandler() =>
        app.GetTestServer().CreateHandler();

    public T Service<T>()
        where T : notnull =>
        app.Services.GetRequiredService<T>();

    public string PathOf(string path) =>
        Path.Combine(StoragePath, path.TrimStart('/'));

    public async ValueTask DisposeAsync()
    {
        Client.Dispose();
        await app.StopAsync();
        await app.DisposeAsync();
        folder.Dispose();
    }

    public static OfficeAccess Access(string fileId, Mode mode = Mode.Edit, string userId = "alice", bool anonymous = false) =>
        new(fileId, userId)
        {
            UserName = anonymous ? null : char.ToUpperInvariant(userId[0]) + userId[1..],
            IsAnonymous = anonymous,
            CanWrite = mode == Mode.Edit,
            CanWriteRelative = mode == Mode.Edit,
            CanRename = mode == Mode.Edit,
            ViewOnly = mode == Mode.ViewOnly
        };

    /// <summary>
    /// The id of a file of the storage, and an access token to it.
    /// </summary>
    public async Task<(string FileId, string Token)> Open(string path, Mode mode = Mode.Edit, string userId = "alice", bool anonymous = false)
    {
        var fileId = Storage.GetFileId(path.TrimStart('/'));
        return (fileId, await Token(Access(fileId, mode, userId, anonymous)));
    }

    public async Task<string> Token(OfficeAccess access) =>
        (await Service<IOfficeTokens>().Issue(access)).Value;

    public Task<HttpResponseMessage> Post(string fileId, string token, string operation, params (string Name, string Value)[] headers) =>
        Send($"/wopi/files/{fileId}", token, null, [("X-WOPI-Override", operation), .. headers]);

    public Task<HttpResponseMessage> PutFile(string fileId, string token, string content, params (string Name, string Value)[] headers) =>
        Send($"/wopi/files/{fileId}/contents", token, content, headers);

    async Task<HttpResponseMessage> Send(string path, string token, string? content, (string Name, string Value)[] headers)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, $"{path}?access_token={token}");
        request.Content = new StringContent(content ?? "");
        foreach (var (name, value) in headers)
        {
            request.Headers.TryAddWithoutValidation(name, value);
        }

        return await Client.SendAsync(request);
    }

    sealed class Handler(TestServerHost host) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, Cancel cancellationToken)
        {
            if (host.Http == null)
            {
                throw new HttpRequestException($"Unreachable {request.RequestUri}");
            }

            return host.Http(request);
        }
    }
}