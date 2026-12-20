#  <img src="/src/icon.png" height="30px"> OfficeHost

[![Build](https://github.com/Papyrine/OfficeHost/actions/workflows/build.yml/badge.svg)](https://github.com/Papyrine/OfficeHost/actions/workflows/build.yml) [![NuGet Status](https://img.shields.io/nuget/v/OfficeHost.svg?label=OfficeHost)](https://www.nuget.org/packages/OfficeHost/)

The host side of the Office document protocols as a library for ASP.NET Core. Add it to a web application, and the files of any storage the application has open, edit and save in:

* the clients of the Web Application Open Platform Interface ([WOPI](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/online/)): Collabora Online, ONLYOFFICE, Microsoft 365 for the web.
* desktop Word, Excel and PowerPoint, through the cell storage service that SharePoint uses ([MS-FSSHTTP]), with coauthoring in Word and PowerPoint.


## How it works

OfficeHost is the host: it runs in the application, over the application's storage, and answers the requests of the programs that edit the files. Those are of two kinds:

* the WOPI clients, editors that run as applications of their own (Collabora Online in a container, Microsoft 365 for the web in Microsoft's cloud, Morph in an ASP.NET Core application). The browser opens the editor, and the editor calls back the WOPI endpoints of the host.
* desktop Word, Excel and PowerPoint, which open a file from OfficeHost as from a SharePoint site.

```mermaid
flowchart TD
  browser([Browser])
  subgraph app["The application"]
    pages["The application's pages<br>MapOfficePages, OfficeLauncher"]
    subgraph officehost["OfficeHost: the host"]
      wopi["/wopi/files/{fileId}<br>MapOfficeHost"]
      fsshttp["/fsshttp/{token}/{name}<br>MapFssHttp"]
    end
    stores[("IOfficeStorage<br>IOfficeLockStore<br>IFssHttpStore")]
  end
  subgraph clients["WOPI clients: the editors"]
    o365["Microsoft 365 for the web"]
    collabora["Collabora Online"]
    onlyoffice["ONLYOFFICE"]
    morph["Morph"]
  end
  desktop["Desktop Word, Excel, PowerPoint"]
  browser --> pages
  pages -- "reads the discovery" --> clients
  browser -- "opens the editor with a token" --> clients
  clients -- "WOPI" --> wopi
  browser -- "ms-word: link" --> desktop
  desktop -- "MS-FSSHTTP" --> fsshttp
  wopi --> stores
  fsshttp --> stores
```


### In a WOPI client:

1. A user opens a document in the application. The application asks `OfficeLauncher` for the URL of the editor and a WOPI access token, scoped to that file and user.
2. The page of the application posts the token to the editor URL, usually in an iframe.
3. The editor calls the WOPI endpoints the library maps (`/wopi/files/{fileId}`) to read the file metadata, lock the file, and get and save its content. The library checks the token and the locks, and goes to the storage of the application through `IOfficeStorage`.

```mermaid
sequenceDiagram
  participant B as Browser
  participant A as Application
  participant C as WOPI client
  participant H as OfficeHost
  participant S as IOfficeStorage
  B->>A: GET /edit/{fileId}
  A->>A: the user's access to the file (OfficeAccess)
  A->>C: GET /hosting/discovery (cached for an hour)
  A-->>B: the host page, a form with the access token
  B->>C: POST the token to the editor URL, in an iframe
  C->>H: CheckFileInfo, GET /wopi/files/{fileId}
  H->>S: the file's name, size and version
  C->>H: Lock, GetFile
  H->>S: the content
  C-->>B: the editor
  Note over B,C: the users edit
  C->>H: PutFile, RefreshLock
  H->>S: the saved content
  C->>H: Unlock, when the last user closes
  Note over H: each request: the token (IOfficeTokens),<br>the proof (X-WOPI-Proof), the lock (IOfficeLockStore)
```

Several users editing a file share one session of the WOPI client, which merges their edits and holds one lock: see [wopi-concurrency.md](docs/wopi-concurrency.md).


### In desktop Office:

1. The application asks `OfficeLauncher.LaunchDesktop` for an `ms-word:` (or `ms-excel:`, `ms-powerpoint:`) link to the file, holding an access token in its URL.
2. Office calls the sites the library maps (`/fsshttp/{token}/{name}`) as it calls a SharePoint site: it syncs the file in chunks, takes or shares its lock, and coauthors with the other users. The library keeps the file in `IOfficeStorage`, the lock in `IOfficeLockStore`, and the state of the sync in `IFssHttpStore`.

```mermaid
sequenceDiagram
  participant B as Browser
  participant A as Application
  participant W as Word
  participant H as OfficeHost
  participant S as The stores
  B->>A: GET /desktop/{fileId}
  A-->>B: an ms-word: link to /fsshttp/{token}/{name}
  B->>W: opens the link
  W->>H: OPTIONS, the site
  W->>H: cellstorage.svc, JoinCoauthoring and Cell queries
  H->>S: the shared lock (IOfficeLockStore), the cells (IFssHttpStore)
  H-->>W: Alone, or Coauthoring with the others
  Note over W,H: Excel takes an exclusive lock instead, and does not coauthor
  loop while the file is open
    W->>H: alone, sharedaccess.asmx IsOnlyClient
    W->>H: coauthoring, GetCoauthoringStatus and Cell queries
  end
  W->>H: cellstorage.svc, Cell Put Changes (a save)
  H->>S: the file (IOfficeStorage)
  W->>H: cellstorage.svc, ExitCoauthoring (the close)
  H->>S: the lock released, once the last user left
```


## Features

* The WOPI file operations: CheckFileInfo, GetFile, PutFile, Lock, GetLock, RefreshLock, Unlock, UnlockAndRelock, PutRelativeFile, RenameFile, DeleteFile, PutUserInfo. Conformance to [MS-WOPI] is tested section by section, and Microsoft's WOPI validator passes.
* Access tokens that grant a user's access to one file: signed tokens out of the box, or any token scheme through `IOfficeTokens`.
* The discovery of the WOPI clients, to launch their actions and validate the proof keys of their requests (`X-WOPI-Proof`).
* Pluggable storage and locks: `FileSystemStorage` and `MemoryLockStore` are included.
* Desktop Office: Word, Excel and PowerPoint open, edit and save files through the cell storage service of SharePoint ([MS-FSSHTTP]), Word and PowerPoint with the shared lock and coauthoring, Excel with an exclusive lock. See [Desktop Office](#desktop-office).
* A client of the cell storage service, with no ASP.NET Core, for a browser editor on SharePoint to take Word's shared lock and save under it. See [Cell storage client](#cell-storage-client).


## Usage

The code below is from [the sample](#sample), which imports the `OfficeHost` namespace. Register a storage and the services, map the WOPI endpoints and the desktop sites, and add the pages that open a file:

<!-- snippet: Registration -->
<a id='snippet-Registration'></a>
```cs
// the storage of the files, here a folder: implement IOfficeStorage for any other
var storage = new FileSystemStorage(folder);
var services = builder.Services;
services.AddSingleton(storage);
services.AddSingleton<IOfficeStorage>(storage);
// the state of desktop coauthoring, kept in a folder so that a restart does not make desktop Office download it all
var states = Path.Combine(builder.Environment.ContentRootPath, "fsshttp-state");
services.AddSingleton<IFssHttpStore>(new FileSystemFssHttpStore(states));
services.AddOfficeHost(
    options =>
    {
        // SigningKey, BaseUrl and DiscoveryUrls come from appsettings.json
        builder.Configuration.GetSection("OfficeHost").Bind(options);
        // Morph, whose proofs are checked against its discovery
        options.DiscoveryUrls.Add(morphDiscovery);
        // the pages below, which the WOPI client links to, as after a Save As, for the same user
        options.HostEditUrl = (file, access) =>
            $"{appUrl}/edit/{Uri.EscapeDataString(file.Id)}?user={Uri.EscapeDataString(access.UserId)}";
        options.HostViewUrl = (file, access) =>
            $"{appUrl}/view/{Uri.EscapeDataString(file.Id)}?user={Uri.EscapeDataString(access.UserId)}";
        options.OnCheckFileInfo = context =>
        {
            // back to the file list when the user closes the editor
            context.Properties["CloseUrl"] = appUrl;
            context.Properties["BreadcrumbBrandName"] = "OfficeHost sample";
            context.Properties["BreadcrumbBrandUrl"] = appUrl;
            return Task.CompletedTask;
        };
    });

// Morph (Morph.Wopi): its discovery, the page a file opens in, and the proxy and coauthoring sessions its editor,
// the WebAssembly app of OfficeHost.Sample.Morph, reaches the WOPI endpoints through. A session holds the file's
// lock, merges the edits of everyone in it, and saves the file. Morph opens files only for the WOPISrc of the sample
var wopiUrl = new Uri(builder.Configuration["OfficeHost:BaseUrl"] ?? appUrl);
services.AddMorphWopi(options => options.TrustedHosts.Add(wopiUrl.GetLeftPart(UriPartial.Authority)));

// a shadow of SharePoint (docs/shadow.md), when the OfficeHostShadow section has an ApiKey:
// the module in SharePoint posts desktop Office's traffic here, and the shadow replays it
// to this application's OfficeHost and logs how the answers compare. A deployment of its own,
// with storage of its own: SharePoint's documents are written to it
var shadow = !string.IsNullOrEmpty(builder.Configuration["OfficeHostShadow:ApiKey"]);
if (shadow)
{
    // the documents of SharePoint as files of the folder, under their host and path
    services.AddSingleton<IShadowDocuments>(new FileSystemShadowDocuments(storage));
    // the documents Office opened from its cache, or downloaded in parts, from SharePoint, as the
    // application's account
    services.AddHttpClient<IShadowContent, SharePointShadowContent>()
        .ConfigurePrimaryHttpMessageHandler(
            () => new HttpClientHandler
            {
                UseDefaultCredentials = true
            });
    services.AddOfficeHostShadow();
}

var app = builder.Build();
if (shadow)
{
    // where the module posts: /officehost-shadow/exchanges
    app.MapOfficeHostShadow();
}

// the WOPI endpoints the WOPI client calls: /wopi/files/{fileId}
app.MapOfficeHost();
// the pages that open a file in Collabora: /edit/{fileId} and /view/{fileId}
app.MapOfficePages(Access, OnError, collaboraDiscovery);
// the sites desktop Office edits and coauthors files through: /fsshttp/{token}/{name}
app.MapFssHttp();
// Morph's editor, and its endpoints: /hosting/discovery, /morph/wopi/edit and /morph/wopi/view, /morph/wopi/proxy,
// /morph/wopi/session
app.MapStaticAssets();
app.MapMorphWopi();
// the page that opens a Word document in Morph
app.MapGet(
    "/edit-in-morph/{fileId}",
    async (HttpContext context, string fileId, OfficeLauncher launcher) =>
    {
        var access = await Access(context, fileId, "edit");
        var launch = await launcher.Launch(access!, "edit", context.Request, morphDiscovery, context.RequestAborted);
        return launch.HostPage("Morph");
    });
// the page that opens a file in desktop Office, through an ms-word: (or ms-excel:, ms-powerpoint:) link. The user comes
// from ?user= (DemoUser below), and may edit any file: an application decides the access from its permissions, as
// Access below does for the WOPI client
app.MapGet(
    "/desktop/{fileId}",
    async (string fileId, string? user, HttpRequest request, OfficeLauncher launcher) =>
    {
        var access = DemoUser(fileId, user) with
        {
            CanWrite = true,
            // Save As to a new name in the folder
            CanWriteRelative = true,
            // the rename of Office's title bar
            CanRename = true
        };
        var link = await launcher.LaunchDesktop(access, request);
        return Results.Content(SamplePages.Desktop(link), "text/html");
    });
```
<sup><a href='/src/OfficeHost.Sample/Program.cs#L15-L120' title='Snippet source file'>snippet source</a> | <a href='#snippet-Registration' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`MapOfficePages` maps the pages that open a file in a WOPI client, `/edit/{fileId}` and `/view/{fileId}`, and `/editnew/{fileId}` for a new document. The application gives it the access of the user to the file, which only it can decide from its own users and permissions, or null to refuse it with a 403, and optionally its own results for the errors:

<!-- snippet: Launch -->
<a id='snippet-Launch'></a>
```cs
// the user of the demo: the one of ?user=, so that two people can coauthor a file, or demo. An application takes the
// user from its sign-in
static OfficeAccess DemoUser(string fileId, string? user)
{
    if (string.IsNullOrEmpty(user))
    {
        user = "demo";
    }

    return new(fileId, user)
    {
        UserName = $"{char.ToUpperInvariant(user[0])}{user[1..]} User"
    };
}

// the access of the user to the file: an application decides it from its own users and permissions, or returns null to
// refuse it
static ValueTask<OfficeAccess?> Access(HttpContext context, string fileId, string action)
{
    var canWrite = action is "edit" or "editnew";
    var access = DemoUser(fileId, context.Request.Query["user"]) with
    {
        CanWrite = canWrite,
        CanWriteRelative = canWrite,
        CanRename = canWrite
    };
    return ValueTask.FromResult<OfficeAccess?>(access);
}

// a page of the sample when the WOPI client is down, rather than the default 503 text
static IResult? OnError(HttpContext context, Exception exception)
{
    if (exception is OfficeClientUnreachableException)
    {
        return Results.Content(
            SamplePages.Unreachable(exception.Message),
            "text/html",
            statusCode: StatusCodes.Status503ServiceUnavailable);
    }

    return null;
}
```
<sup><a href='/src/OfficeHost.Sample/Program.cs#L152-L195' title='Snippet source file'>snippet source</a> | <a href='#snippet-Launch' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The page is `OfficeLaunch.HostPage()`: a form posts the access token to the editor, in a full-page iframe. An application that puts the editor in a page of its own calls `OfficeLauncher.Launch` itself, and takes the form, the iframe and the script from `HostPageHtml()`. A missing file is a 404, a WOPI client that cannot be reached a 503, and an action no WOPI client offers for the file a 400.

The WOPI clients call back the application: they must reach it at the URL of the request that launched the editor, or at `BaseUrl` when it differs, as when the editor runs in a container or behind a reverse proxy.

A new document is an empty file the application creates in its storage, then opens: with the `editnew` action of the WOPI client (Office for the web and Collabora Online offer it), or in desktop Office. The first save writes it, and a WOPI client's first PutFile needs no lock, as the file is empty:

<!-- snippet: NewDocument -->
<a id='snippet-NewDocument'></a>
```cs
// a new document: an empty file, which the WOPI client (its editnew action) or desktop Office fills on the first save
app.MapPost(
    "/new",
    async (HttpRequest request) =>
    {
        var form = await request.ReadFormAsync();
        var name = SampleFiles.NewName(folder, form["type"].ToString());
        await File.WriteAllBytesAsync(Path.Combine(folder, name), []);
        var fileId = Uri.EscapeDataString(storage.GetFileId(name));
        var page = $"/editnew/{fileId}";
        if (form["open"] == "desktop")
        {
            page = $"/desktop/{fileId}";
        }

        return Results.Redirect(page);
    });
```
<sup><a href='/src/OfficeHost.Sample/Program.cs#L122-L140' title='Snippet source file'>snippet source</a> | <a href='#snippet-NewDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Desktop Office can also Save As: with `CanWriteRelative`, as for the Save As of the WOPI clients, the file is created next to the one being edited, and edited on through the same link.


## Sample

[src/OfficeHost.Sample](src/OfficeHost.Sample) is this setup as a running application: it lists the files of a folder and opens them in Collabora Online, with a host page that loads the editor in an iframe. To try it, start Collabora Online (CODE) in Docker, allowing it to call back the sample. Home mode turns off its welcome dialog, and caps it at 20 connections and 10 documents, which is plenty for trying the sample:

```pwsh
docker run --rm --publish 9980:9980 --add-host host.docker.internal:host-gateway --env "domain=host\.docker\.internal.*" --env "extra_params=--o:ssl.enable=false --o:ssl.termination=false --o:home_mode.enable=true" collabora/code
```

Then run the sample, and open http://localhost:5000:

```pwsh
dotnet run --project src/OfficeHost.Sample
```

It starts with a `Welcome.docx` in `src/OfficeHost.Sample/files`; add files there to open them too, or make a new Word document, Excel workbook or PowerPoint presentation from the top of the list. Edit opens a file with write access, View read only. Desktop Office needs HTTPS: the `desktop` launch profile (`dotnet run --project src/OfficeHost.Sample --launch-profile desktop`) serves it, and `/desktop/{fileId}` opens a file in Word, Excel or PowerPoint. To coauthor a file, open it a second time with "as Bob": in another tab for Collabora or Morph, which show each user where the others are, and from another Windows account or machine for desktop Office (see [fsshttp-checklist.md](docs/fsshttp-checklist.md)). Every page takes the user from `?user=`, `demo` without one. The URLs and the signing key are in its `appsettings.json`: `OfficeHost:BaseUrl` is how Collabora reaches the sample (`host.docker.internal` from the container), and `Sample:AppUrl` how the browser does.

The sample also serves [Morph](https://github.com/Papyrine/Morph), a second WOPI client whose editor runs in the browser as Blazor WebAssembly ([Morph.Wopi](https://www.nuget.org/packages/Morph.Wopi/), with the editor in [src/OfficeHost.Sample.Morph](src/OfficeHost.Sample.Morph)): Edit using Morph opens a Word document in it, with no container. Its discovery is in `DiscoveryUrls` too, so that its proofs are checked, and the pages of `MapOfficePages` are given Collabora's, so that Edit and View open a file in Collabora only. Morph calls the WOPI endpoints from the server at `OfficeHost:BaseUrl`, so `host.docker.internal` has to resolve on the machine, as Docker Desktop makes it. Morph coauthors too (from 1.24.0): the pages editing a file join a session in Morph.Wopi, which holds the file's lock, merges their edits paragraph by paragraph, shows each where the others are, and saves the file.

The sample runs both sides of WOPI: OfficeHost, the host, and Morph.Wopi, the server side of a WOPI client. They meet only through WOPI, as Collabora does from its container: Morph's editor reaches the file through Morph.Wopi's coauthoring session and its proxy, on the server, which call the WOPI endpoints signed with Morph's proof key. OfficeHost itself does not depend on Morph.

```mermaid
flowchart LR
  browser([Browser])
  subgraph sample["OfficeHost.Sample, localhost:5000"]
    pages["The files page, /edit, /view, /editnew,<br>/edit-in-morph, /desktop"]
    subgraph officehost["OfficeHost: the host"]
      wopi["/wopi/files/{fileId}"]
      fsshttp["/fsshttp/{token}/{name}"]
    end
    subgraph morphwopi["Morph.Wopi: a WOPI client"]
      discovery["/hosting/discovery"]
      editor["/morph/wopi/edit and /view<br>the editor, in WebAssembly"]
      proxy["/morph/wopi/proxy"]
      session["/morph/wopi/session<br>the coauthoring sessions"]
    end
    files[("files: FileSystemStorage<br>fsshttp-state: FileSystemFssHttpStore")]
  end
  subgraph docker["Docker, localhost:9980"]
    collabora["Collabora Online"]
  end
  desktop["Desktop Office<br>through the desktop profile, HTTPS"]
  browser --> pages
  pages -- "reads the discovery" --> collabora
  pages -- "reads the discovery" --> discovery
  browser -- "the editor, in an iframe" --> collabora
  browser -- "the editor, in an iframe" --> editor
  browser -- "the file's info" --> proxy
  browser -- "edits and presence" --> session
  collabora -- "WOPI, at OfficeHost:BaseUrl" --> wopi
  proxy -- "WOPI, at OfficeHost:BaseUrl" --> wopi
  session -- "WOPI: the lock and the saves" --> wopi
  desktop -- "MS-FSSHTTP" --> fsshttp
  wopi --> files
  fsshttp --> files
```

## Options

| Option | Default | |
|---|---|---|
| `SigningKey` | | Signs the access tokens, at least 32 characters. Not needed with another `IOfficeTokens`. |
| `PreviousSigningKeys` | | Keys that signed tokens before `SigningKey`, still accepted, to rotate the key. |
| `TokenLifetime` | 10 hours | How long an access token is valid. |
| `LockDuration` | 30 minutes | How long a lock lasts unless refreshed, as [MS-WOPI] sets it. |
| `BaseUrl` | the request's | The URL the WOPI clients reach the application at: WOPISrc is `{BaseUrl}/wopi/files/{fileId}`. |
| `DiscoveryUrls` | | The trusted WOPI clients: their actions are launched, and their proof keys checked. |
| `RequireProof` | false | Refuses requests without `X-WOPI-Proof`, and all requests when there are no `DiscoveryUrls` to validate it with. Collabora Online does not sign its requests. |
| `MaxFileSize` | 512 MB | The largest file PutFile, PutRelativeFile and desktop Office's saves accept, replacing the server's request size limit; null for none. |
| `ServerVersion` | the library's | The `X-WOPI-ServerVersion` of the responses. |
| `HostEditUrl`, `HostViewUrl` | | The pages of the application that open a file, returned by CheckFileInfo and PutRelativeFile. |
| `OnCheckFileInfo` | | Adds or changes CheckFileInfo properties: `CloseUrl`, breadcrumbs, branding, CSPP+ properties. |
| `OnFileSaved` | | Called after a save, by a WOPI client or desktop Office, with the user who saved and the editors: to keep versions or audit. |
| `UrlPlaceholder` | | The values of the placeholders of the action URLs, as `UI_LLCC` or `BUSINESS_USER`; all are dropped without it. |
| `ShareUrl` | | The URL to share a file by, for GetShareUrl; WOPI clients offer no sharing without it. |
| `DesktopPath` | `/fsshttp` | The path of the sites of desktop Office, `MapFssHttp`. |
| `DesktopBaseUrl` | the request's | The URL desktop Office reaches the application at, which runs where the browser does. |


## Access

`OfficeAccess` is what a token grants: a user's access to a file, which the application decides when it launches the editor.

* `CanWrite`: lock, save and delete the file. Without it the file opens read only.
* `CanWriteRelative`: Save As, creating files next to this one, or replacing an unlocked one other than this one.
* `CanRename`: rename the file.
* `ViewOnly`: no download, print or copy, as the WOPI client enforces it: without `RequireProof`, the token alone can still download the file.
* `IsAnonymous`, `UserName`: how the editor shows the user.

The hooks run in the requests of the WOPI client or of desktop Office, which carry no sign-in of the application: `OnCheckFileInfo` and `OnFileSaved` get the `OfficeUser` of the token instead (`Id` and `Name` as the application set `UserId` and `UserName`, and the `Client`, WOPI or desktop), and the `OfficeAccess` the token granted, so the application never has to find and validate the token itself.

The built-in tokens carry the access, signed with `SigningKey`, so they need no storage, but cannot be revoked before they expire; `PreviousSigningKeys` rotates the key without ending the sessions. They are short (about 70 characters, longer with long ids or user names), as desktop Office holds the token in the URL of the file and refuses a Save As to a URL of more than 255 characters; a custom `IOfficeTokens` should keep its tokens short too. To keep tokens in a database, or tie them to the application's sessions, register an `IOfficeTokens`.


## Storage

The storage is the application's: implement `IOfficeStorage` over a database, blob storage or a document management system. File ids are chosen by the storage, and must not change when a file is saved or renamed, as WOPI clients keep using them. A missing file throws `FileNotFoundException`. The storage, the stores below and `IOfficeTokens` can be registered with any lifetime, as scoped for a storage over a database context.

<!-- snippet: IOfficeStorage -->
<a id='snippet-IOfficeStorage'></a>
```cs
public interface IOfficeStorage
{
    /// <summary>
    /// The file, or null when there is none with this id.
    /// </summary>
    Task<OfficeFile?> GetFile(string fileId, Cancel cancel = default);

    /// <summary>
    /// The file of the given name in the folder of the given file, or null when there is none.
    /// </summary>
    Task<OfficeFile?> GetSibling(string fileId, string name, Cancel cancel = default);

    /// <summary>
    /// Opens the content of the file. The caller disposes the stream.
    /// </summary>
    Task<Stream> OpenRead(string fileId, Cancel cancel = default);

    /// <summary>
    /// Replaces the content of the file, returning its new version.
    /// </summary>
    Task<OfficeFile> Write(string fileId, Stream content, Cancel cancel = default);

    /// <summary>
    /// Creates a file of the given name in the folder of the given file. Returns null when a file of that name exists
    /// and <paramref name="overwrite"/> is false; replaces its content otherwise. The name is a legal file name.
    /// </summary>
    Task<OfficeFile?> CreateSibling(
        string fileId,
        string name,
        Stream content,
        bool overwrite,
        Cancel cancel = default);

    /// <summary>
    /// Renames the file, keeping its id. Returns null when a file of that name exists. The name is a legal file name.
    /// </summary>
    Task<OfficeFile?> Rename(string fileId, string name, Cancel cancel = default);

    Task Delete(string fileId, Cancel cancel = default);
}
```
<sup><a href='/src/OfficeHost/Storage/IOfficeStorage.cs#L8-L49' title='Snippet source file'>snippet source</a> | <a href='#snippet-IOfficeStorage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`FileSystemStorage` keeps the files in a folder, for development, tests and single machines. It gives each file an id on first use (`GetFileId("reports/q3.docx")`), kept in a hidden `.wopi` folder so that ids survive renames, and writes through a temporary file so that a save never leaves a partial file.

Locks are kept by an `IOfficeLockStore`. The default `MemoryLockStore` suits a single instance of the application; several instances need a shared store, such as one over Redis or a database, with an atomic compare and exchange. The lock operations pass the `OfficeUser` of the request (the overload of `CompareExchange` with a user, which a store of the two original members gets through its default implementation), and the built-in stores keep it as the `Holder` of the lock `Get` returns, for the application to show who is editing a file; `SqlServerLockStore` keeps it in the HolderId, HolderName and HolderClient columns, to read from the database.

PutUserInfo, where the editors keep per-user data such as the tips a user has seen, is supported when an `IOfficeUserInfoStore` is registered.

The state of desktop coauthoring (the data elements Office syncs, the coauthoring session) is kept by an `IFssHttpStore`: the default `MemoryFssHttpStore` for a single instance, `FileSystemFssHttpStore` for a single machine, or a shared store with an atomic compare and exchange. The file stays in the storage: a lost state only makes Office download the file again. A WOPI DeleteFile deletes the state of the file too; an application that deletes files itself calls `IFssHttpStore.Delete` after them, or the state stays, unused.


### SQL Server

The [OfficeHost.SqlServer](https://www.nuget.org/packages/OfficeHost.SqlServer/) package keeps everything in SQL Server, shared by all the instances of the application: `SqlServerStorage` (the files, in folders the application names, added with `Add(folder, name, ownerId, content)`, which gives the id and throws when the folder has a file of that name, or `TryAdd`, which returns null then), `SqlServerLockStore`, `SqlServerFssHttpStore` and `SqlServerUserInfoStore`. Each can be used alone, or `AddOfficeHostSqlServer` registers them all. The tables are created by [OfficeHost.SqlServer.Install](https://www.nuget.org/packages/OfficeHost.SqlServer.Install/), so the application needs no rights to change the schema; `OfficeHostSqlServerInstaller.GetScript()` gives the script to apply by hand. Both take a schema, `dbo` by default.

<!-- snippet: SqlServer -->
<a id='snippet-SqlServer'></a>
```cs
// once, from a deployment step, with rights to create tables
await OfficeHostSqlServerInstaller.Install(connectionString);

// in the application, before or after AddOfficeHost
builder.Services.AddOfficeHostSqlServer(connectionString);
```
<sup><a href='/src/OfficeHost.SqlServer.Tests/SqlServerTests.cs#L284-L290' title='Snippet source file'>snippet source</a> | <a href='#snippet-SqlServer' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### The tables

<!-- include: sqlserver-tables. path: /docs/sqlserver-tables.include.md -->
```mermaid
erDiagram
  "OfficeHostFiles"["**OfficeHostFiles**"] {
    nvarchar(450) Id pk
    nvarchar(400) Folder
    nvarchar(255) Name
    nvarchar(450) OwnerId
    varbinary(max) Content
    bigint(nullable) Size "computed"
    uniqueidentifier Version
    datetimeoffset LastModified
  }
  "OfficeHostFssHttpStates"["**OfficeHostFssHttpStates**"] {
    nvarchar(442) FileId pk
    uniqueidentifier Partition pk
    nvarchar(max) Version
    varbinary(max) Data
  }
  "OfficeHostLocks"["**OfficeHostLocks**"] {
    nvarchar(450) FileId pk
    nvarchar(1024) LockId
    datetimeoffset Expires
    nvarchar(450)(nullable) HolderId
    nvarchar(max)(nullable) HolderName
    nvarchar(16)(nullable) HolderClient
  }
  "OfficeHostSchemaVersion"["**OfficeHostSchemaVersion**"] {
    int Version
  }
  "OfficeHostUserInfo"["**OfficeHostUserInfo**"] {
    nvarchar(450) UserId pk
    nvarchar(max) Info
  }
```
<!-- endInclude -->

The installer keeps the version of the tables in `OfficeHostSchemaVersion`, and brings older tables up to date: ids, lock ids and versions are in a binary collation, so compared as they are whatever the collation of the database, while folders and names follow it (unique ignoring case with the default one). Content is read in chunks of a statement each, so that a slow download holds no connection nor lock.

The tests of the package run on LocalDB, so on Windows only.


### Azure Blob Storage

The [OfficeHost.AzureBlob](https://www.nuget.org/packages/OfficeHost.AzureBlob/) package keeps the files in a blob container, with no other service: `BlobStorage`, registered by `AddOfficeHostBlobStorage(container)`, over a container that exists. Files are added with `Add(folder, name, ownerId, content)`, which gives the id. A file is the blob `files/{id}`, its folder, name and owner in its metadata, so a rename copies nothing; a small blob per name, created only when missing, keeps names unique in a folder, ignoring case, as folders are compared too. A content that cannot be read twice, as a request body, is kept in a temporary file while it is written. The locks and the state of desktop coauthoring need stores of their own, such as those of OfficeHost.SqlServer on Azure SQL.

The tests of the package run on [Azurite](https://github.com/Azure/Azurite) in Docker, through Testcontainers, or on a storage account when `OFFICEHOST_BLOB_CONNECTION_STRING` is set. The storage tests are shared with OfficeHost.SqlServer (`src/StorageContract`), so both storages behave the same.


## Desktop Office

Desktop Word, Excel and PowerPoint open files as they open those of a SharePoint site: through the cell storage service of [MS-FSSHTTP], which syncs a file in chunks ([MS-FSSHTTPB], [MS-FSSHTTPD]), shares the lock between the users of a coauthoring session, and keeps an editors table.

* `MapFssHttp()` maps the sites: `{DesktopPath}/{token}/{name}` is the URL of a file, the token of `IOfficeTokens` in its path standing for the file and the user, as Office blocks Basic and forms-based sign-in by default.
* `OfficeLauncher.LaunchDesktop(access, request)` gives the link that opens the file: `ms-word:ofe|u|{url}` (or `ms-excel:`, `ms-powerpoint:`; `ofv` without write access).
* Only the Open XML formats are supported (`.docx`, `.docm`, `.dotx`, `.dotm`, `.xlsx`, `.xlsm`, `.xlsb`, `.xltx`, `.xltm`, `.pptx`, `.pptm`, `.potx`, `.potm`, `.ppsx`, `.ppsm`). `LaunchDesktop` refuses the legacy binary formats (`.doc`, `.dot`, `.xls`, `.xlt`, `.ppt`, `.pot`, `.pps`) and `.rtf` with an `InvalidOperationException`: save them in an Open XML format.
* Office can rename the file (from its title bar) through `IOfficeStorage.Rename` when the access has `CanRename`, as for WOPI. Version history is not supported: Office opens, edits and saves without it.
* The lock of desktop editing is a lock of the `IOfficeLockStore`, so WOPI clients and desktop Office do not edit a file at the same time. A file changed outside desktop Office is synced as a new revision, keeping the unchanged chunks.
* Word and PowerPoint coauthor: several users edit a document at once, sharing its lock. Excel does not: the first user to type in a workbook takes an exclusive lock, and Excel tells the others who has it.

The host must use HTTPS with a certificate Windows trusts. A host in the Internet zone opens in Protected View first, as SharePoint Online does. Tested with Word, Excel and PowerPoint for Microsoft 365 16.0.20326 on Windows, with `.docx`, `.xlsx` and `.pptx` files. Notes on what Office does that the specs do not say are in [docs/fsshttp-notes.md](docs/fsshttp-notes.md), how several editors share a file in [docs/fsshttp-concurrency.md](docs/fsshttp-concurrency.md), and the check by hand in [docs/fsshttp-checklist.md](docs/fsshttp-checklist.md).


## Cell storage client

The [OfficeHost.Protocol](https://www.nuget.org/packages/OfficeHost.Protocol/) package is the other side: `CellStorageClient`, a client of the cell storage service of SharePoint (or of OfficeHost) for one document, that does what desktop Word does. It has no ASP.NET Core, and is trimmable, so a browser app such as a Blazor WebAssembly editor can use it from a page of the SharePoint site, with the user's sign-in cookie: it takes the shared lock that Word and Office for the web take, rather than checking the document out, and saves under it.

<!-- snippet: CellStorageClient -->
<a id='snippet-CellStorageClient'></a>
```cs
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
```
<sup><a href='/src/OfficeHost.Tests/Client/CellStorageClientTests.cs#L95-L128' title='Snippet source file'>snippet source</a> | <a href='#snippet-CellStorageClient' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

* **The lock:** `JoinAsync` (Coauth `JoinCoauthoring`), `RefreshAsync`, `StatusAsync` (`GetCoauthoringStatus` and `LockStatus`: who is in the session, and who holds the lock) and `ExitAsync`, under Word's SchemaLockID and a ClientID of the client's own. Whether the client holds the lock is measured on its own clock (`HoldsLock`, `LockExpires`, an optional `TimeProvider`): the server would take a lapsed lock again as a join, hiding that others could have taken and saved the document meanwhile, so a lapsed lock is reported, not refreshed. SharePoint Server 2016 keeps a lock for whole minutes, rounding the timeout down, so the client asks for and counts whole minutes, from one: a join for 90 seconds holds the lock a minute. `CellStorageClient.LockLasts` gives that length before the join, for a caller that plans its refreshes by it. `StatusAsync` answers `Alone` there to a client whose lock lapsed too: whether it holds the lock is `HoldsLock`. A join or refresh answered `Success` that names no lock (`LockType` `None`, as SharePoint Server 2016 answers a client it dropped from the session) holds nothing: the join is not `Locked`, the refresh is `Lapsed`.
* **The document:** `OpenAsync` queries the content (Query Changes), again after each partial answer, as Word does for a large file, and keeps the data elements, the knowledge and the Storage Index. Opened again, it is sent what changed since: SharePoint then sends a Storage Index with only the mappings the client's knowledge lacks, which the client merges into the one it holds, mapping by mapping. `SaveAsync` puts the whole file as the next revision (Put Changes, `Coalesce`, `CoauthVersioning`, `GetFileProps`, `BypassLockID`, `SchemaLockID`) expecting the server to have the Storage Index the client holds. Unchanged chunks are not sent again, nor a file the server already has.
* **After a save:** SharePoint keeps a save its own way, in a revision of its own, so a second save against the client's copy of what it sent is refused. Each save first queries what changed since the client's last query, its own last save among it, and puts against that. When the file on the server is not the one the client opened or last saved, another client saved since (or the server changed the file): the save is a `CoherencyFailure` with no `ErrorCode`, and puts nothing until `OpenAsync` reads the server's file. So a caller needs no read-back of its own after a save. A save by another between that query and the put is refused by the server's own coherency check. When the answer to a save is lost (the save throws), the next save takes the file of that save on the server for the client's.
* **The answers** are small result types (`JoinResult`, `RefreshResult`, `CoauthStatusResult`, `SaveResult`, `CellStorageResult`), with the server's `ErrorCode` and `ErrorMessage`. An answer that is not a cell storage answer (an HTTP error, SharePoint's error page) throws `CellStorageException`.
* **The requests** are MTOM framed as Word frames them, with a line break before the first boundary and Word's `SOAPAction`, which SharePoint wants; the answers are read by a multipart parser of its own. On SharePoint Server 2016, the shared lock blocks the REST uploads and `CheckOut()` of the holder too, so an editor under it saves with `SaveAsync` (docs/fsshttp-notes.md, "A browser page takes the shared lock").

The FSSHTTPB and FSSHTTPD codecs that OfficeHost serves desktop Office with are in this package, internal.


## Shadow of SharePoint

Before moving users from SharePoint Server, an application can run as a shadow of it, for diagnostics: SharePoint goes on serving desktop Office, and a copy of each exchange goes to a separate deployment of the application, which replays it to its OfficeHost, compares the answers, and logs what differs, at levels of its choosing ("OfficeHost failed", "the responses are different", known differences, not compared). SharePoint's answers never change, nor fail, because of it.

* [OfficeHost.SharePoint](https://www.nuget.org/packages/OfficeHost.SharePoint/): the module for SharePoint Server 2016, 2019 and Subscription Edition, deployed to the farm by its `tools/Install-OfficeHostShadow.ps1`.
* [OfficeHost.Shadow](https://www.nuget.org/packages/OfficeHost.Shadow/): what the application adds, as the sample does when `OfficeHostShadow:ApiKey` is set:

<!-- snippet: Shadow -->
<a id='snippet-Shadow'></a>
```cs
// a shadow of SharePoint (docs/shadow.md), when the OfficeHostShadow section has an ApiKey:
// the module in SharePoint posts desktop Office's traffic here, and the shadow replays it
// to this application's OfficeHost and logs how the answers compare. A deployment of its own,
// with storage of its own: SharePoint's documents are written to it
var shadow = !string.IsNullOrEmpty(builder.Configuration["OfficeHostShadow:ApiKey"]);
if (shadow)
{
    // the documents of SharePoint as files of the folder, under their host and path
    services.AddSingleton<IShadowDocuments>(new FileSystemShadowDocuments(storage));
    // the documents Office opened from its cache, or downloaded in parts, from SharePoint, as the
    // application's account
    services.AddHttpClient<IShadowContent, SharePointShadowContent>()
        .ConfigurePrimaryHttpMessageHandler(
            () => new HttpClientHandler
            {
                UseDefaultCredentials = true
            });
    services.AddOfficeHostShadow();
}
```
<sup><a href='/src/OfficeHost.Sample/Program.cs#L52-L72' title='Snippet source file'>snippet source</a> | <a href='#snippet-Shadow' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

How it works, its guarantees to SharePoint, its configuration and limits are in [docs/shadow.md](docs/shadow.md). The same engine replays recordings offline: [docs/replay.md](docs/replay.md).


## Proof keys

WOPI clients that publish a `proof-key` in their discovery sign their requests ([MS-WOPI] 2.2.1). The requests that carry `X-WOPI-Proof` are validated against the keys of `DiscoveryUrls`: the current and the old key, for clients that rotate theirs. The keys are cached for an hour, and refetched on a mismatch when over a minute old, so forged requests do not turn into a discovery request each. When a client is down, its last keys are kept, and its discovery is attempted again once a minute. A request whose proof matches keys over an hour old fetches the discovery of that client only, so that it never waits for a client that is down.

Requests without proof are accepted unless `RequireProof` is set. The signed URL is `BaseUrl` (or the request's) and the path and query of the request, so `BaseUrl` must be the URL the clients call.


## Development

```pwsh
dotnet build src
dotnet run --project src/OfficeHost.Tests --no-build
```

The test project is a TUnit executable: run it, rather than `dotnet test`. It holds, for WOPI (`Wopi/`):

* `SpecTests`: conformance to the server side of [MS-WOPI], each test citing its section.
* `EdgeCaseTests`: protocol edge cases ported from [WopiHost](https://github.com/petrsvihlik/WopiHost).
* `ProofKeyTests`: the proof key validation, including key rotation.
* `FailureTests`: storage failures, through a storage that fails on demand.
* `KestrelTests`: the request size limits, on Kestrel.

For desktop Office (`FssHttp/`):

* `FssHttpB*Tests`: the FSSHTTPB codec, against vectors, round trips and fuzzing.
* `FileChunkerTests`, `FileCellTests`: the file in a cell, its chunking and revisions.
* `FssHttpServiceTests`, `FileOperationTests`, `PutChangesTests`, `FssHttpCellsTests`, `FssHttpStoreTests`: the sites, the sub-requests and the stores.
* `CoauthoringSimulationTests`, `ExcelTests`, `PowerPointTests`: simulated Office clients (`WordClient`) opening, editing and coauthoring files.

For the cell storage client (`Client/`):

* `CellStorageClientTests`: `CellStorageClient` against the desktop sites: the shared lock, opening and saving, coherency failures, a lock that lapsed, the exit as plain values; and through a stand-in that answers as SharePoint Server 2016 (`SharePointCells`, `SharePointLock`): its partial Storage Indexes and its own revision of a save, its lock of whole minutes, and its dropping a client that refreshes too often.
* `MtomTests`: its MTOM writer and reader, on answers as SharePoint and OfficeHost write them.

And for both:

* `StorageTests`: `FileSystemStorage` and `MemoryLockStore`.
* `ReplayTests`, `ShadowTests`, `TapTests` (`Replay/`): the replay of recordings, the shadow, and the module in SharePoint but for System.Web, its sources linked.
* `ApiTests`: the launcher, the tokens, the options and the registration.
* `SampleTests`: the sample application, with a stubbed WOPI client.

`src/OfficeHost.E2ETests` hosts the endpoints on a real port and opens documents in real editors, Collabora and ONLYOFFICE, in Docker, driven with Playwright: Collabora opens, edits and saves a document, and ONLYOFFICE opens one with every request validated against its proof keys. It needs Docker and the Playwright browser, and pulls the editor images on the first run (about 1.5 and 4.3 GB):

```pwsh
dotnet build src/OfficeHost.E2ETests
pwsh src/OfficeHost.E2ETests/bin/Debug/net11.0/playwright.ps1 install chromium
dotnet run --project src/OfficeHost.E2ETests --no-build -- --treenode-filter '/*/*/EditorTests/*'
```

Microsoft's [WOPI validator](https://github.com/microsoft/wopi-validator-core) runs with `pwsh src/wopi-validator.ps1` (`-Configuration Debug` for a Debug build): it builds the validator, then runs `ValidatorTests` of the same project, each test group of the validator on a fresh storage. The ProofKeys group is left out: the validator's command line sends no proofs, so `ProofKeyTests` covers them instead.

Code coverage of the library, with a per-file table:

```pwsh
dotnet run --project src/OfficeHost.Tests -- --coverage --coverage-output-format cobertura --coverage-output coverage.cobertura.xml --coverage-settings $PWD/src/coverage.config --results-directory $PWD/TestResults
pwsh src/coverage-summary.ps1 TestResults/coverage.cobertura.xml
```

`-Filter FssHttp/Binary/` limits the table and the total to the files of a folder, here the FSSHTTPB codec.

CI builds and runs the tests on Linux and Windows, with the coverage in the job summary, and runs the WOPI validator on Linux. The editor tests run nightly and on demand (`e2e.yml`), not on every push.

A Release build packs the library into `nugets/`. Pushing a tag releases it: the tag is the version (`1.2.3` or `v1.2.3`), and the `publish` job of `build.yml` pushes the package to nuget.org through trusted publishing, once the tests and the validator pass.


## References

 * [CS3 WOPI server](https://github.com/cs3org/wopiserver), by Giuseppe Lo Presti (CERN) and its contributors.
 * [MS-WOPI](https://learn.microsoft.com/en-us/openspecs/office_protocols/ms-wopi/)
 * [MS-FSSHTTP](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/)
 * [MS-FSSHTTPB](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpb/)
 * [MS-FSSHTTPD](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpd/)


## Icon

https://thenounproject.com/icon/fountain-pen-8154546/
