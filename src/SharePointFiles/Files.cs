using System.Net;
using System.Text;
using System.Text.Json.Nodes;
using M365Graph;

namespace SharePointFiles;

/// <summary>A SharePoint folder, as Graph knows it.</summary>
public sealed record RemoteFolder(string DriveId, string Id, string Name, string WebUrl);

/// <summary>A file in a watched folder: its ids, name, size, tags (cTag changes with the content), times and address.</summary>
public sealed record RemoteFile(string DriveId, string Id, string Name, long Size, string? ETag, string? CTag,
    DateTimeOffset? Modified, string WebUrl)
{
    public string Key => DriveId + "/" + Id;

    public string Extension => System.IO.Path.GetExtension(Name).TrimStart('.').ToLowerInvariant();
}

/// <summary>The few Graph calls the tool makes, so tests can give it a fake.</summary>
public interface IFiles
{
    /// <summary>A folder's URL (any library, Site Assets included) as a drive and item, through /shares.</summary>
    RemoteFolder Resolve(string url);

    /// <summary>The files directly in a folder (not its subfolders).</summary>
    IReadOnlyList<RemoteFile> List(RemoteFolder folder);

    /// <summary>A file's bytes.</summary>
    byte[] Content(RemoteFile file);

    /// <summary>Graph's own PDF of an Office file (?format=pdf).</summary>
    byte[] Pdf(RemoteFile file);

    /// <summary>Make sure there's a token (sign-in, at a console).</summary>
    void SignIn();

    /// <summary>A failed sign-in or a refused call, by kind (not consented, needs an admin, the sign-in expired,
    /// refused by Graph), with the fix; null when it's something else.</summary>
    PermissionProblem? Explain(Exception error);
}

/// <summary>Graph through background-tools-lib's M365Graph: the shared token cache, no browser unless asked, retries,
/// IPv4 first. Reads only: every call is a GET.</summary>
public sealed class GraphFiles(GraphClient client, string scope) : IFiles
{
    public const string SignInHint = "At a console, run: sharepoint-files sign-in";

    private string[] Scopes => [scope];

    public static PermissionContext Context => new("sharepoint-files") { Feature = "reading the SharePoint folders it watches" };

    public static GraphFiles For(Config config, bool interactive, Action<string>? log = null)
    {
        var options = new GraphClientOptions
        {
            Tenant = config.Tenant ?? "organizations",
            LoginHint = config.LoginHint,
            Scopes = [config.Scope],
            Interactive = interactive,
            SignInHint = SignInHint,
            Log = log,
        };
        if (config.MsalCache is not null)
            options = options with { CachePath = config.MsalCache };
        return new GraphFiles(new GraphClient(options), config.Scope);
    }

    /// <summary>"u!" and the URL in unpadded base64url: Graph's way of naming a shared item by its address.</summary>
    public static string ShareId(string url)
    {
        var bytes = Encoding.UTF8.GetBytes(url);
        return "u!" + Convert.ToBase64String(bytes).TrimEnd('=').Replace('/', '_').Replace('+', '-');
    }

    /// <summary>The URL as SharePoint writes it: spaces and the like percent-encoded, nothing encoded twice.</summary>
    public static string Encoded(string url) => new Uri(url).AbsoluteUri;

    public RemoteFolder Resolve(string url)
    {
        JsonObject item;
        try
        {
            item = Get($"/shares/{ShareId(Encoded(url))}/driveItem?$select=id,name,webUrl,parentReference,folder");
        }
        catch (GraphRequestException error) when (error.Status is HttpStatusCode.NotFound or HttpStatusCode.BadRequest && Encoded(url) != url)
        {
            item = Get($"/shares/{ShareId(url)}/driveItem?$select=id,name,webUrl,parentReference,folder");
        }
        if (item["folder"] is null)
            throw new InvalidDataException($"{url} isn't a folder.");
        var drive = (string?)item["parentReference"]?["driveId"] ?? throw new InvalidDataException($"Graph gave no drive for {url}.");
        return new RemoteFolder(drive, (string)item["id"]!, (string?)item["name"] ?? "", (string?)item["webUrl"] ?? url);
    }

    public IReadOnlyList<RemoteFile> List(RemoteFolder folder)
    {
        var files = new List<RemoteFile>();
        var url = $"/drives/{folder.DriveId}/items/{folder.Id}/children?$select=id,name,size,eTag,cTag,file,lastModifiedDateTime,webUrl&$top=200";
        foreach (var node in client.PagesAsync(url, Scopes).ToBlockingEnumerable())
        {
            if (node is not JsonObject o || o["file"] is null)
                continue;
            files.Add(new RemoteFile(folder.DriveId, (string)o["id"]!, (string?)o["name"] ?? "", (long?)o["size"] ?? 0,
                (string?)o["eTag"], (string?)o["cTag"],
                DateTimeOffset.TryParse((string?)o["lastModifiedDateTime"], System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.AssumeUniversal, out var at) ? at : null,
                (string?)o["webUrl"] ?? ""));
        }
        return files;
    }

    public byte[] Content(RemoteFile file) => Raw($"/drives/{file.DriveId}/items/{file.Id}/content");

    public byte[] Pdf(RemoteFile file) => Raw($"/drives/{file.DriveId}/items/{file.Id}/content?format=pdf");

    public void SignIn() => client.TokenAsync(Scopes, interactive: true).GetAwaiter().GetResult();

    public PermissionProblem? Explain(Exception error) => client.Explain(error, Scopes, Context);

    private JsonObject Get(string url) => client.GetAsync(url, Scopes).GetAwaiter().GetResult();

    /// <summary>A GET whose reply is bytes (Graph redirects to the file; the redirect is followed).</summary>
    private byte[] Raw(string url)
    {
        var reply = client.SendRawAsync(HttpMethod.Get, url, policy: GraphRetryPolicy.Read, scopes: Scopes).GetAwaiter().GetResult();
        if (!reply.IsSuccess)
            throw new GraphRequestException(reply.Status, "GET", Graph.BaseUrl + url, Encoding.UTF8.GetString(reply.Body), reply.RetryAfter);
        return reply.Body;
    }
}
