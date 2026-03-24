// WamTokenTool.cs — .NET 10 file-based C# script for WAM token acquisition
//
// Acquires an Azure AD access token via WAM (Web Account Manager) broker
// and writes it to the specified output file. Supports silent auth (OS account,
// cached account) with interactive fallback. Token cache is DPAPI-encrypted.
//
// Usage:
//   dotnet run --file WamTokenTool.cs -- -LoginHint=user@microsoft.com -OutputFile=%TEMP%\token.txt
//
// Parameters:
//   -ClientId=<guid>       (Required) App registration client ID
//   -Scope=<resource>      (Required) Target resource scope
//   -TenantId=<guid>       Azure AD tenant ID (default: Microsoft corp)
//   -LoginHint=<email>     Preferred user account for auth
//   -OutputFile=<path>     (Required) File path to write the access token
//
// Requires: Windows with WAM support, .NET 10+

#:package Microsoft.Identity.Client@4.*
#:package Microsoft.Identity.Client.Broker@4.*
#:package System.Security.Cryptography.ProtectedData@10.*

using Microsoft.Identity.Client;
using Microsoft.Identity.Client.Broker;
using System.Runtime.InteropServices;
using System.Security.Cryptography;

// Defaults
string? clientId = null;
string tenantId = "72f988bf-86f1-41af-91ab-2d7cd011db47"; // Microsoft corp
string? scope = null;
string? loginHint = null;
string outputFile = null!;

// Parse args: -ClientId=xxx -TenantId=xxx -Scope=xxx -LoginHint=xxx -OutputFile=xxx
foreach (var arg in args)
{
    var parts = arg.Split('=', 2);
    if (parts.Length != 2) continue;
    var key = parts[0].TrimStart('-', '/').ToLowerInvariant();
    var val = parts[1];
    switch (key)
    {
        case "clientid": clientId = val; break;
        case "tenantid": case "tenant": tenantId = val; break;
        case "scope": case "resource": scope = val.Contains('/') ? val : $"{val}/.default"; break;
        case "loginhint": case "user": loginHint = val; break;
        case "outputfile": case "output": case "o": outputFile = val; break;
    }
}

if (clientId == null || scope == null || outputFile == null!)
{
    if (clientId == null) Console.Error.WriteLine("Error: -ClientId=<guid> is required.");
    if (scope == null) Console.Error.WriteLine("Error: -Scope=<resource> is required.");
    if (outputFile == null!) Console.Error.WriteLine("Error: -OutputFile=<path> is required.");
    Environment.Exit(1);
}

// Console window handle for WAM parenting (with Windows Terminal support)
var consoleHandle = GetConsoleWindow();
var hwnd = GetAncestor(consoleHandle, GetAncestorFlags.GetRootOwner);
if (hwnd == IntPtr.Zero) hwnd = consoleHandle;

// WAM broker with file cache for ID tokens & metadata persistence
var options = new BrokerOptions(BrokerOptions.OperatingSystems.Windows)
{
    Title = "WAM Token Tool"
};
var app = PublicClientApplicationBuilder.Create(clientId)
    .WithAuthority($"https://login.microsoftonline.com/{tenantId}")
    .WithDefaultRedirectUri()
    .WithBroker(options)
    .WithParentActivityOrWindow(() => hwnd)
    .Build();

// Persist MSAL token cache (ID tokens + account metadata) as recommended by docs.
// Colocate with token file cache at ~/.wam-token/.cache/ so all state is in one place
// and survives TEMP cleanup (losing this cache forces interactive re-auth).
var cacheDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".wam-token", ".cache");
var cacheFile = Path.Combine(cacheDir, $"msal-{clientId}.cache");
Directory.CreateDirectory(cacheDir);
EnableFileCache(app.UserTokenCache, cacheFile);

string[] scopes = [scope];

// Step 1: Find account — cache first, then OS account (AAD-joined device)
var accounts = await app.GetAccountsAsync();
IAccount? account = loginHint != null
    ? accounts.FirstOrDefault(a => a.Username.Equals(loginHint, StringComparison.OrdinalIgnoreCase))
      ?? accounts.FirstOrDefault()
    : accounts.FirstOrDefault();

if (account == null)
{
    // Key: OperatingSystemAccount enables silent WAM auth without prior interactive login
    account = PublicClientApplication.OperatingSystemAccount;
    Console.Error.WriteLine("Account: using OS account (WAM)");
}
else
{
    Console.Error.WriteLine($"Account: {account.Username} (cached)");
}

AuthenticationResult result;
try
{
    // Step 2: Silent auth — works even with locked screen via WAM + OS account
    result = await app.AcquireTokenSilent(scopes, account).ExecuteAsync();
    Console.Error.WriteLine("Token: silent");
}
catch (MsalUiRequiredException)
{
    // Step 3: Interactive fallback — only when silent truly fails (consent, MFA, etc.)
    Console.Error.WriteLine("Silent auth failed, trying interactive...");
    var builder = app.AcquireTokenInteractive(scopes)
        .WithAccount(account)
        .WithParentActivityOrWindow(() => hwnd);
    if (loginHint != null) builder = builder.WithLoginHint(loginHint);
    result = await builder.ExecuteAsync();
    Console.Error.WriteLine("Token: interactive");
}

Console.Error.WriteLine($"User: {result.Account.Username}");
Console.Error.WriteLine($"Expires: {result.ExpiresOn.ToLocalTime():yyyy-MM-dd HH:mm:ss}");
Console.Error.WriteLine($"Length: {result.AccessToken.Length}");

File.WriteAllText(outputFile, result.AccessToken);
Console.Error.WriteLine($"Saved: {outputFile}");

// === File-based token cache (DPAPI encrypted) ===
static void EnableFileCache(ITokenCache tokenCache, string cacheFilePath)
{
    tokenCache.SetBeforeAccess(args =>
    {
        if (File.Exists(cacheFilePath))
            args.TokenCache.DeserializeMsalV3(ProtectedData.Unprotect(
                File.ReadAllBytes(cacheFilePath), null, DataProtectionScope.CurrentUser));
    });
    tokenCache.SetAfterAccess(args =>
    {
        if (args.HasStateChanged)
            File.WriteAllBytes(cacheFilePath, ProtectedData.Protect(
                args.TokenCache.SerializeMsalV3(), null, DataProtectionScope.CurrentUser));
    });
}

[DllImport("user32.dll", ExactSpelling = true)]
static extern IntPtr GetAncestor(IntPtr hwnd, GetAncestorFlags flags);

[DllImport("kernel32.dll")]
static extern IntPtr GetConsoleWindow();

enum GetAncestorFlags { GetParent = 1, GetRoot = 2, GetRootOwner = 3 }
