using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Opc.Ua;
using Opc.Ua.Client;

var url = args.FirstOrDefault(arg => !arg.StartsWith("--", StringComparison.Ordinal))
    ?? File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "server-url.txt")).Trim();
var credentialTarget = "Oudin.OPC.RTD/" + new Uri(url).AbsoluteUri;
bool changeAccount = args.Contains("--change-account", StringComparer.Ordinal);
bool background = args.Contains("--background", StringComparer.Ordinal) && !changeAccount;
const string credentialsRequiredStatus = "Identifiants OPC UA requis.";
bool credentialsRequired = false;
bool forgetAccount = args.Contains("--forget-account", StringComparer.Ordinal);
var directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OudinOpcRtd");
Directory.CreateDirectory(directory);
var snapshot = Path.Combine(directory, "values-nodeids.tsv");
using var instance = new Mutex(true, @"Local\OudinOpcRtd.Reader", out var ownsMutex);
if (!ownsMutex)
{
    if (changeAccount || forgetAccount)
    {
        Console.Error.WriteLine("Cliquer sur Deconnecter dans Excel avant de gerer les identifiants.");
        Console.ReadLine();
    }
    else
        Console.Error.WriteLine("Le lecteur OPC est deja ouvert dans cette session.");
    return;
}

if (forgetAccount)
{
    try
    {
        WindowsCredentials.Forget(credentialTarget);
        Console.WriteLine("Identifiants memorises effaces pour ce serveur.");
    }
    catch (System.ComponentModel.Win32Exception ex)
    {
        Console.Error.WriteLine("Effacement impossible : " + ex.Message);
    }
    Console.WriteLine("Appuyer sur Entree pour fermer.");
    Console.ReadLine();
    return;
}

var requests = Path.Combine(directory, "requests");
Directory.CreateDirectory(requests);

var pinFile = Path.Combine(AppContext.BaseDirectory, "server-thumbprint.txt");
var expectedPin = File.ReadAllText(pinFile).Trim();
if (expectedPin.Length != 40 || !expectedPin.All(Uri.IsHexDigit))
    throw new InvalidDataException("Empreinte serveur absente ou invalide.");

var stopFile = Path.Combine(directory, "stop-reader");
File.Delete(stopFile);
var writer = new OpcWriter(directory);
var statusFile = Path.Combine(directory, "reader-status.txt");
void Status(string status)
{
    var temp = statusFile + ".tmp";
    File.WriteAllText(temp, status, Encoding.ASCII);
    try { File.Move(temp, statusFile, true); }
    catch (IOException) { } // Excel may briefly have the previous status file open.
}
OpcCredentials? credentials = null;
bool? rememberAfterConnect = null;
if (!changeAccount)
{
    try { credentials = WindowsCredentials.Read(credentialTarget); }
    catch (System.ComponentModel.Win32Exception ex)
    {
        Console.Error.WriteLine("Coffre Windows indisponible : " + ex.Message);
    }
}

if (credentials == null)
{
    if (background)
    {
        Status(credentialsRequiredStatus);
        return;
    }
    credentials = PromptCredentials();
    if (credentials == null)
    {
        Status("Lecteur OPC arrete.");
        return;
    }
    rememberAfterConnect = AskToRemember();
}

using var stop = new CancellationTokenSource();
Console.CancelKeyPress += (_, e) => { e.Cancel = true; stop.Cancel(); };
var config = new ApplicationConfiguration
{
    ApplicationName = "Oudin OPC RTD",
    ApplicationUri = "urn:" + System.Net.Dns.GetHostName() + ":OudinOpcRtd",
    ApplicationType = ApplicationType.Client,
    SecurityConfiguration = new SecurityConfiguration
    {
        ApplicationCertificate = new CertificateIdentifier(),
        RejectSHA1SignedCertificates = false,
        AutoAcceptUntrustedCertificates = false
    },
    TransportQuotas = new TransportQuotas { OperationTimeout = 5000 },
    ClientConfiguration = new ClientConfiguration { DefaultSessionTimeout = 60000 }
};
await config.Validate(ApplicationType.Client);
config.CertificateValidator.CertificateValidation += (_, e) =>
{
    if (e.Error.StatusCode == StatusCodes.BadCertificateUntrusted)
        e.Accept = string.Equals(e.Certificate.Thumbprint, expectedPin, StringComparison.OrdinalIgnoreCase);
};
// The pin is also checked after discovery, including for otherwise trusted certificates.
using var stopMonitor = new System.Threading.Timer(_ =>
{
    if (File.Exists(stopFile)) stop.Cancel();
}, null, 250, 250);
try
{
    while (!stop.IsCancellationRequested)
    {
        try
        {
            var endpoint = CoreClientUtils.SelectEndpoint(config, url, false);
            var certificate = endpoint.ServerCertificate;
            if (certificate != null && certificate.Length > 0)
            {
                using var serverCertificate = new X509Certificate2(certificate);
                if (!string.Equals(serverCertificate.Thumbprint, expectedPin, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Le certificat OPC UA a change.");
            }
            var configured = new ConfiguredEndpoint(null, endpoint, EndpointConfiguration.Create(config));
            Session connected;
            try
            {
                var identity = new UserIdentity(credentials.UserName, credentials.Password);
                connected = await Session.Create(config, configured, false, "Oudin OPC RTD", 60000, identity, null);
            }
            catch (ServiceResultException ex) when (IsCredentialRejection(ex) && !stop.IsCancellationRequested)
            {
                Console.Error.WriteLine("Identifiants refuses. Saisir un compte de lecture ou laisser vide pour quitter.");
                Publish(ReadRequests().Keys.Select(id => (id, EncodeText("OPC : identifiants refuses"))));
                if (background)
                {
                    credentialsRequired = true;
                    break;
                }
                credentials = PromptCredentials();
                if (credentials == null) break;
                rememberAfterConnect = AskToRemember();
                continue;
            }

            using var session = connected;
            if (rememberAfterConnect is bool remember)
            {
                rememberAfterConnect = null;
                try
                {
                    if (remember) WindowsCredentials.Save(credentialTarget, credentials);
                    else WindowsCredentials.Forget(credentialTarget);
                }
                catch (System.ComponentModel.Win32Exception ex)
                {
                    Console.Error.WriteLine("Connexion reussie. Mise a jour du coffre Windows impossible : " + ex.Message);
                }
            }
            Status("Connecte a KEPServerEX.");
            Console.WriteLine("Connecte. Lecture selon les frequences demandees par Excel. Ctrl+C pour arreter.");
            var clock = Stopwatch.StartNew();
            var cache = new Dictionary<string, (TimeSpan LastRead, string Value)>(StringComparer.Ordinal);
            var lastPublish = TimeSpan.FromSeconds(-5);
            int keepAliveFailed = 0;
            session.KeepAlive += (_, e) =>
            {
                if (ServiceResult.IsBad(e.Status)) Interlocked.Exchange(ref keepAliveFailed, 1);
            };
            while (!stop.IsCancellationRequested)
            {
                if (Volatile.Read(ref keepAliveFailed) != 0)
                    throw new IOException("Session OPC UA interrompue.");
                writer.Process(session, stop.Token);
                var now = clock.Elapsed;
                var requestsByTag = ReadRequests();
                bool changed = false;
                foreach (var id in cache.Keys.Where(id => !requestsByTag.ContainsKey(id)).ToArray())
                    changed |= cache.Remove(id);
                var valid = new List<(string Id, NodeId Node)>();
                foreach (var (id, interval) in requestsByTag)
                {
                    if (cache.TryGetValue(id, out var previous) && now - previous.LastRead < TimeSpan.FromSeconds(interval))
                        continue;
                    try { valid.Add((id, NodeId.Parse(id))); }
                    catch (Exception ex) when (ex is ServiceResultException or FormatException or ArgumentException or OverflowException)
                    {
                        cache[id] = (clock.Elapsed, EncodeText("OPC : NodeId invalide"));
                        changed = true;
                    }
                }

                foreach (var batch in valid.Chunk(250))
                {
                    var nodes = new ReadValueIdCollection();
                    foreach (var tag in batch)
                        nodes.Add(new ReadValueId { NodeId = tag.Node, AttributeId = Attributes.Value });

                    session.Read(null, 0, TimestampsToReturn.Neither, nodes, out var values, out _);
                    if (values.Count != batch.Length) throw new InvalidDataException("Reponse Read incomplete.");
                    var readAt = clock.Elapsed;
                    for (int i = 0; i < batch.Length; i++)
                    {
                        var value = values[i];
                        cache[batch[i].Id] = (readAt, StatusCode.IsGood(value.StatusCode)
                            ? EncodeValue(value.Value)
                            : EncodeText("OPC : " + value.StatusCode));
                    }
                    changed = true;
                }

                if (changed || clock.Elapsed - lastPublish >= TimeSpan.FromSeconds(5))
                {
                    Publish(cache.Select(entry => (entry.Key, entry.Value.Value)));
                    Status(requestsByTag.Count == 0
                        ? "Connecte. Aucun NodeId demande par Excel."
                        : "Connecte. " + requestsByTag.Count + " NodeId demandes.");
                    lastPublish = clock.Elapsed;
                }
                await Task.Delay(TimeSpan.FromMilliseconds(250), stop.Token);
            }
        }
        catch (Exception ex) when (!stop.IsCancellationRequested)
        {
            var status = ex is ServiceResultException opc ? opc.StatusCode.ToString() : ex.Message;
            Status("Erreur OPC : " + status);
            Console.Error.WriteLine("OPC : " + status + ". Nouvelle tentative dans 5 s.");
            Publish(ReadRequests().Keys.Select(id => (id, EncodeText("OPC : " + status))));
            await Task.Delay(TimeSpan.FromSeconds(5), stop.Token);
        }
    }
}
catch (OperationCanceledException) when (stop.IsCancellationRequested) { }
finally
{
    var finalStatus = credentialsRequired ? credentialsRequiredStatus : "Lecteur OPC arrete.";
    Status(finalStatus);
    Publish(ReadRequests().Keys.Select(id => (id, EncodeText(finalStatus))));
}

OpcCredentials? PromptCredentials()
{
    Status("En attente des identifiants OPC UA.");
    Console.Write("Utilisateur OPC UA : ");
    var user = Console.ReadLine();
    if (string.IsNullOrWhiteSpace(user)) return null;

    Console.Write("Mot de passe OPC UA : ");
    var password = new StringBuilder();
    while (true)
    {
        var key = Console.ReadKey(true);
        if (key.Key == ConsoleKey.Enter) break;
        if (key.Key == ConsoleKey.Backspace && password.Length > 0) password.Length--;
        if (!char.IsControl(key.KeyChar)) password.Append(key.KeyChar);
    }
    Console.WriteLine();
    var entered = new OpcCredentials(user.Trim(), password.ToString());
    password.Clear();
    return entered;
}

static bool AskToRemember()
{
    Console.Write("Memoriser ce compte dans Windows sur ce poste ? [O/n] ");
    var answer = Console.ReadLine()?.Trim();
    return answer is "" || string.Equals(answer, "o", StringComparison.OrdinalIgnoreCase);
}

static bool IsCredentialRejection(ServiceResultException error) =>
    error.StatusCode == StatusCodes.BadIdentityTokenInvalid ||
    error.StatusCode == StatusCodes.BadIdentityTokenRejected ||
    error.StatusCode == StatusCodes.BadUserAccessDenied;

Dictionary<string, int> ReadRequests()
{
    var ids = new Dictionary<string, int>(StringComparer.Ordinal);
    foreach (var path in Directory.EnumerateFiles(requests, "*.txt"))
    {
        try
        {
            var age = DateTime.UtcNow - File.GetLastWriteTimeUtc(path);
            if (age > TimeSpan.FromSeconds(60)) continue;
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete);
            using var reader = new StreamReader(stream, Encoding.UTF8);
            while (reader.ReadLine() is { } line)
            {
                var fields = line.Split('\t');
                if (string.Equals(fields[0], "@STATUS", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (fields[0].Length == 0 || fields.Length > 2) continue;
                int interval = 20;
                if (fields.Length == 2 &&
                    (!int.TryParse(fields[1], NumberStyles.None, CultureInfo.InvariantCulture, out interval)
                        || interval < 1 || interval > 86400))
                    continue;
                if (!ids.TryGetValue(fields[0], out int current) || interval < current)
                    ids[fields[0]] = interval;
            }
        }
        catch (IOException) { } // Excel may close or replace the request concurrently.
    }
    return ids;
}

void Publish(IEnumerable<(string Name, string Value)> entries)
{
    var temp = snapshot + ".tmp";
    File.WriteAllLines(temp, entries.Select(entry => entry.Name + "\t" + entry.Value), new UTF8Encoding(false));
    File.Move(temp, snapshot, true);
}

static string EncodeText(string value) => "T\t" + Convert.ToBase64String(Encoding.UTF8.GetBytes(value));
static string EncodeValue(object value) => value switch
{
    null => EncodeText("OPC : valeur vide"),
    bool flag => flag ? "B\t1" : "B\t0",
    // Conserver les identifiants Int64/UInt64 sans perte de chiffres dans Excel.
    long or ulong => EncodeText(Convert.ToString(value, CultureInfo.InvariantCulture)),
    byte or sbyte or short or ushort or int or uint or float or double or decimal
        => "N\t" + Convert.ToString(value, CultureInfo.InvariantCulture),
    _ => EncodeText(Convert.ToString(value, CultureInfo.InvariantCulture))
};
