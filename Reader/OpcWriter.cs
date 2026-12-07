using System.Globalization;
using System.Text;
using Opc.Ua;
using Opc.Ua.Client;

internal sealed class OpcWriter
{
    private readonly string directory;
    private readonly Dictionary<NodeId, Type> numericTypes = new();
    private Session? lastSession;

    public OpcWriter(string dataDirectory)
    {
        directory = Path.Combine(dataDirectory, "write-jobs");
        Directory.CreateDirectory(directory);
    }

    public void Process(Session session, CancellationToken stop)
    {
        if (lastSession != session)
        {
            lastSession = session;
            numericTypes.Clear();
        }

        foreach (var request in Directory.EnumerateFiles(directory, "*.req"))
        {
            if (stop.IsCancellationRequested) return;
            var claimed = Path.ChangeExtension(request, ".work");
            try { File.Move(request, claimed); }
            catch (IOException) { continue; } // Excel may have cancelled the request.
            try
            {
                ProcessJob(session, claimed, stop);
            }
            finally
            {
                File.Delete(claimed);
            }
        }
    }

    private void ProcessJob(Session session, string path, CancellationToken stop)
    {
        var rows = File.ReadAllLines(path);
        var results = new string[rows.Length];
        if (DateTime.UtcNow - File.GetLastWriteTimeUtc(path) > TimeSpan.FromSeconds(5))
        {
            Array.Fill(results, "ERREUR - Demande expiree avant envoi");
            Publish(path, results);
            return;
        }

        var writes = new List<(int Row, WriteValue Value)>();
        for (int i = 0; i < rows.Length; i++)
        {
            try
            {
                var fields = rows[i].Split('\t');
                if (fields.Length != 3) throw new FormatException("Ligne invalide");
                var id = NodeId.Parse(fields[0].Trim());
                object value = fields[1].Trim().ToUpperInvariant() switch
                {
                    "BOOL" or "BOOLEAN" => ParseBoolean(fields[2]),
                    "INT" => ParseInteger(session, id, fields[2]),
                    "FLOAT" or "REAL" or "DOUBLE" => ParseFloatingPoint(session, id, fields[2]),
                    "STRING" or "TEXT" or "TEXTE" => DecodeText(fields[2]),
                    _ => throw new FormatException("Type attendu : Int, Bool, Float ou String")
                };
                writes.Add((i, new WriteValue
                {
                    NodeId = id,
                    AttributeId = Attributes.Value,
                    Value = new DataValue(new Variant(value))
                }));
            }
            catch (Exception ex) when (ex is ServiceResultException or FormatException or ArgumentException or OverflowException)
            {
                results[i] = "ERREUR - " + Clean(ex.Message);
            }
        }

        // Two rows targeting the same node are ambiguous, even if the server accepts both.
        var duplicates = writes.GroupBy(item => item.Value.NodeId).Where(group => group.Count() > 1)
            .Select(group => group.Key).ToHashSet();
        foreach (var item in writes.Where(item => duplicates.Contains(item.Value.NodeId)))
            results[item.Row] = "ERREUR - NodeId en double dans le lot";

        foreach (var batch in writes.Where(item => !duplicates.Contains(item.Value.NodeId)).Chunk(250))
        {
            if (stop.IsCancellationRequested ||
                DateTime.UtcNow - File.GetLastWriteTimeUtc(path) > TimeSpan.FromSeconds(5))
            {
                foreach (var item in batch) results[item.Row] = "ERREUR - Demande expiree ou annulee avant envoi";
                continue;
            }

            try
            {
                var values = new WriteValueCollection();
                foreach (var item in batch) values.Add(item.Value);
                session.Write(null, values, out var statuses, out _);
                if (statuses.Count != batch.Length) throw new IOException("Reponse Write incomplete");
                for (int i = 0; i < batch.Length; i++)
                {
                    var status = statuses[i];
                    results[batch[i].Row] = status.Code == StatusCodes.Good
                        ? "OK - " + DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture)
                        : StatusCode.IsBad(status) ? "ERREUR - " + status : "INCERTAIN - " + status;
                }
            }
            catch (Exception ex) when (ex is ServiceResultException or IOException or TimeoutException)
            {
                foreach (var item in batch) results[item.Row] = "INCERTAIN - " + Clean(ex.Message);
            }
        }
        Publish(path, results);
    }

    private Type GetNumericType(Session session, NodeId node)
    {
        if (numericTypes.TryGetValue(node, out var type)) return type;

        var current = session.ReadValue(node).Value;
        type = current switch
        {
            byte or sbyte or short or ushort or int or uint or long or ulong or float or double => current.GetType(),
            _ => throw new FormatException("Le tag ne fournit pas un nombre scalaire lisible")
        };
        numericTypes[node] = type;
        return type;
    }

    private object ParseInteger(Session session, NodeId node, string source)
    {
        var type = GetNumericType(session, node);
        if (type == typeof(float) || type == typeof(double))
            throw new FormatException("Le tag est un flottant. Utiliser le type Float.");
        return Convert.ChangeType(source.Trim(), type, CultureInfo.InvariantCulture);
    }

    private object ParseFloatingPoint(Session session, NodeId node, string source)
    {
        string number = source.Trim().Replace(',', '.');
        if (!double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
            || !double.IsFinite(value))
            throw new FormatException("Valeur flottante invalide");

        var type = GetNumericType(session, node);
        if (type == typeof(double)) return value;
        if (type != typeof(float))
            throw new FormatException("Le tag OPC n'est ni Float ni Double.");

        float single = (float)value;
        if (!float.IsFinite(single)) throw new OverflowException("Valeur hors plage Float");
        return single;
    }

    private static string DecodeText(string source)
    {
        var value = new StringBuilder(source.Length);
        for (int i = 0; i < source.Length; i++)
        {
            if (source[i] != '\\')
            {
                value.Append(source[i]);
                continue;
            }

            if (++i == source.Length) throw new FormatException("Texte mal encode");
            value.Append(source[i] switch
            {
                '\\' => '\\',
                't' => '\t',
                'r' => '\r',
                'n' => '\n',
                _ => throw new FormatException("Texte mal encode")
            });
        }
        return value.ToString();
    }

    private static bool ParseBoolean(string source) => source.Trim().ToUpperInvariant() switch
    {
        "TRUE" or "VRAI" or "1" => true,
        "FALSE" or "FAUX" or "0" => false,
        _ => throw new FormatException("Valeur booleenne invalide")
    };

    private static string Clean(string message) => message.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');

    private static void Publish(string job, string[] results)
    {
        var response = Path.ChangeExtension(job, ".res");
        var temp = response + ".tmp";
        File.WriteAllLines(temp, results, Encoding.Unicode);
        File.Move(temp, response, true);
    }
}
