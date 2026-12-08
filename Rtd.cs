using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

[assembly: ComVisible(false)]

namespace OudinOpcRtd
{
    [ComImport, Guid("A43788C1-D91B-11D3-8F39-00C04F3651B8")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IExcelUpdate
    {
        [DispId(10)] void UpdateNotify();
    }

    [ComVisible(true), Guid("EC0E6191-DB51-11D3-8F3E-00C04F3651B8")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IExcelRtd
    {
        [DispId(10)] int ServerStart(IExcelUpdate callback);
        [DispId(11)]
        [return: MarshalAs(UnmanagedType.Struct)]
        object ConnectData(int topicId,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array topics,
            [In, Out, MarshalAs(UnmanagedType.VariantBool)] ref bool newValues);
        [DispId(12)]
        [return: MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)]
        Array RefreshData([In, Out] ref int count);
        [DispId(13)] void DisconnectData(int topicId);
        [DispId(14)] int Heartbeat();
        [DispId(15)] void ServerTerminate();
    }

    [ComVisible(true), Guid("17A54C08-83BA-4E0C-B26C-9C9C875FB15A")]
    [ProgId("Oudin.OPC.RTD"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IExcelRtd))]
    public class Server : IExcelRtd
    {
        private readonly Dictionary<int, string> topics = new Dictionary<int, string>();
        private readonly Dictionary<int, int> intervals = new Dictionary<int, int>();
        private readonly Dictionary<int, object> displayed = new Dictionary<int, object>();
        private readonly string snapshot = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OudinOpcRtd", "values-nodeids.tsv");
        private readonly string requestName = Guid.NewGuid().ToString("N") + ".txt";
        private Timer timer;

        private void PublishRequests()
        {
            var folder = Path.Combine(Path.GetDirectoryName(snapshot), "requests");
            var path = Path.Combine(folder, requestName);
            var temp = path + ".tmp";
            try
            {
                if (topics.Count == 0)
                {
                    File.Delete(path);
                    return;
                }
                Directory.CreateDirectory(folder);
                var requests = new Dictionary<string, int>(StringComparer.Ordinal);
                foreach (var topic in topics)
                {
                    int current;
                    int interval = intervals[topic.Key];
                    if (!requests.TryGetValue(topic.Value, out current) || interval < current)
                        requests[topic.Value] = interval;
                }
                var rows = new List<string>(requests.Count);
                foreach (var request in requests)
                    rows.Add(request.Key + "\t" + request.Value.ToString(CultureInfo.InvariantCulture));
                File.WriteAllLines(temp, rows, new UTF8Encoding(false));
                if (File.Exists(path)) File.Replace(temp, path, null);
                else File.Move(temp, path);
            }
            catch (IOException) { } // The next timer tick retries the announcement.
            catch (UnauthorizedAccessException) { }
        }

        public int ServerStart(IExcelUpdate callback)
        {
            timer = new Timer { Interval = 2000 };
            timer.Tick += delegate
            {
                if (topics.Count == 0) return;
                PublishRequests();
                if (GetChanges().Count != 0) callback.UpdateNotify();
            };
            timer.Start();
            return 1;
        }

        public object ConnectData(int topicId, ref Array arguments, ref bool newValues)
        {
            var name = Convert.ToString(arguments.GetValue(arguments.GetLowerBound(0))).Trim();
            if (name.Length == 0 || name.IndexOfAny(new[] { '\t', '\r', '\n' }) >= 0)
                return "NodeId vide ou invalide";
            int interval = 20;
            if (arguments.Length > 1)
            {
                string seconds = Convert.ToString(arguments.GetValue(arguments.GetLowerBound(0) + 1)).Trim();
                if (seconds.Length != 0 &&
                    (!int.TryParse(seconds, NumberStyles.None, CultureInfo.InvariantCulture, out interval)
                        || interval < 1 || interval > 86400))
                    return "OPC : frequence invalide (1 a 86400 s)";
            }
            topics[topicId] = name;
            intervals[topicId] = interval;
            PublishRequests();
            newValues = true;
            var initialValue = GetValue(LoadSnapshot(), name);
            displayed[topicId] = initialValue;
            return initialValue;
        }

        public Array RefreshData(ref int count)
        {
            var changes = GetChanges();
            count = changes.Count;
            var result = new object[2, count];
            for (int column = 0; column < count; column++)
            {
                var change = changes[column];
                result[0, column] = change.Key;
                result[1, column] = change.Value;
                displayed[change.Key] = change.Value;
            }
            return result;
        }

        private List<KeyValuePair<int, object>> GetChanges()
        {
            var values = LoadSnapshot();
            var changes = new List<KeyValuePair<int, object>>();
            foreach (var topic in topics)
            {
                var current = GetValue(values, topic.Value);
                object previous;
                if (!displayed.TryGetValue(topic.Key, out previous) || !Equals(previous, current))
                    changes.Add(new KeyValuePair<int, object>(topic.Key, current));
            }
            return changes;
        }

        private object GetValue(Dictionary<string, object> values, string name)
        {
            if (string.Equals(name, "@STATUS", StringComparison.OrdinalIgnoreCase))
            {
                var path = Path.Combine(Path.GetDirectoryName(snapshot), "reader-status.txt");
                try
                {
                    if (DateTime.UtcNow - File.GetLastWriteTimeUtc(path) > TimeSpan.FromSeconds(50))
                        return "Lecteur OPC inactif";
                    using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read,
                        FileShare.ReadWrite | FileShare.Delete))
                    using (var reader = new StreamReader(stream, Encoding.ASCII))
                        return reader.ReadLine() ?? "Etat OPC indisponible";
                }
                catch (IOException) { return "Etat OPC indisponible"; }
            }
            if (values == null) return "Lecteur OPC inactif ou donnees expirees";
            object value;
            return values.TryGetValue(name, out value) ? value : "OPC : en attente de lecture";
        }

        private Dictionary<string, object> LoadSnapshot()
        {
            try
            {
                if (DateTime.UtcNow - File.GetLastWriteTimeUtc(snapshot) > TimeSpan.FromSeconds(50))
                    return null;
                var values = new Dictionary<string, object>(StringComparer.Ordinal);
                using (var stream = new FileStream(snapshot, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete))
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        var fields = line.Split('\t');
                        if (fields.Length != 3) continue;
                        if (fields[1] == "N")
                            values[fields[0]] = double.Parse(fields[2], CultureInfo.InvariantCulture);
                        else if (fields[1] == "B")
                            values[fields[0]] = fields[2] == "1";
                        else
                            values[fields[0]] = Encoding.UTF8.GetString(Convert.FromBase64String(fields[2]));
                    }
                }
                return values;
            }
            catch (IOException) { return null; }
            catch (FormatException) { return null; }
        }

        public void DisconnectData(int topicId)
        {
            topics.Remove(topicId);
            intervals.Remove(topicId);
            displayed.Remove(topicId);
            PublishRequests();
        }
        public int Heartbeat() { return 1; }
        public void ServerTerminate()
        {
            if (timer != null) timer.Dispose();
            topics.Clear();
            intervals.Clear();
            displayed.Clear();
            PublishRequests();
        }
    }
}
