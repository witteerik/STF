using System.Text;

namespace StfUsbAudioProbe.Services;

internal sealed class DiagnosticReport
{
    private const int MaximumCharacters = 512 * 1024;
    private readonly object _sync = new();
    private readonly Queue<string> _lines = new();
    private int _characters;
    private bool _trimmed;

    public void Add(string text)
    {
        string entry = $"{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss.fff zzz}  {text}";
        lock (_sync)
        {
            _lines.Enqueue(entry);
            _characters += entry.Length + 1;
            while (_characters > MaximumCharacters && _lines.Count > 1)
            {
                _characters -= _lines.Dequeue().Length + 1;
                _trimmed = true;
            }
        }
        // Full descriptor dumps remain in the shareable report; keep logcat useful.
        string logText = entry.Length > 3500 ? entry[..3500] + " [continued in report]" : entry;
        Android.Util.Log.Info("STF.UsbProbe", logText);
    }

    public string Snapshot()
    {
        lock (_sync)
        {
            var result = new StringBuilder();
            if (_trimmed)
                result.AppendLine("[Earlier entries were trimmed at the 512 KiB report limit.]");
            foreach (string entry in _lines)
                result.AppendLine(entry);
            return result.ToString();
        }
    }
}
