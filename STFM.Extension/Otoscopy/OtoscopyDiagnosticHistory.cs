// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using System.Text;

namespace STFM.Extension.Otoscopy;

/// <summary>Bounded, thread-safe startup diagnostics; contains no image data.</summary>
internal sealed class OtoscopyDiagnosticHistory
{
    private const int FirstCount = 16;
    private const int RecentCount = 48;
    private const int MessageLimit = 2048;
    private const int FileChunkBytes = 16 * 1024;
    private readonly object gate = new();
    private readonly List<string> first = [];
    private readonly Queue<string> recent = new();
    private int omitted;

    public void Clear()
    {
        lock (gate)
        {
            first.Clear();
            recent.Clear();
            omitted = 0;
        }
    }

    public void Add(string message)
    {
        if (message.Length > MessageLimit)
            message = message[..MessageLimit] + " [message truncated]";
        lock (gate)
        {
            if (first.Count < FirstCount)
                first.Add(message);
            else
            {
                if (recent.Count == RecentCount)
                {
                    recent.Dequeue();
                    omitted++;
                }
                recent.Enqueue(message);
            }
        }
    }

    public string Describe(string? logDirectory)
    {
        var text = new StringBuilder("Camera SDK event history (this connection attempt):\n");
        lock (gate)
        {
            if (first.Count == 0)
                text.AppendLine("No SDK events recorded.");
            foreach (var entry in first)
                text.AppendLine(entry);
            if (omitted != 0)
                text.AppendLine($"[{omitted} intervening SDK events omitted]");
            foreach (var entry in recent)
                text.AppendLine(entry);
        }

        if (logDirectory is null)
            return text.ToString();

        try
        {
            // Never copy pipeline graphs, images, or files outside our private
            // SDK directory. Bound file count and bytes even for verbose logs.
            var files = Directory.EnumerateFiles(logDirectory)
                .Where(path => Path.GetExtension(path).Equals(".log", StringComparison.OrdinalIgnoreCase) ||
                    Path.GetExtension(path).Equals(".txt", StringComparison.OrdinalIgnoreCase))
                .OrderByDescending(File.GetLastWriteTimeUtc).Take(2).ToArray();
            if (files.Length == 0)
                text.AppendLine("No SDK text log file was available when details were copied.");
            foreach (var file in files)
            {
                text.AppendLine($"\nSDK log: {Path.GetFileName(file)}");
                AppendLogExcerpt(text, file);
            }
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            text.AppendLine($"SDK log unavailable: {exception.Message}");
        }
        return text.ToString();
    }

    private static void AppendLogExcerpt(StringBuilder text, string file)
    {
        using var stream = new FileStream(file, FileMode.Open, FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        var length = stream.Length;
        var buffer = new byte[FileChunkBytes * 2];
        if (length <= buffer.Length)
        {
            var read = stream.ReadAtLeast(buffer, (int)length, throwOnEndOfStream: false);
            text.AppendLine(Encoding.UTF8.GetString(buffer, 0, read));
            return;
        }

        // Keep both the initial failure context and the final pipeline message.
        var head = stream.ReadAtLeast(buffer.AsSpan(0, FileChunkBytes), FileChunkBytes, false);
        text.AppendLine(Encoding.UTF8.GetString(buffer, 0, head));
        text.AppendLine("[middle of SDK log omitted; excerpts may start/end within a line]");
        stream.Seek(length - FileChunkBytes, SeekOrigin.Begin);
        var tail = stream.ReadAtLeast(buffer.AsSpan(0, FileChunkBytes), FileChunkBytes, false);
        text.AppendLine(Encoding.UTF8.GetString(buffer, 0, tail));
    }
}
