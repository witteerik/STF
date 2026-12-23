// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFM.Extension.Otoscopy;

PreservesInitialAndFinalEvents();
TruncatesLongMessages();
ConcurrentCallbacksRemainBounded();
ClearStartsANewAttempt();
CopiesOnlyBoundedTextLogExcerpts();
MissingLogsRemainCopyable();
Console.WriteLine("All 6 otoscopy diagnostic checks passed.");

static void PreservesInitialAndFinalEvents()
{
    var history = new OtoscopyDiagnosticHistory();
    for (var index = 0; index < 100; index++)
        history.Add($"event:{index}");

    var report = history.Describe(null);
    var events = EventLines(report);
    Check(events.SequenceEqual(Enumerable.Range(0, 16).Concat(Enumerable.Range(52, 48))
        .Select(index => $"event:{index}")), "Keep the first failure context and latest events in order.");
    Check(report.Contains("[36 intervening SDK events omitted]", StringComparison.Ordinal),
        "Report exactly how much intervening context was dropped.");
    Console.WriteLine("PASS: First 16 and latest 48 events survive a 100-event attempt.");
}

static void TruncatesLongMessages()
{
    var history = new OtoscopyDiagnosticHistory();
    history.Add(new string('x', 2048) + "SHOULD_NOT_APPEAR");
    var report = history.Describe(null);
    Check(report.Contains(new string('x', 2048) + " [message truncated]", StringComparison.Ordinal),
        "Oversized SDK messages must retain a marked, bounded prefix.");
    Check(!report.Contains("SHOULD_NOT_APPEAR", StringComparison.Ordinal), "The oversized suffix was copied.");
    Console.WriteLine("PASS: Oversized events are limited to 2048 characters plus the truncation notice.");
}

static void ConcurrentCallbacksRemainBounded()
{
    var history = new OtoscopyDiagnosticHistory();
    Parallel.For(0, 10000, index =>
    {
        history.Add($"event:{index}");
        if (index % 100 == 0)
            _ = history.Describe(null);
    });
    var report = history.Describe(null);
    var events = EventLines(report);
    Check(events.Length == 64 && events.Distinct(StringComparer.Ordinal).Count() == 64,
        "Concurrent callbacks must neither duplicate entries nor exceed the history bound.");
    Check(report.Contains("[9936 intervening SDK events omitted]", StringComparison.Ordinal),
        "Concurrent additions must account for every discarded event.");
    Console.WriteLine("PASS: Concurrent writes and reads preserve bounded, distinct events and an exact omission count.");
}

static void ClearStartsANewAttempt()
{
    var history = new OtoscopyDiagnosticHistory();
    for (var index = 0; index < 100; index++)
        history.Add($"event:{index}");
    history.Clear();
    Check(history.Describe(null).Contains("No SDK events recorded.", StringComparison.Ordinal),
        "A new attempt must begin with empty diagnostics.");
    history.Add("event:new-attempt");
    var report = history.Describe(null);
    Check(EventLines(report).SequenceEqual(new[] { "event:new-attempt" }), "The previous attempt leaked into the next.");
    Check(!report.Contains("omitted", StringComparison.Ordinal), "Clear must reset the omission count.");
    Console.WriteLine("PASS: Clear removes previous messages and their omission count.");
}

static void CopiesOnlyBoundedTextLogExcerpts()
{
    var directory = Path.Combine(Path.GetTempPath(), $"stf-otoscopy-diagnostics-{Guid.NewGuid():N}");
    Directory.CreateDirectory(directory);
    try
    {
        var oldLog = Path.Combine(directory, "old.log");
        var firstLog = Path.Combine(directory, "capture.LOG");
        var secondLog = Path.Combine(directory, "critical.txt");
        File.WriteAllText(oldLog, "OLD_LOG_MUST_NOT_BE_COPIED");
        File.WriteAllText(firstLog, "LOG_HEAD" + new string('a', 20000) + "LOG_MIDDLE_MUST_BE_OMITTED" +
            new string('b', 20000) + "LOG_TAIL");
        File.WriteAllText(secondLog, "SHORT_LOG_COPIED_IN_FULL");
        File.WriteAllText(Path.Combine(directory, "pipeline.dot"), "GRAPH_MUST_NOT_BE_COPIED");
        File.WriteAllText(Path.Combine(directory, "image.jpg"), "IMAGE_MUST_NOT_BE_COPIED");
        var timestamp = DateTime.UtcNow.AddMinutes(-10);
        File.SetLastWriteTimeUtc(oldLog, timestamp);
        File.SetLastWriteTimeUtc(firstLog, timestamp.AddMinutes(1));
        File.SetLastWriteTimeUtc(secondLog, timestamp.AddMinutes(2));

        var report = new OtoscopyDiagnosticHistory().Describe(directory);
        Check(report.Contains("LOG_HEAD", StringComparison.Ordinal) && report.Contains("LOG_TAIL", StringComparison.Ordinal),
            "Both the beginning and end of a long log are needed for startup debugging.");
        Check(report.Contains("SHORT_LOG_COPIED_IN_FULL", StringComparison.Ordinal), "A short log must be copied intact.");
        Check(!report.Contains("MUST_NOT_BE_COPIED", StringComparison.Ordinal) &&
            !report.Contains("LOG_MIDDLE_MUST_BE_OMITTED", StringComparison.Ordinal),
            "Only the newest two text logs and bounded excerpts may be copied.");
        Check(report.Split("SDK log: ", StringSplitOptions.None).Length - 1 == 2,
            "Exactly the newest two eligible text log files should be selected.");
        Check(report.Contains("[middle of SDK log omitted", StringComparison.Ordinal), "Log truncation must be explained.");
        Check(report.Length < 34 * 1024, "Each text log excerpt must remain within its 32 KiB data limit.");
        Console.WriteLine("PASS: Newest two text logs only; long logs retain bounded head/tail and ignore images/graphs.");
    }
    finally
    {
        Directory.Delete(directory, recursive: true);
    }
}

static void MissingLogsRemainCopyable()
{
    var history = new OtoscopyDiagnosticHistory();
    history.Add("event:first-error");
    var missingDirectory = Path.Combine(Path.GetTempPath(), $"missing-stf-logs-{Guid.NewGuid():N}");
    var report = history.Describe(missingDirectory);
    Check(report.Contains("event:first-error", StringComparison.Ordinal), "Unavailable files must not lose the event history.");
    Check(report.Contains("SDK log unavailable:", StringComparison.Ordinal), "Explain unavailable logs without throwing.");
    Console.WriteLine("PASS: Missing log directories still produce a copyable diagnostic report.");
}

static string[] EventLines(string report)
    => report.Split('\n', StringSplitOptions.RemoveEmptyEntries)
        .Select(line => line.TrimEnd('\r')).Where(line => line.StartsWith("event:", StringComparison.Ordinal)).ToArray();

static void Check(bool condition, string message)
{
    if (!condition)
        throw new Exception(message);
}
