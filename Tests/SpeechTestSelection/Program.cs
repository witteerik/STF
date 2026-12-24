using STFN.Core;

var root = Directory.CreateTempSubdirectory();
try
{
    var settings = Globals.StfBase = new StfBase { MediaRootDirectory = root.FullName };
    Check(STFN.Core.Utils.GeneralIO.NormalizeCrossPlatformPath(root.FullName) == root.FullName, "Absolute media root");
    Check(STFN.Core.Utils.GeneralIO.NormalizeCrossPlatformPath(@"a\b/c") == Path.Combine("a", "b", "c"), "Relative media folder");
    var material = root.CreateSubdirectory("SpeechMaterial");
    foreach (var level in new[] { "SpeechMaterial", "List", "Sentence", "Word", "Phoneme" })
        File.WriteAllText(Path.Combine(material.FullName, level + "LevelVariables.txt"), "\n");

    SpeechMaterialComponent Load(params string[] rows)
    {
        var path = Path.Combine(material.FullName, "SpeechMaterialComponents.txt");
        File.WriteAllLines(path, rows);
        return SpeechMaterialComponent.LoadSpeechMaterial(path, root.FullName);
    }

    const string first = "ListCollection\tRoot\t\tDemo\tFalse";
    const string list = "List\tL\tRoot\tList 1\tFalse";
    const string sentence = "Sentence\tS\tL\tSentence 1\tFalse";
    var tree = Load(first, list, sentence, "Word\tW2\tS\tSecond\tFalse", "Word\tW1\tS\tFirst\tFalse");
    var words = tree.ChildComponents.Single().ChildComponents.Single();
    Check(words.ParentComponent.ParentComponent == tree && words.ChildComponents.All(w => w.ParentComponent == words),
          "Parent links");
    Check(words.ChildComponents.Select(w => w.Id).SequenceEqual(["W2", "W1"]), "Child order");
    Expect<ArgumentException>(() => Load(first, list, list));
    Expect<ArgumentException>(() => Load(first, sentence));
    Expect<InvalidDataException>(() => Load());

    Check(new DirectionalSimulation().GetAvailableDirectionalSimulationSetNames().Count == 0, "Optional IR index");
    var room = root.CreateSubdirectory(settings.RoomImpulsesSubDirectory);
    File.WriteAllText(Path.Combine(root.FullName, settings.AvailableImpulseResponseSetsFile), "empty.txt");
    File.WriteAllLines(Path.Combine(room.FullName, "empty.txt"),
        ["Name = Empty", "SampleRate = 48000", "<AvailableSourceLocations>"]);
    var simulation = new DirectionalSimulation();
    Check(simulation.GetAvailableDirectionalSimulationSetNames(48000).SequenceEqual(["Empty"]), "Metadata-only filter");
    Check(simulation.GetAvailableDirectionalSimulationSetNames(44100).Count == 0, "Sample rate mismatch");
    for (int attempt = 0; attempt < 2; attempt++)
        Expect<InvalidDataException>(() => simulation.GetAvailableDirectionalSimulationSetDistances("Empty"));

    root.CreateSubdirectory(settings.AvailableSpeechMaterialsSubFolder);
    var hint = new HintSpeechTest("Demo");
    var spec = new SpeechMaterialSpecification("Demo", ".") { SpeechMaterial = tree };
    tree.ParentTestSpecification = spec;
    hint.SpeechMaterialSpecification = spec;
    var media = hint.AvailableMediasets;
    Check(ReferenceEquals(media, hint.AvailableMediasets) && !ReferenceEquals(media, spec.MediaSets), "Stable media snapshot");
    Check(hint.CurrentlySupportedIrSets.Count == 0, "No available media sets");
    var folder = Directory.CreateDirectory(spec.GetAvailableTestSituationsDirectory());
    File.WriteAllText(Path.Combine(folder.FullName, "set.txt"), "MediaSetName = One\nWaveFileSampleRate = 48000\n");
    var quick = new QuickSiP("Demo");
    Check(quick.AvailableMediasets.Single().MediaSetName == "One" && media.Count == 0, "New test refreshes media");
    Check(ReferenceEquals(quick.AvailableMediasets[0], quick.AvailableMediasets[0]), "Stable media selection");
    STFN.Core.Audio.AudioSettings audio = new STFN.Core.Audio.AndroidAudioTrackPlayerSettings();
    hint.Transducer = new AudioSystemSpecification(AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased, ref audio);
    hint.Transducer = null;
    Check(hint.Transducer == null, "Cleared transducer");

    Console.WriteLine("Speech test selection checks passed.");
}
finally
{
    root.Delete(true);
}

static void Check(bool condition, string description)
{
    if (!condition) throw new InvalidOperationException(description);
}

static void Expect<T>(Action action) where T : Exception
{
    try { action(); }
    catch (T) { return; }
    throw new InvalidOperationException($"Expected {typeof(T).Name}");
}
