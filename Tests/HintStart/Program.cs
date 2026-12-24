using STFN.Core;
using STFN.Core.Audio;
using STFN.Core.Audio.SoundScene;
using Level = STFN.Core.SpeechMaterialComponent.LinguisticLevels;

var root = Directory.CreateTempSubdirectory();
try
{
    Globals.StfBase = new StfBase { MediaRootDirectory = root.FullName };
    root.CreateSubdirectory(Globals.StfBase.AvailableSpeechMaterialsSubFolder);

    var main = Fixture();
    Check("main test", main, true);
    var list = main.SpeechMaterial.ChildComponents.First();
    var media = main.MediaSet;
    var folder = Path.Combine(main.SpeechMaterialSpecification.GetTestRootPath(), media.MediaParentFolder, list.GetMediaFolderName());
    Expect<DirectoryNotFoundException>(() => main.GetSpeechTestReply(null, null));
    Directory.CreateDirectory(folder);
    Expect<InvalidDataException>(() => main.GetSpeechTestReply(null, null));
    var file = Path.Combine(folder, "recording.WAV");
    File.Create(file).Dispose(); // Deliberately truncated WAV, without any real recordings.
    if (list.GetSoundPath(ref media, 0) != file)
        throw new InvalidOperationException("Failed to locate uppercase WAV extension");
    Console.WriteLine("PASS uppercase WAV extension");
    Expect<EndOfStreamException>(() => main.GetSpeechTestReply(null, null));
    if (SpeechMaterialComponent.SoundLibrary.ContainsKey(file))
        throw new InvalidOperationException("Failed reads must not be cached");
    using (File.Open(file, FileMode.Open, FileAccess.Read, FileShare.None)) { }
    Console.WriteLine("PASS failed read releases file without caching");
    var lower = Path.Combine(folder, "original.wav");
    File.Create(lower).Dispose();
    if (list.GetSoundPath(ref media, 0) != lower || list.GetSoundPath(ref media, 1) != file)
        throw new InvalidOperationException("Existing lowercase WAV index changed");
    Console.WriteLine("PASS lowercase WAV keeps original index");

    Check("ten practice sentences", Fixture(practice: true), true);
    Check("unknown start list", Fixture(start: "Missing"), false);
    Check("unset start list", Fixture(start: null), false);
    Check("missing practice list", Fixture(practice: true, includePractice: false), false);
    Check("empty sentence list", Fixture(sentences: 0), false);
    var noMedia = Fixture();
    noMedia.MediaSet = null;
    Check("missing media set", noMedia, false);
    var noProtocol = Fixture();
    noProtocol.TestProtocol = null;
    Check("missing protocol", noProtocol, false);
    var unsupportedMode = Fixture();
    unsupportedMode.TestMode = SpeechTest.TestModes.ConstantStimuli;
    Check("unsupported mode", unsupportedMode, false);

    CheckMasker("exact fit", 140, 140, 1, 20, 0);
    CheckMasker("first half of long recording", 1000, 140, 1, 20, 499);
    CheckMasker("three staggered sources", 185, 140, 3, 20, 5);
    CheckMasker("exact fit for three sources", 180, 140, 3, 20, 0);
    Expect<InvalidDataException>(() => MaskerProbe.Pick(179, 140, 3, 20));
}
finally
{
    root.Delete(true);
}

static void CheckMasker(string name, int samples, int length, int count, int step, int latest)
{
    for (int i = 0; i < 256; ++i)
    {
        int start = MaskerProbe.Pick(samples, length, count, step);
        if (start < 0 || start > latest)
            throw new InvalidOperationException($"{name} produced offset {start} outside 0..{latest}");
    }
    Console.WriteLine($"PASS {name}");
}

static void Expect<T>(Action action) where T : Exception
{
    try { action(); }
    catch (T ex) when (!string.IsNullOrWhiteSpace(ex.Message))
    {
        Console.WriteLine($"PASS {typeof(T).Name}");
        return;
    }
    throw new InvalidOperationException($"Expected {typeof(T).Name}");
}

static void Check(string name, HintSpeechTest test, bool valid)
{
    var (ok, message) = test.InitializeCurrentTest();
    if (ok != valid || (!ok && string.IsNullOrWhiteSpace(message)))
        throw new InvalidOperationException($"{name} returned ({ok}, {message})");
    if (valid && (test.TestMode != SpeechTest.TestModes.AdaptiveNoise ||
                  test.TestProtocol.IsInPretestMode != test.IsPractiseTest ||
                  test.TestProtocol.TotalTrialCount() != (test.IsPractiseTest ? 10 : 20)))
        throw new InvalidOperationException($"Unexpected protocol settings for {name}");
    Console.WriteLine($"PASS {name}");
}

// Only metadata is needed to plan a test. No recordings or audio hardware are used.
static HintSpeechTest Fixture(bool practice = false, bool includePractice = true, int sentences = 20, string start = "Main")
{
    var random = new Random(1);
    var material = new SpeechMaterialComponent(ref random) { LinguisticLevel = Level.ListCollection };
    var spec = new SpeechMaterialSpecification("Fixture", "Fixture") { SpeechMaterial = material };
    material.ParentTestSpecification = spec;
    AddList("Main", sentences, false);
    if (includePractice) AddList("Practice", 10, true);

    void AddList(string name, int count, bool isPractice)
    {
        var list = new SpeechMaterialComponent(ref random)
        {
            ParentComponent = material, LinguisticLevel = Level.List, PrimaryStringRepresentation = name,
            IsPractiseComponent = isPractice, Id = isPractice ? "P" : "L"
        };
        material.ChildComponents.Add(list);
        for (int i = 0; i < count; ++i)
        {
            var sentence = new SpeechMaterialComponent(ref random)
            {
                LinguisticLevel = Level.Sentence, ParentComponent = list, IsPractiseComponent = isPractice
            };
            list.ChildComponents.Add(sentence);
            var word = new SpeechMaterialComponent(ref random) { LinguisticLevel = Level.Word, ParentComponent = sentence };
            word.SetCategoricalVariableValue("Spelling", "example");
            sentence.ChildComponents.Add(word);
        }
    }

    AudioSettings settings = new AndroidAudioTrackPlayerSettings { NumberOfOutputChannels = 2 };
    var hint = new HintSpeechTest(spec.Name)
    {
        SpeechMaterialSpecification = spec, StartList = start, IsPractiseTest = practice,
        MediaSet = new MediaSet { ParentTestSpecification = spec },
        Transducer = new AudioSystemSpecification(AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased, ref settings) { HostVolumeOutputLevel = 100 }
    };
    hint.Transducer.SetupMixer();
    hint.SignalLocationCandidates.Add(new VisualSoundSourceLocation(new SoundSourceLocation()) { Selected = true });
    hint.MaskerLocationCandidates.Add(new VisualSoundSourceLocation(new SoundSourceLocation()) { Selected = true });
    return hint;
}

sealed class MaskerProbe : HintSpeechTest
{
    private MaskerProbe() : base("Fixture") { }

    public static int Pick(int samples, int length, int count, int step) =>
        PickMaskerStart(samples, length, count, step);
}
