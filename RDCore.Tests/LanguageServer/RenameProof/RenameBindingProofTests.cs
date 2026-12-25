using RDCore.SDK.Runtime.Libraries;
using RDCore.Tests.Runtime.Libraries;
using System.Diagnostics;
using System.Globalization;
using System.IO.Abstractions;
using System.Text;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>
/// Renames every name a program declares, one at a time, through the language server, and compares what each written name means before and after, by the facts
/// of the static semantics that compile the program. It runs only when it is asked to: <c>RDCORE_RENAME_PROOF_OUT</c> is the folder its lists go in.
/// </summary>
/// <remarks>
/// <c>RDCORE_RENAME_PROOF_PROGRAMS</c> names the small programs to run, separated by commas; every one when it is not set.
/// <c>RDCORE_RENAME_PROOF_PROJECT</c> is the folder of a project, which is read and never written. <c>RDCORE_RENAME_PROOF_FROM</c> and
/// <c>RDCORE_RENAME_PROOF_COUNT</c> are the slice of its names, <c>RDCORE_RENAME_PROOF_NAMES</c> is a file of the numbers of the names to take, from that one on, <c>RDCORE_RENAME_PROOF_SPREAD</c> takes that many names evenly over the whole project instead,
/// and <c>RDCORE_RENAME_PROOF_MINUTES</c> is when it stops by itself. <c>RDCORE_RENAME_PROOF_WAY</c> is <c>short</c>, <c>whole</c>, or <c>both</c>, which
/// says where the two differ. <c>RDCORE_RENAME_PROOF_LIBRARIES</c> is a folder of library descriptions that are not the platform's.
/// </remarks>
[TestClass]
[TestCategory(TestCategories.Slow)]
public sealed class RenameBindingProofTests
{
    private static string? Setting(string name) => Environment.GetEnvironmentVariable($"RDCORE_RENAME_PROOF_{name}") is { Length: > 0 } value ? value : null;

    private static int Number(string name, int otherwise) => Setting(name) is { } value ? int.Parse(value, CultureInfo.InvariantCulture) : otherwise;

    private static string Output()
    {
        if (Setting("OUT") is not { } folder)
        {
            Assert.Inconclusive("RDCORE_RENAME_PROOF_OUT names no folder: the proof was not asked for.");
            return string.Empty;
        }

        _ = Directory.CreateDirectory(folder);
        return folder;
    }

    private static ILibrarySource Libraries()
        => Setting("LIBRARIES") is { } folder
            ? new CompositeLibrarySource(ShippedLibrariesTests.Platform, new DirectoryLibrarySource(new FileSystem(), folder))
            : ShippedLibrariesTests.Platform;

    // the compile errors of the program before anything is renamed, and each live name that is written like a declared one and that the compiler says
    // nothing of: what the proof can't check. Answers how many names those are.
    private static int WriteBefore(string path, RenameProver prover)
    {
        var lines = new StringBuilder().AppendLine("what\tplace\tline");
        foreach (var error in prover.Before.Errors.OrderBy(error => error.Id).ThenBy(error => error.File).ThenBy(error => error.Offset))
        {
            _ = lines.AppendLine(CultureInfo.InvariantCulture,
                $"error {error.Id}\t{prover.PlaceOf(error.File, error.Offset)}\t{(error.File < 0 ? "" : prover.Before.Texts[error.File].LineAt(error.Offset)).Replace('\t', ' ')}");
        }

        var names = prover.Targets.Select(target => target.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var unbound = prover.Before.Texts.SelectMany(text => text.Names)
            .Where(name => name.Region == TextRegion.Code && !name.IsDead && name.Meanings.Count == 0 && names.Contains(name.Name)).ToList();
        foreach (var name in unbound)
        {
            _ = lines.AppendLine($"no meaning: {RenameProver.ContextOf(name)}\t{prover.PlaceOf(name.File, name.Start)}\t{prover.Before.Texts[name.File].LineAt(name.Start).Replace('\t', ' ')}");
        }

        File.WriteAllText($"{path}.before.tsv", lines.ToString());
        return unbound.Count;
    }

    // one line per difference, and what was counted.
    private sealed class Report(string path)
    {
        private readonly List<(string Program, string? Card, ProofResult Result)> _results = [];

        public void Add(string program, string? card, ProofResult result)
        {
            _results.Add((program, card, result));
            var target = result.Target;
            var lines = new StringBuilder();
            foreach (var each in result.Differences)
            {
                _ = lines.AppendLine(string.Join('\t', new[] { program, card ?? string.Empty, target.Kind, target.Name, each.Check.ToString(), each.Kind, each.Place, each.Before, each.After }
                    .Select(value => value.ReplaceLineEndings(" ").Replace('\t', ' '))));
            }

            File.AppendAllText($"{path}.differences.tsv", lines.ToString());
            File.AppendAllText($"{path}.names.tsv", string.Join('\t', program, target.Kind, target.Name, target.Places.Count,
                result.Skipped ?? (result.Refusal is null ? "renamed" : $"refused: {result.Refusal}"), result.Edits, result.Differences.Count,
                result.Time.TotalMilliseconds.ToString("F0", CultureInfo.InvariantCulture)) + Environment.NewLine);
        }

        public int Differences => _results.Sum(each => each.Result.Differences.Count);

        public void Write(string head)
        {
            var text = new StringBuilder().AppendLine(head);
            var renamed = _results.Where(each => each.Result.Skipped is null && each.Result.Refusal is null).ToList();
            _ = text.AppendLine(CultureInfo.InvariantCulture, $"names {_results.Count}, renamed {renamed.Count}, refused {_results.Count(each => each.Result.Refusal is not null)}, "
                + $"skipped {_results.Count(each => each.Result.Skipped is not null)}, with a difference {_results.Count(each => each.Result.Differences.Count > 0)}");
            if (renamed.Count > 0)
            {
                var times = renamed.Select(each => each.Result.Time.TotalMilliseconds).Order().ToList();
                _ = text.AppendLine(CultureInfo.InvariantCulture, $"ms per renamed name: median {times[times.Count / 2]:F0}, mean {times.Average():F0}, longest {times[^1]:F0}");
            }

            _ = text.AppendLine("-- kinds of names");
            foreach (var group in _results.GroupBy(each => each.Result.Target.Kind).OrderBy(group => group.Key, StringComparer.Ordinal))
            {
                _ = text.AppendLine(CultureInfo.InvariantCulture, $"{group.Count(),6}  {group.Key}");
            }

            _ = text.AppendLine("-- counted, no difference");
            foreach (var group in _results.SelectMany(each => each.Result.Counts).GroupBy(each => each.Key).OrderBy(group => group.Key, StringComparer.Ordinal))
            {
                _ = text.AppendLine(CultureInfo.InvariantCulture, $"{group.Sum(each => each.Value),6}  {group.Key}");
            }

            _ = text.AppendLine("-- differences: places, names, check, kind of name, what, an example");
            foreach (var group in _results.SelectMany(each => each.Result.Differences.Select(difference => (each.Program, each.Result.Target, Difference: difference)))
                .GroupBy(each => (each.Difference.Check, each.Target.Kind, What: each.Difference.Kind)).OrderBy(group => group.Key.Check).ThenByDescending(group => group.Count()))
            {
                var (program, target, example) = group.First();
                _ = text.AppendLine(CultureInfo.InvariantCulture,
                    $"{group.Count(),6} {group.Select(each => (each.Program, each.Target)).Distinct().Count(),5}  {group.Key.Check} | {group.Key.Kind} | {group.Key.What} | {program} {target.Name} {example.Place}: {example.Before} => {example.After}");
            }

            File.WriteAllText($"{path}.summary.txt", text.ToString());
        }
    }

    private static void Reset(string path)
    {
        File.WriteAllText($"{path}.differences.tsv", "program\tcard\tkind of name\tname\tcheck\twhat\tplace\tbefore\tafter" + Environment.NewLine);
        File.WriteAllText($"{path}.names.tsv", "program\tkind\tname\tplaces\toutcome\tedits\tdifferences\tms" + Environment.NewLine);
    }

    // what the names of a program mean, before anything is renamed: how much of it the compiler says.
    private static string Coverage(CompiledNames names)
    {
        var code = names.Texts.SelectMany(text => text.Names).Where(name => name.Region == TextRegion.Code && !name.IsDead).ToList();
        return $"names written in live code {code.Count}, with a meaning {code.Count(name => name.Meanings.Count > 0)}, late-bound {code.Count(name => name.LateReceiver is not null)}, "
            + $"facts of a place with no name {names.Unplaced}, compile errors {names.Errors.Count}";
    }

    [ClassCleanup]
    public static void DeleteTheWrittenProjects()
    {
        if (Directory.Exists(ProofProgram.WrittenRoot))
        {
            Directory.Delete(ProofProgram.WrittenRoot, recursive: true);
        }
    }

    [TestMethod]
    public async Task EveryNameOfTheSmallPrograms_MeansTheSame_AfterItsRename()
    {
        var path = Path.Combine(Output(), "programs");
        Reset(path);
        var asked = Setting("PROGRAMS")?.Split(',');
        var report = new Report(path);
        var head = new StringBuilder();
        foreach (var written in SmallPrograms.All.Where(program => asked is null || asked.Contains(program.Name)))
        {
            try
            {
                var program = await ProofProgram.WrittenAsync(written);
                using var prover = await RenameProver.StartAsync(program, ShippedLibrariesTests.Platform);
                _ = head.AppendLine(CultureInfo.InvariantCulture, $"{written.Name}: names declared {prover.Targets.Count}, {Coverage(prover.Before)}"
                    + $"{string.Concat(prover.Compiled.Problems.Select(problem => $"; {problem}"))}"
                    + $"{string.Concat(prover.Before.Errors.Select(error => $"; error {error.Id} at {error.File}:{(error.File < 0 ? "" : prover.Before.Texts[error.File].LineAt(error.Offset))}"))}");
                foreach (var target in prover.Targets)
                {
                    report.Add(written.Name, written.Card, await prover.ProveAsync(target, whole: true, refusedFor: SmallPrograms.CardOfRefusal(written.Name, target.Name, null)));
                }

                foreach (var (oldName, newName) in written.Chosen)
                {
                    report.Add(written.Name, written.Card, await prover.ProveAsync(prover.Targets.First(target => target.Name == oldName), whole: true, newName,
                        SmallPrograms.CardOfRefusal(written.Name, oldName, newName)));
                }

                report.Add(written.Name, written.Card, prover.CompareDefinitions());
            }
            catch (Exception exception) when (exception is not AssertFailedException)
            {
                // one program that does not start says so, and the others go on.
                _ = head.AppendLine(CultureInfo.InvariantCulture, $"{written.Name}: NOT RUN, {exception}");
            }

            report.Write(head.ToString());
        }

        Assert.AreEqual(0, report.Differences, $"the differences are in {path}.differences.tsv");
    }

    [TestMethod]
    public async Task EveryNameOfAProject_MeansTheSame_AfterItsRename()
    {
        var folder = Output();
        if (Setting("PROJECT") is not { } project)
        {
            Assert.Inconclusive("RDCORE_RENAME_PROOF_PROJECT names no project.");
            return;
        }

        var watch = Stopwatch.StartNew();
        var program = await ProofProgram.ReadAsync(project);
        var from = Number("FROM", 0);
        var path = Path.Combine(folder, $"{program.Name}-{from}");
        Reset(path);
        using var prover = await RenameProver.StartAsync(program, Libraries());
        var targets = prover.Targets;
        var unbound = WriteBefore(path, prover);
        var head = new StringBuilder().AppendLine(CultureInfo.InvariantCulture,
                $"{program.Name}: files {program.Files.Count}, names declared {targets.Count}, {Coverage(prover.Before)}, like a declared name and without a meaning {unbound}, started in {watch.Elapsed.TotalSeconds:F1} s")
            .AppendLine("errors before: " + string.Join(", ", prover.Before.Errors.GroupBy(error => error.Id).Select(group => $"{group.Key} x{group.Count()}")))
            .AppendLine("modules not loaded: " + string.Join("; ", prover.Compiled.Problems));
        File.WriteAllLines($"{path}.targets.tsv", targets.Select((target, index)
            => string.Join('\t', index, target.Kind, target.Name, target.Places.Count, prover.PlaceOf(target.Places[0].File, target.Places[0].Offset), target.Key)));
        var indexes = Setting("NAMES") is { } chosen
            ? File.ReadAllLines(chosen).Select(line => int.Parse(line, CultureInfo.InvariantCulture)).Where(index => index >= from)
            : Setting("SPREAD") is null
            ? Enumerable.Range(from, Math.Max(0, Math.Min(Number("COUNT", int.MaxValue), targets.Count - from)))
            : Enumerable.Range(0, Number("SPREAD", 20)).Select(index => (int)((long)index * targets.Count / Number("SPREAD", 20))).Distinct();
        var way = Setting("WAY") ?? "whole";
        var limit = TimeSpan.FromMinutes(Number("MINUTES", 12));
        var report = new Report(path);
        var (whole, quick, unlike) = (TimeSpan.Zero, TimeSpan.Zero, 0);
        var next = -1;
        foreach (var index in indexes)
        {
            if (watch.Elapsed > limit)
            {
                next = index;
                break;
            }

            var result = await prover.ProveAsync(targets[index], whole: way != "short");
            if (way == "both")
            {
                var other = await prover.ProveAsync(targets[index], whole: false);
                (whole, quick) = (whole + result.Time, quick + other.Time);
                if (!result.Differences.ToHashSet().SetEquals(other.Differences))
                {
                    unlike++;
                    _ = head.AppendLine(CultureInfo.InvariantCulture, $"the short way answers {other.Differences.Count} differences for {targets[index].Name}, and the whole way {result.Differences.Count}");
                }
            }

            report.Add(program.Name, null, result);
            report.Write($"{head}at {index} after {watch.Elapsed.TotalSeconds:F0} s");
        }

        if (way == "both")
        {
            _ = head.AppendLine(CultureInfo.InvariantCulture, $"the whole way took {whole.TotalSeconds:F1} s, the short way {quick.TotalSeconds:F1} s; unlike answers {unlike}");
        }

        foreach (var (step, time) in prover.Times.OrderByDescending(each => each.Value))
        {
            _ = head.AppendLine(CultureInfo.InvariantCulture, $"time: {time.TotalSeconds,7:F1} s  {step}");
        }

        report.Write($"{head}{(next < 0 ? "finished" : $"stopped before {next}")} after {watch.Elapsed.TotalSeconds:F0} s");
        Assert.AreEqual(0, report.Differences, $"the differences are in {path}.differences.tsv");
    }
}
