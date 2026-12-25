using RDCore.Runtime.LanguageCore.Static;
using RDCore.Runtime.LanguageCore.Static.Abstract;
using RDCore.SDK.Model;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Model.Symbols.VBProject;
using RDCore.SDK.Runtime.Libraries;
using System.Diagnostics;
using System.Text.RegularExpressions;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>What a difference was found by.</summary>
internal enum ProofCheck
{
    Bindings,
    Errors,
    Text,
    Late,
    References,
    Definition,
    Refusal,
    Failure,
}

/// <summary>A name that is renamed: what declares it, and each place it is declared at.</summary>
internal sealed record class ProofTarget(string Kind, string Name, string Key, IReadOnlyList<(int File, int Offset)> Places, Uri? Owner)
{
    /// <summary>Whether it is a member of a class, which an object that only the run knows may have.</summary>
    public bool MayBeLateBound => Owner is not null;
}

/// <summary>A place where a rename changed what a name means, or left one out.</summary>
internal sealed record class ProofDifference(ProofCheck Check, string Kind, string Place, string Before, string After);

/// <summary>What became of the rename of one name.</summary>
internal sealed class ProofResult(ProofTarget target)
{
    public ProofTarget Target { get; } = target;

    public List<ProofDifference> Differences { get; } = [];

    /// <summary>What is counted, and is no difference.</summary>
    public Dictionary<string, int> Counts { get; } = [];

    /// <summary>Why it was not renamed, when the name is not the project's to rename.</summary>
    public string? Skipped { get; set; }

    public string? Refusal { get; set; }

    public int Edits { get; set; }

    public TimeSpan Time { get; set; }

    public void Count(string what, int by = 1) => Counts[what] = Counts.GetValueOrDefault(what) + by;
}

/// <summary>
/// Renames the names of a program one at a time through the server, and compares what every name of it means before and after.
/// </summary>
internal sealed partial class RenameProver : IDisposable
{
    /// <summary>The new name, which nothing of any program has.</summary>
    public const string Fresh = "ZqxRenamedZqx";

    private static readonly NameMeaning Late = new(CompiledNames.Late, -1, -1);

    private readonly ProofProgram _program;
    private readonly ProofCompiler _compiler;
    private readonly CompiledProgram _compiled;
    private readonly CompiledNames _before;
    private readonly ServerRename _server;

    private RenameProver(ProofProgram program, ProofCompiler compiler, CompiledProgram compiled, CompiledNames before, ServerRename server)
        => (_program, _compiler, _compiled, _before, _server) = (program, compiler, compiled, before, server);

    public CompiledNames Before => _before;

    public CompiledProgram Compiled => _compiled;

    public IReadOnlyDictionary<string, TimeSpan> Times => _compiler.Times;

    public IReadOnlyList<ProofTarget> Targets { get; private set; } = [];

    public static async Task<RenameProver> StartAsync(ProofProgram program, ILibrarySource libraries)
    {
        var compiler = new ProofCompiler(libraries);
        var compiled = await compiler.CompileAsync(program);
        var before = new CompiledNames(compiled);
        var server = await ServerRename.OpenAsync(compiled, libraries, before.Texts);
        var prover = new RenameProver(program, compiler, compiled, before, server);
        prover.Targets = prover.FindTargets();
        return prover;
    }

    public void Dispose() => _compiled.Dispose();

    [GeneratedRegex(@"^\s*Attribute\s+VB_Name\s*=\s*""(?<name>[^""\r\n]*)""", RegexOptions.IgnoreCase | RegexOptions.Multiline)]
    private static partial Regex ModuleName { get; }

    private List<ProofTarget> FindTargets()
    {
        var found = new List<(string Kind, string Name, string Key, int File, int Offset, Uri? Owner)>();
        var uses = _before.Texts.SelectMany(text => text.Names).Where(name => name.Region == TextRegion.Code)
            .SelectMany(name => name.Meanings.Select(meaning => (meaning.Key, Name: name))).ToLookup(each => each.Key, each => each.Name);

        // a file's own module is named by its attribute; a block's, in its header.
        foreach (var text in _before.Texts)
        {
            if (ModuleName.Match(text.Source) is { Success: true } attribute)
            {
                var name = attribute.Groups["name"];
                found.Add(("module", name.Value, $"module {name.Value}", text.File, name.Index, null));
            }

            found.AddRange(text.Names.Where(name => name.Region == TextRegion.Code && name.Meanings.Count == 0
                    && name.PreviousWord.ToUpperInvariant() is "CLASS" or "MODULE" or "NAMESPACE"
                    && _compiled.Modules.Any(module => module.Name.Equals(name.Name, StringComparison.OrdinalIgnoreCase)))
                .Select(name => ("module of a block", name.Name, $"module {name.Name}", text.File, name.Start, (Uri?)null)));
        }

        // a file that names no module is named by its file: its module is renamed where it is used.
        foreach (var module in _compiled.Modules.Where(module => !found.Any(each => each.Name.Equals(module.Name, StringComparison.OrdinalIgnoreCase))).ToList())
        {
            if (uses[CompiledNames.KeyOf(module.Uri)].FirstOrDefault() is { } use)
            {
                found.Add(("module named by its file", module.Name, $"module {module.Name}", use.File, use.Start, null));
            }
        }

        foreach (var declared in _before.Declared)
        {
            var symbol = declared.Symbol;
            if (symbol is VBModuleSymbol or VBPredeclaredInstanceSymbol)
            {
                continue;
            }

            var kind = KindOf(symbol);
            var owner = IsClassMember(symbol) ? symbol.ParentUri : null;
            if (declared.Written is { } written)
            {
                found.Add((kind, symbol.Name, declared.Meaning.Key, written.File, written.Start, owner));
            }
            else if (uses[declared.Meaning.Key].FirstOrDefault(use => use.Name.Equals(symbol.Name, StringComparison.OrdinalIgnoreCase)) is { } use)
            {
                // a form's control is declared by its designer.
                found.Add((symbol.GetProperty(SymbolProperties.DesignerControl) ? "control" : $"{kind}, declared in no text", symbol.Name,
                    declared.Meaning.Key, use.File, use.Start, owner));
            }
        }

        found.AddRange(_before.Labels.Select(label
            => ("label", label.Name, $"label {label.Name} {label.File} {label.Start}", label.File, label.Start, (Uri?)null)));

        // a project is named in its project file, and by what qualifies a name with it.
        foreach (var workspace in _program.Workspaces)
        {
            var resolved = _compiled.Provider.Session.Symbols.Resolver.ResolveQualifier(workspace.Project.Name, ScopeKind.Global, _compiled.Modules[0].Uri);
            if (resolved.Symbol is VBProjectSymbol project && uses[CompiledNames.KeyOf(project.Uri)]
                    .FirstOrDefault(use => use.Name.Equals(workspace.Project.Name, StringComparison.OrdinalIgnoreCase)) is { } use)
            {
                found.Add(("project", use.Name, CompiledNames.KeyOf(project.Uri), use.File, use.Start, null));
            }
        }

        // a name of a referenced project is renamed from where the referencing project uses it, too.
        if (_program.Workspaces.Count > 1)
        {
            var elsewhere = found.Where(each => _program.Files[each.File].Root != _program.Workspace.Root).DistinctBy(each => each.Name).ToList();
            foreach (var (kind, name, _, _, _, owner) in elsewhere)
            {
                var used = _before.Texts.Where(text => _program.Files[text.File].Root == _program.Workspace.Root).SelectMany(text => text.Names)
                    .FirstOrDefault(each => !each.IsDeclaration && each.Name.Equals(name, StringComparison.OrdinalIgnoreCase)
                        && each.Meanings.Any(meaning => meaning.File < 0 && meaning != Late));
                if (used is not null)
                {
                    found.Add(($"{kind} of a referenced project, where it is used", name, $"used {name}", used.File, used.Start, owner));
                }
            }
        }

        // a property's accessors are one name, and so are the declarations of a name in the branches of an #If.
        return
        [
            .. found.DistinctBy(each => (each.File, each.Offset)).GroupBy(each => (each.Key, each.Kind))
                .Select(group => new ProofTarget(
                    group.First().Kind, group.First().Name, group.Key.Key, [.. group.Select(each => (each.File, each.Offset))], group.First().Owner))
                .OrderBy(target => target.Places[0]),
        ];
    }

    private static string KindOf(Symbol symbol) => symbol switch
    {
        VBParameterSymbol => "parameter",
        VBLocalVariableSymbol { DeclaredBy: LocalDeclarationKind.Implicit } => "local, implicit",
        VBLocalVariableSymbol => "local",
        VBPropertyGetMemberSymbol or VBPropertyLetMemberSymbol or VBPropertySetMemberSymbol => "property",
        VBUserDefinedTypeMemberSymbol => "Type",
        VBEnumMemberSymbol => "Enum",
        VBEventMemberSymbol => "event",
        VBUserDefinedTypeFieldSymbol => "field of a Type",
        _ => symbol.Kind.ToString(),
    };

    // whether a member of an object that is only known when the code runs may be the symbol.
    private bool IsClassMember(Symbol symbol)
        => symbol is AccessibleTypedSymbol { AccessModifier: not AccessModifier.Private } and not (VBUserDefinedTypeMemberSymbol or VBEnumMemberSymbol or VBEventMemberSymbol)
            && _compiled.Modules.FirstOrDefault(module => module.Uri.AbsoluteUri == symbol.ParentUri.AbsoluteUri) is { } module
            && module.Kind != RDCore.SDK.Model.AST.Declarations.ModuleType.StdModule;

    /// <summary>Renames a target, and compares.</summary>
    /// <param name="target">The name.</param>
    /// <param name="whole">Whether the program is compiled again as a whole, and not only what the rename can touch.</param>
    /// <param name="chosen">The new name, when it is one the program may have; a fresh one otherwise.</param>
    /// <param name="refusedFor">The card that says the server is to refuse the rename, when one does.</param>
    public async Task<ProofResult> ProveAsync(ProofTarget target, bool whole, string? chosen = null, string? refusedFor = null)
    {
        var watch = Stopwatch.StartNew();
        var result = new ProofResult(target);
        try
        {
            await ProveAsync(target, whole, chosen, refusedFor, result);
        }
        catch (Exception exception) when (exception is not OutOfMemoryException)
        {
            result.Differences.Add(new(ProofCheck.Failure, exception.GetType().Name, PlaceOf(target.Places[0].File, target.Places[0].Offset),
                string.Empty, $"{exception.Message} {exception.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}"));
        }

        result.Time = watch.Elapsed;
        return result;
    }

    private async Task ProveAsync(ProofTarget target, bool whole, string? chosen, string? refusedFor, ProofResult result)
    {
        var newName = chosen ?? Fresh;
        var watch = Stopwatch.StartNew();
        var (file, offset) = target.Places[0];
        var asked = _before.Texts[file].Source[offset] == '[' ? offset + 1 : offset;
        var (named, refusal) = _server.Prepare(file, asked);
        if (named is not null && !named.Equals(target.Name, StringComparison.OrdinalIgnoreCase))
        {
            // the name of a handler, or of an implementation, is its source's and its event's: each part is renamed with what it names.
            result.Skipped = "named by its parts";
            return;
        }

        var (edit, notRenamed) = refusal is null ? _server.Rename(file, asked, newName) : (null, refusal);
        if (edit is null)
        {
            result.Refusal = KindOfRefusal(notRenamed ?? "no answer");
            if (refusedFor is not null)
            {
                result.Count($"refused rightly: {refusedFor}");
                return;
            }

            result.Differences.Add(new(ProofCheck.Refusal, result.Refusal, PlaceOf(file, offset), target.Name, notRenamed ?? string.Empty));
            return;
        }

        if (refusedFor is not null)
        {
            result.Differences.Add(new(ProofCheck.Refusal, $"accepted, and is to be refused: {refusedFor}", PlaceOf(file, offset), target.Name, newName));
        }

        var certain = _server.Apply(edit, confirmed: false, newName);
        result.Edits = certain.Edits.Count;
        if (certain.Edits.Count == 0)
        {
            result.Differences.Add(new(ProofCheck.Failure, "no edit", PlaceOf(file, offset), target.Name, string.Empty));
            return;
        }

        _compiler.Took("rename", watch);
        CompareUses(target, certain, result);
        _compiler.Took("compare the uses", watch);
        await CompareProgramsAsync(target, certain, whole, chosen, chosen is null ? string.Empty : " (chosen name)", result);
        if (certain.Edits.Any(each => each.Confirmation != EditConfirmation.None))
        {
            await CompareProgramsAsync(target, _server.Apply(edit, confirmed: true, newName), whole, chosen, " (all confirmed)", result);
        }
    }

    [GeneratedRegex(@"'[^']*'|""[^""]*""|\S+\.(bas|cls|frm|doccls|rdc)\b|\d+")]
    private static partial Regex Particulars { get; }

    private static string KindOfRefusal(string message) => Particulars.Replace(message, "…");

    internal string PlaceOf(int file, int offset)
    {
        if (file < 0)
        {
            return "-";
        }

        var position = _before.Texts[file].PositionOf(offset);
        return $"{_program.Files[file].RelativePath}:{position.Line + 1}:{position.Character + 1}";
    }

    // how a name is written: what differences are grouped by.
    internal static string ContextOf(WrittenName name)
    {
        var where = name.Region != TextRegion.Code ? name.Region.ToString().ToLowerInvariant() : name.IsDead ? "excluded branch" : "code";
        var how = name.IsDeclaration ? "declaration"
            : name.After.StartsWith(":=", StringComparison.Ordinal) ? "named argument"
            : name.Before is '.' or '!' ? $"after '{name.Before}'"
            : name.IsJump ? "jump"
            : name.PreviousWord.ToUpperInvariant() is "AS" or "NEW" or "IS" or "IMPLEMENTS" or "RAISEEVENT" or "OPTION" or "ATTRIBUTE" or "END" or "EXIT" or "CALL"
                ? $"after {name.PreviousWord}"
            : name.Before == '*' ? "after '*'"
            : name.After.StartsWith('.') ? "before '.'"
            : "name";
        return $"{where}, {how}";
    }

    private static WrittenName? NameAround(WrittenText text, int offset)
        => text.At(offset) ?? text.Names.LastOrDefault(name => name.Start <= offset && offset < name.End);

    // what is not edited and has the old name, and what Find All References lists.
    private void CompareUses(ProofTarget target, RenamedProgram renamed, ProofResult result)
    {
        var edited = new Dictionary<(int File, int Start), EditConfirmation>();
        foreach (var edit in renamed.Edits)
        {
            if (edit.Confirmation == EditConfirmation.InString)
            {
                result.Count("edit to confirm in a string");
            }
            else if (NameAround(_before.Texts[edit.File], edit.Start) is { } name)
            {
                edited[(edit.File, name.Start)] = edit.Confirmation;
                if (edit.Confirmation == EditConfirmation.LateBound)
                {
                    result.Count("late-bound use to confirm");
                    if (target.Owner is { } owner && KnownOfReceiver(name) is { IsComplete: true, Classes: [_, ..] } known && known.Classes.All(IsOfProgram)
                        && !known.Classes.Any(each => CanBe(each, owner)))
                    {
                        result.Differences.Add(new(ProofCheck.Late, "offered to confirm, though the code says the object is of another class",
                            PlaceOf(name.File, name.Start), name.LateReceiver ?? "?", Described(known)));
                    }
                }
            }
            else
            {
                var isAttribute = ModuleName.Match(_before.Texts[edit.File].Source) is { Success: true } attribute
                    && attribute.Groups["name"].Index == edit.Start;
                result.Count(isAttribute ? "edit that is no use: VB_Name" : "edit that is no use: other text");
            }
        }

        var meanings = target.Places.Select(place => _before.Texts[place.File].At(place.Offset))
            .SelectMany(name => name?.Meanings.AsEnumerable() ?? []).ToHashSet();
        var isLocal = target.Kind.StartsWith("local", StringComparison.Ordinal) || target.Kind.StartsWith("parameter", StringComparison.Ordinal) || target.Kind == "label";
        var procedure = _before.ProcedureAt(target.Places[0].File, target.Places[0].Offset);
        foreach (var name in _before.Texts.SelectMany(text => text.Names))
        {
            if (!name.Name.Equals(target.Name, StringComparison.OrdinalIgnoreCase) || edited.ContainsKey((name.File, name.Start)))
            {
                continue;
            }

            if (name.Meanings.Contains(Late))
            {
                if (target.Owner is { } owner)
                {
                    var known = KnownOfReceiver(name);
                    var kind = known is null ? "left out in silence, nothing known of the object"
                        : !known.IsComplete ? "left out in silence, not every class known"
                        : known.Classes.Any(each => CanBe(each, owner)) ? "left out in silence, the object can be of the member's class"
                        : null;
                    if (kind is null)
                    {
                        result.Count("late-bound use of an object that can't have the member");
                    }
                    else
                    {
                        result.Differences.Add(new(ProofCheck.Late, kind, PlaceOf(name.File, name.Start), name.LateReceiver ?? "?", Described(known)));
                    }
                }

                continue;
            }

            // a name that means the target is told by the bindings, before and after.
            if (name.Meanings.Count > 0)
            {
                result.Count(name.Meanings.Overlaps(meanings) && meanings.Count > 0 ? "left out, bound to the target" : "explained: means something else");
                continue;
            }

            // a designer's lines are properties and classes of controls, but for the name in a Begin line; a directive's names are constants of their own.
            if (name.Region == TextRegion.Designer && !(_before.Texts[name.File].LineAt(name.Start) is var line
                    && line.StartsWith("Begin ", StringComparison.OrdinalIgnoreCase) && line.EndsWith(name.Name, StringComparison.OrdinalIgnoreCase)))
            {
                result.Count("explained: a designer's property");
                continue;
            }

            if (name.Region == TextRegion.Directive)
            {
                result.Count("explained: a conditional compilation constant");
                continue;
            }

            if (IsKeywordThere(name))
            {
                result.Count("explained: a keyword where it is written");
                continue;
            }

            // a name after a '.', or before a ':=', is of what it is accessed on, or called.
            if (name.Before is not ('.' or '!') && !name.After.StartsWith(":=", StringComparison.Ordinal))
            {
                if (isLocal && procedure is not null && _before.ProcedureAt(name.File, name.Start) != procedure)
                {
                    result.Count("explained: outside the procedure that declares the name");
                    continue;
                }

                if (_before.IsDeclaredInItsProcedure(name, target.Places))
                {
                    result.Count("explained: its own procedure declares it");
                    continue;
                }
            }

            result.Differences.Add(new(ProofCheck.Text, $"left out, no reason known: {ContextOf(name)}", PlaceOf(name.File, name.Start),
                _before.Texts[name.File].LineAt(name.Start), string.Empty));
        }

        CompareReferences(target, edited, result);
    }

    // a word that a declaration can have for a name, where the language reads it as its own: As Object, On Error, Debug.Assert, Open ... For Output.
    private bool IsKeywordThere(WrittenName name)
    {
        var source = _before.Texts[name.File].Source;
        return source[name.Start] != '[' && (name.PreviousWord.ToUpperInvariant(), name.Name.ToUpperInvariant()) switch
        {
            ("AS" or "NEW", "OBJECT" or "ANY" or "STRING" or "LONG" or "INTEGER" or "BOOLEAN" or "DATE" or "BYTE" or "SINGLE" or "DOUBLE" or "CURRENCY" or "DECIMAL"
                or "VARIANT" or "LONGPTR" or "LONGLONG") => true,
            ("ON", "ERROR") or ("OPTION", _) or ("COMPARE", _) => true,
            ("FOR", "INPUT" or "OUTPUT" or "RANDOM" or "APPEND" or "BINARY") => true,
            (_, "ASSERT" or "PRINT") => name.Before == '.' && DebugObject.IsMatch(source[Math.Max(0, name.Start - 20)..name.Start]),
            _ => false,
        };
    }

    [GeneratedRegex(@"(?<![\w.])Debug\s*\.\s*\z", RegexOptions.IgnoreCase)]
    private static partial Regex DebugObject { get; }

    private static bool IsModuleOrProject(ProofTarget target)
        => target.Kind.StartsWith("module", StringComparison.Ordinal) || target.Kind.StartsWith("project", StringComparison.Ordinal);

    // what Find All References lists where the name is declared; a module's and a project's, where it is used too.
    private void CompareReferences(ProofTarget target, Dictionary<(int File, int Start), EditConfirmation> edited, ProofResult result)
    {
        // it gives the uses of one accessor of a property where it is asked: together they are the uses of its name.
        var (listed, incomplete) = Listed(target.Places);
        // one use of each way to write it: what is listed is the same whichever is asked.
        var uses = IsModuleOrProject(target)
            ? edited.Where(each => each.Value == EditConfirmation.None && !target.Places.Contains((each.Key.File, each.Key.Start))
                && _before.Texts[each.Key.File].At(each.Key.Start) is { Region: TextRegion.Code }).Select(each => each.Key).Order()
                .DistinctBy(place => ContextOf(_before.Texts[place.File].At(place.Start)!)).ToList()
            : [];
        if (uses.Count > 0)
        {
            if (listed.Count == 0)
            {
                result.Differences.Add(new(ProofCheck.References, "nothing is listed where it is declared", PlaceOf(target.Places[0].File, target.Places[0].Offset),
                    _before.Texts[target.Places[0].File].LineAt(target.Places[0].Offset), $"{edited.Count} edited"));
            }
            else
            {
                CompareListed(edited, listed, incomplete, string.Empty, result);
            }

            foreach (var place in uses)
            {
                var (listedThere, incompleteThere) = Listed([place]);
                CompareListed(edited, listedThere, incompleteThere, $", asked at a use ({ContextOf(_before.Texts[place.File].At(place.Start)!)})", result);
            }

            return;
        }

        CompareListed(edited, listed, incomplete, string.Empty, result);
    }

    private (HashSet<(int File, int Start)> Places, string? Incomplete) Listed(IEnumerable<(int File, int Offset)> asked)
    {
        var listed = new HashSet<(int File, int Start)>();
        string? message = null;
        foreach (var (file, offset) in asked)
        {
            var (places, incomplete) = _server.References(file, _before.Texts[file].Source[offset] == '[' ? offset + 1 : offset);
            message ??= incomplete;
            listed.UnionWith(places.Where(place => place.File >= 0)
                .Select(place => (place.File, NameAround(_before.Texts[place.File], place.Offset)?.Start ?? place.Offset)));
        }

        return (listed, message);
    }

    private void CompareListed(
        Dictionary<(int File, int Start), EditConfirmation> edited, HashSet<(int File, int Start)> listed, string? incomplete, string asked, ProofResult result)
    {
        var toConfirm = false;
        foreach (var (file, start) in edited.Keys.Where(place => !listed.Contains(place)))
        {
            var name = _before.Texts[file].At(start)!;
            if (name.Region == TextRegion.Designer)
            {
                result.Count("edit that is no use: designer");
            }
            else if (edited[(file, start)] == EditConfirmation.LateBound && incomplete is not null)
            {
                toConfirm = true;
                result.Count("late-bound use that is not listed, and the list says it is not complete");
            }
            else
            {
                var confirmed = edited[(file, start)] == EditConfirmation.None ? string.Empty : ", to confirm, and the list says nothing of it";
                result.Differences.Add(new(ProofCheck.References, $"edited and not listed: {ContextOf(name)}{confirmed}{asked}",
                    PlaceOf(file, start), _before.Texts[file].LineAt(start), string.Empty));
            }
        }

        if (incomplete is not null && !toConfirm)
        {
            result.Count("the list says it is not complete, and nothing to confirm is missing");
        }

        foreach (var (file, start) in listed.Where(place => !edited.ContainsKey(place)))
        {
            if (_before.Texts[file].At(start) is { } name)
            {
                result.Differences.Add(new(ProofCheck.References, $"listed and not edited: {ContextOf(name)}{asked}", PlaceOf(file, start),
                    _before.Texts[file].LineAt(start), string.Empty));
            }
            else
            {
                result.Count("listed where no name is written");
            }
        }
    }

    // the classes the static semantics say the object of a late-bound member can be of; null when they say nothing.
    private PossibleClasses? KnownOfReceiver(WrittenName name)
    {
        if (name.LateObject is null || name.LateScope is null || _server.ContextOf(name.File) is not { } context
            || context.Modules.FirstOrDefault(module => module.Module.AbsoluteUri == ModuleOf(name.LateScope).AbsoluteUri) is not { } module)
        {
            return null;
        }

        return AssignedClasses.Instance.ClassesOf(new PossibleClassesQuery(
            new StaticEvaluationContext(context.Resolver, context.ScopeTree.ScopeFor(name.LateScope), Environment: context.Environment),
            name.LateObject, context.ScopeTree, module.Module, module.Syntax));
    }

    private static string Described(PossibleClasses? known)
        => known is null ? string.Empty : string.Join(", ", known.Classes.Select(each => SymbolUri.PathOf(each.Uri)));

    private bool IsOfProgram(SemanticId known) => _compiled.Modules.Any(module => IsSame(module.Uri, known.Uri));

    private static bool IsSame(Uri one, Uri other) => one.AbsoluteUri.Equals(other.AbsoluteUri, StringComparison.OrdinalIgnoreCase);

    // an object known by an interface can be of a class that implements it. An object of a class that implements the owner has the owner's members only by the
    // interface, which a late-bound access does not ask for.
    private bool CanBe(SemanticId known, Uri owner)
        => IsSame(known.Uri, owner)
            || (_compiled.Provider.Session.Symbols.TryGetModule(owner, out var symbol) && symbol is VBClassModuleSymbol declaring
                && declaring.ImplementedInterfaceNames.Any(each => each.Split('.')[^1].Trim('[', ']').Equals(SymbolUri.ModuleNameOf(known.Uri), StringComparison.OrdinalIgnoreCase)));

    private static Uri ModuleOf(Uri symbol) => SymbolUri.Module(SymbolUri.ProjectRootOf(symbol), SymbolUri.ModuleNameOf(symbol));

    // the program compiled again: what every name means, and what is wrong with it.
    private async Task CompareProgramsAsync(ProofTarget target, RenamedProgram renamed, bool whole, string? chosen, string applied, ProofResult result)
    {
        IReadOnlySet<int>? codeOf = whole ? null
            : _program.Files.Where(file => !ReferenceEquals(file.Source, renamed.Program.Files[file.Id].Source)
                    || _before.Texts[file.Id].Names.Any(name => name.Name.Equals(target.Name, StringComparison.OrdinalIgnoreCase)))
                .Select(file => file.Id).ToHashSet();
        using var compiled = await _compiler.CompileAsync(renamed.Program, codeOf);
        var watch = Stopwatch.StartNew();
        var after = new CompiledNames(compiled);
        _compiler.Took("read what names mean", watch);
        var old = target.Name.ToLowerInvariant();
        var fresh = (chosen ?? Fresh).ToLowerInvariant();

        // a chosen name can be another declaration's too: only the renamed one has the old name back.
        var renamedPlaces = target.Places.Select(place => (place.File, renamed.Map(place.File, place.Offset))).ToHashSet();

        NameMeaning Moved(NameMeaning meaning) => meaning.File < 0 ? meaning : meaning with { Offset = renamed.Map(meaning.File, meaning.Offset) };
        NameMeaning Named(NameMeaning meaning) => chosen is not null && !renamedPlaces.Contains((meaning.File, meaning.Offset))
            ? meaning
            : meaning with { Key = meaning.Key.Replace(fresh, old, StringComparison.Ordinal) };

        foreach (var text in _before.Texts)
        {
            // the code of a file that could not change was not loaded again: its names have no meanings to compare.
            if (codeOf is not null && !codeOf.Contains(text.File))
            {
                continue;
            }

            foreach (var name in text.Names)
            {
                var now = after.Texts[text.File].At(renamed.Map(text.File, name.Start));
                if (now is null)
                {
                    result.Differences.Add(new(ProofCheck.Bindings, $"no name there any more: {ContextOf(name)}{applied}", PlaceOf(name.File, name.Start),
                        text.LineAt(name.Start), string.Empty));
                    continue;
                }

                var was = name.Meanings.Select(Moved).ToHashSet();
                var isNow = now.Meanings.Select(Named).ToHashSet();
                if (was.SetEquals(isNow))
                {
                    continue;
                }

                var kind = isNow.Count == 0 ? "means nothing now" : was.Count == 0 ? "meant nothing before" : "means something else";
                result.Differences.Add(new(ProofCheck.Bindings, $"{kind}: {ContextOf(name)}{applied}", PlaceOf(name.File, name.Start),
                    $"{text.LineAt(name.Start)} -> {Described(was.Except(isNow))}", Described(isNow.Except(was))));
            }
        }

        var known = _before.Errors.Select(error => error with { Offset = error.File < 0 ? -1 : renamed.Map(error.File, error.Offset) })
            .GroupBy(error => error).ToDictionary(group => group.Key, group => group.Count());
        foreach (var group in after.Errors.GroupBy(error => error))
        {
            if (group.Count() > known.GetValueOrDefault(group.Key))
            {
                var line = group.Key.File < 0 ? string.Empty : after.Texts[group.Key.File].LineAt(group.Key.Offset);
                result.Differences.Add(new(ProofCheck.Errors, $"new error {group.Key.Id}{applied}",
                    group.Key.File < 0 ? "-" : $"{renamed.Program.Files[group.Key.File].RelativePath}:{after.Texts[group.Key.File].PositionOf(group.Key.Offset).Line + 1}",
                    string.Empty, line));
            }
        }

        foreach (var problem in compiled.Problems.Select(each => each.Replace(chosen ?? Fresh, target.Name, StringComparison.OrdinalIgnoreCase))
            .Except(_compiled.Problems, StringComparer.OrdinalIgnoreCase))
        {
            result.Differences.Add(new(ProofCheck.Errors, $"a module does not load{applied}", "-", string.Empty, problem));
        }

        // where the jumps of a procedure go does not change with a name.
        var jumps = after.Jumps.ToLookup(each => each.Key.Replace(fresh, old, StringComparison.Ordinal), each => each.Value);
        foreach (var (procedure, signature) in _before.Jumps)
        {
            if (jumps[procedure].FirstOrDefault() is { } now && now != signature)
            {
                result.Differences.Add(new(ProofCheck.Bindings, $"jumps go elsewhere{applied}", procedure, signature, now));
            }
        }
    }

    private static string Described(IEnumerable<NameMeaning> meanings)
        => string.Join(" + ", meanings.Select(meaning => $"{meaning.Key[(meaning.Key.IndexOf('#') + 1)..]}@{meaning.File}:{meaning.Offset}").Order());

    /// <summary>
    /// Go to Definition of every name that means a declaration of the program: each that does not go there is a difference.
    /// </summary>
    public ProofResult CompareDefinitions()
    {
        var result = new ProofResult(new ProofTarget("every name", "Go to Definition", string.Empty, [(0, 0)], null));
        foreach (var name in _before.Texts.SelectMany(text => text.Names))
        {
            var declared = name.Meanings.Where(meaning => meaning.File >= 0).ToList();
            var inferred = string.Empty;
            if (name.Meanings.Contains(Late) && KnownOfReceiver(name) is { IsComplete: true, Classes: [_, ..] } known)
            {
                // the member of each class the object can be of, when each declares it.
                var members = known.Classes.Select(each => _before.Declared.FirstOrDefault(member => member.Written is not null
                    && member.Symbol.Name.Equals(name.Name, StringComparison.OrdinalIgnoreCase) && IsSame(member.Symbol.ParentUri, each.Uri))?.Meaning).ToList();
                if (members.All(member => member is not null))
                {
                    declared = [.. members.Select(member => member!.Value)];
                    inferred = ", late-bound, of a class the code says";
                }
            }

            if (declared.Count == 0 || name.IsDeclaration || name.Region != TextRegion.Code)
            {
                continue;
            }

            var places = _server.Definitions(name.File, _before.Texts[name.File].Source[name.Start] == '[' ? name.Start + 1 : name.Start).ToList();
            if (places.Any(place => place.File >= 0 && declared.Any(meaning => meaning.File == place.File
                && NameAround(_before.Texts[place.File], place.Offset)?.Start == meaning.Offset)))
            {
                result.Count("goes to the declaration");
                continue;
            }

            var isThere = places.Any(place => place.File >= 0 && declared.Any(meaning => meaning.File == place.File
                && _before.Texts[place.File].PositionOf(place.Offset).Line == _before.Texts[place.File].PositionOf(meaning.Offset).Line));
            result.Differences.Add(new(ProofCheck.Definition, $"{(places.Count == 0 ? "goes nowhere" : isThere ? "goes to the line, not to the name" : "goes elsewhere")}: {ContextOf(name)}{inferred}",
                PlaceOf(name.File, name.Start), Described(declared), string.Join(" + ", places.Select(place => PlaceOf(place.File, place.Offset)))));
        }

        return result;
    }
}
