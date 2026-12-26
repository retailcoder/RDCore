using RDCore.Runtime.LanguageCore.Errors;
using RDCore.SDK.Extensibility.Annotations;
using RDCore.SDK.Model;
using RDCore.SDK.Model.AST;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Declarations;
using RDCore.SDK.Model.AST.Directives;
using RDCore.SDK.Model.Errors;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Workspace;
using System.Collections.Immutable;

namespace RDCore.Runtime.LanguageCore.Static;

// the module of a file, or of one of its Class or Module blocks (IsBlock), with its own parse (RDCoreDocument.ParseOf), whose tree
// is not null. A block's module has what its header states (IsCreatable, Visibility) and where its header writes each word (Block).
public sealed record class ModulePart(string Name, ModuleType Kind, ModuleParseResult Parse)
{
    public bool IsBlock { get; init; }

    public bool IsCreatable { get; init; }

    public AccessModifier? Visibility { get; init; }

    // the block's module, with the range of each word of its header (BlockModule.NameRange and the others); none for a file's own module.
    public BlockModule? Block { get; init; }

    // the modules a file declares: its own, named and of the kind given, then each block's, in the order the file writes them.
    public static IEnumerable<ModulePart> PartsOf(Uri file, string name, ModuleType kind, ModuleParseResult parse)
    {
        var document = new RDCoreDocument(file, parse);
        yield return new ModulePart(name, kind, document.ParseOf(file)!);
        foreach (var block in parse.BlockModules)
        {
            yield return new ModulePart(block.Name, block.Kind, document.ParseOf(block.Uri)!)
            {
                IsBlock = true,
                IsCreatable = block.IsCreatable,
                Visibility = block.Visibility,
                Block = block,
            };
        }
    }
}

// why what a module writes has no effect where it is written: a modifier of its header or an annotation.
public enum RedundantStatementKind
{
    // Creatable on a class that no other project sees.
    CreatableNotExposed,

    // '@Exposed in a Class block whose header states the visibility, which alone says whether other projects see the class.
    ExposedAnnotation,

    // '@Exposed in a Class block whose header states no visibility: the class is not exposed, and a Public in the header would expose it.
    ExposedAnnotationWithoutVisibility,
}

// what a module writes to no effect, where it writes it.
public readonly record struct RedundantStatement(SourceLocation Location, RedundantStatementKind Kind);

// a module of a project (ModuleAssembly.Of). Redundant is what it writes to no effect: Creatable on a class that no other project sees, an '@Exposed
// annotation in a Class block. Part is the module of the file or block that declares it.
public sealed record class AssembledModule(string Name, ModuleType Kind, ModuleParseResult Parse, ModuleDirectives Directives)
{
    public ImmutableArray<RedundantStatement> Redundant { get; init; } = [];

    public required ModulePart Part { get; init; }
}

// a module that is invalid: it does not load.
public sealed record class RefusedModule(string Name, ImmutableArray<VBCompileErrorInfo> Errors);

// RD-VBAL §5.1: one file or block declares a module. A file states each of its directives with an attribute (Option Private Module for a standard module),
// a block with its header's words and the '@PredeclaredId annotation. A directive that is not stated is the default of a module that declares none, except
// that a class of a block is not creatable (VB_Creatable = False) unless its header writes Creatable, as a new MS-VBA class is not: a project that
// references its project cannot New it, and its own project can.
public static class ModuleAssembly
{
    private enum Directive
    {
        Exposed,
        Creatable,
        PrivateModule,
        PredeclaredId,
        Extensible,
    }

    // a directive as a module states it, and where.
    private readonly record struct Statement(Directive Directive, bool Value, SourceLocation Location);

    // the modules declared, and those that are invalid, in the order of each name's first declaration, which is the order the project lists its files, and the
    // order each file writes its blocks.
    public static (ImmutableArray<AssembledModule> Modules, ImmutableArray<RefusedModule> Refused) Of(IEnumerable<ModulePart> parts)
    {
        var modules = ImmutableArray.CreateBuilder<AssembledModule>();
        var refused = ImmutableArray.CreateBuilder<RefusedModule>();
        foreach (var named in parts.GroupBy(part => part.Name, StringComparer.OrdinalIgnoreCase))
        {
            var declared = named.ToArray();
            var part = declared[0];
            var name = part.Name;
            if (declared.Length > 1)
            {
                refused.Add(new RefusedModule(name, [.. NameTaken(declared, name)]));
                continue;
            }

            var statements = StatementsOf(part, part.Kind).DistinctBy(statement => statement.Directive).ToArray();
            var stated = statements.ToDictionary(statement => statement.Directive, statement => statement.Value);
            var parse = part.Parse;
            // what is not stated is what the tree reads of a module that states nothing (a block states none of its directives with an attribute).
            bool Value(Directive directive, bool otherwise) => stated.TryGetValue(directive, out var value) ? value : otherwise;
            var read = parse.SyntaxTree.GetModuleDirectives();
            var directives = read with
            {
                Exposed = Value(Directive.Exposed, read.Exposed),
                Creatable = Value(Directive.Creatable, !part.IsBlock && read.Creatable),
                PrivateModule = Value(Directive.PrivateModule, read.PrivateModule),
                PredeclaredId = Value(Directive.PredeclaredId, read.PredeclaredId),
                Extensible = Value(Directive.Extensible, read.Extensible),
            };

            // what no other project sees, no other project creates.
            var redundant = ImmutableArray.CreateBuilder<RedundantStatement>();
            if (part.IsBlock && part.IsCreatable && part.Kind.IsClass() && !directives.Exposed)
            {
                redundant.Add(new(HeaderLocationOf(part, part.Block?.CreatableRange), RedundantStatementKind.CreatableNotExposed));
            }

            // the header of a Class block alone states whether other projects see the class: nothing reads an '@Exposed of the block.
            if (part.IsBlock && part.Kind.IsClass())
            {
                redundant.AddRange(AnnotationsOf(part, Exposed).Select(annotation => new RedundantStatement(annotation.SourceLocation, part.Visibility is null
                    ? RedundantStatementKind.ExposedAnnotationWithoutVisibility
                    : RedundantStatementKind.ExposedAnnotation)));
            }

            modules.Add(new AssembledModule(name, part.Kind, parse, directives) { Redundant = redundant.ToImmutable(), Part = part });
        }

        return (modules.ToImmutable(), refused.ToImmutable());
    }

    // MS-VBAL §4.2: two modules of one name, and neither is the module of that name (ModuleNameStaticSemantics.NamesTakenTwice). Each is reported where it
    // says its name: a file's VB_Name, a block's header.
    private static IEnumerable<VBCompileErrorInfo> NameTaken(IReadOnlyList<ModulePart> parts, string name)
        => parts.Select(part => part.IsBlock
            ? VBCompileErrorInfo.For(VBCompileErrorId.NameConflictsWithModuleProjectOrLibrary, HeaderLocationOf(part, part.Block?.NameRange),
                string.Format(Exceptions.VBCompileError_ModuleNameTaken_Verbose, name))
            : ModuleNameStaticSemantics.NameTaken(part.Parse.SyntaxTree!, name));

    // what a module states of its directives, in the order it writes them. Of two statements of one directive, the first is the module's,
    // as the module's tree reads its attributes.
    private static IEnumerable<Statement> StatementsOf(ModulePart part, ModuleType kind)
    {
        var tree = part.Parse.SyntaxTree!;
        if (!part.IsBlock)
        {
            foreach (var attribute in tree.Children.OfType<AttributeDirectiveNode>().Where(attribute => attribute.Binding is null))
            {
                if (AttributeDirectiveOf(attribute.Name) is { } directive)
                {
                    var value = string.Equals(attribute.Value.Trim(), "True", StringComparison.OrdinalIgnoreCase);
                    yield return new Statement(directive, value, attribute.SourceLocation);
                }
            }

            foreach (var option in tree.Children.OfType<ModuleOptionDirectiveNode>().Where(option => option.ModuleOption is ModuleOptions.OptionPrivateModule))
            {
                yield return new Statement(Directive.PrivateModule, true, option.SourceLocation);
            }

            yield break;
        }

        if (part.Visibility is { } visibility)
        {
            var at = HeaderLocationOf(part, part.Block?.VisibilityRange);
            yield return kind.IsClass()
                ? new Statement(Directive.Exposed, visibility is AccessModifier.Public, at)
                : new Statement(Directive.PrivateModule, visibility is AccessModifier.Private, at);
        }

        if (part.IsCreatable)
        {
            yield return new Statement(Directive.Creatable, true, HeaderLocationOf(part, part.Block?.CreatableRange));
        }

        foreach (var annotation in AnnotationsOf(part, PredeclaredId))
        {
            yield return new Statement(Directive.PredeclaredId, true, annotation.SourceLocation);
        }
    }

    // the annotations that state a directive (RD-VBAL §3.0.1.1), which take no argument. One with text left over after it states nothing.
    private static readonly AnnotationDeclaration Exposed = new() { Name = "Exposed", Targets = AnnotationTargets.Module };
    private static readonly AnnotationDeclaration PredeclaredId = new() { Name = "PredeclaredId", Targets = AnnotationTargets.Module };

    private static IEnumerable<AnnotationTriviaNode> AnnotationsOf(ModulePart part, AnnotationDeclaration declaration)
        => part.Parse.Trivia.OfType<AnnotationTriviaNode>().Where(annotation => declaration.Declares(annotation) && declaration.Bind(annotation).IsValid);

    private static Directive? AttributeDirectiveOf(string name) => name switch
    {
        _ when string.Equals(name, Tokens.VB_Exposed, StringComparison.OrdinalIgnoreCase) => Directive.Exposed,
        _ when string.Equals(name, Tokens.VB_Creatable, StringComparison.OrdinalIgnoreCase) => Directive.Creatable,
        _ when string.Equals(name, Tokens.VB_PredeclaredId, StringComparison.OrdinalIgnoreCase) => Directive.PredeclaredId,
        _ when string.Equals(name, Tokens.VB_Extensible, StringComparison.OrdinalIgnoreCase) => Directive.Extensible,
        _ => null,
    };

    // where the header writes a word (BlockModule.NameRange and the others), in the module's file; the start of the block when the parse does not say.
    private static SourceLocation HeaderLocationOf(ModulePart part, SourceRange? word)
        => new(part.Parse.SyntaxTree!.SourceLocation.Uri, word ?? part.Block?.Range ?? part.Parse.SyntaxTree!.SourceLocation.Range);
}
