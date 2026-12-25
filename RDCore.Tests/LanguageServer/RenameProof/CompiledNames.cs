using RDCore.SDK.Model;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Declarations;
using RDCore.SDK.Model.AST.Expressions;
using RDCore.SDK.Model.AST.Statements;
using RDCore.SDK.Model.Errors.Abstract;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Model.Symbols.VBProject;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Model.Types.Abstract;
using RDCore.SDK.Model.Types.Complex;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Semantics;
using RDCore.SDK.Semantics.Flags;
using RDCore.Symbols;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>An error of the compiler: which one, and where.</summary>
internal readonly record struct CompiledError(int Id, int File, int Offset);

/// <summary>A declaration of the program: its symbol, its address, and the name that is written for it, when one is.</summary>
internal sealed record class DeclaredName(Symbol Symbol, NameMeaning Meaning, WrittenName? Written);

/// <summary>
/// What every written name of a compiled program means, by the facts of the static semantics that compiled it. A name they say nothing of has no meaning.
/// </summary>
/// <remarks>
/// The names come from the text (<see cref="WrittenText"/>), and their meanings from the models the session holds, its symbols and its resolver. Nothing here
/// asks the code that finds what a rename edits.
/// </remarks>
internal sealed class CompiledNames
{
    /// <summary>The meaning of a member that is found when the code runs.</summary>
    public const string Late = "(late-bound)";

    private readonly CompiledProgram _compiled;
    private readonly ISessionSymbols _symbols;
    private readonly IReadOnlyDictionary<string, int> _files;
    private readonly Dictionary<string, NameMeaning> _places = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(int File, int Offset), Symbol> _declaredAt = [];
    private readonly Dictionary<SyntaxNodeId, SyntaxNode> _nodes = [];
    private readonly Dictionary<SyntaxNodeId, NamedArgumentNode> _namedByValue = [];
    private readonly List<DeclaredName> _declared = [];
    private readonly List<(int File, int Start, int End, string Procedure)> _procedures = [];
    private readonly List<(int File, int Start, int End, ExpressionNode Object)> _withs = [];

    public CompiledNames(CompiledProgram compiled)
    {
        _compiled = compiled;
        _symbols = compiled.Provider.Session.Symbols;
        _files = ProofCompiler.FilesByUri(compiled.Program);
        Texts = [.. compiled.Program.Files.Select(file => new WrittenText(file.Id, file.Source))];

        MarkDeadBranches();
        Declare();
        foreach (var module in compiled.Modules.Where(module => module.Documents.Any(IsLoaded)))
        {
            ReadNodes(module);
        }

        foreach (var model in compiled.Provider.Image.Semantics.All)
        {
            ReadModel(model);
        }

        ReadJumps();
    }

    public IReadOnlyList<WrittenText> Texts { get; }

    public IReadOnlyList<DeclaredName> Declared => _declared;

    /// <summary>Whether the code of a file was loaded: only its names have the meanings the code gives them.</summary>
    public bool IsLoaded(int file) => _compiled.Loaded.Contains(file);

    public List<CompiledError> Errors { get; } = [];

    /// <summary>Where the jumps of each procedure go, by its address.</summary>
    public Dictionary<string, string> Jumps { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>How many facts are of a place where the text has no name.</summary>
    public int Unplaced { get; private set; }

    /// <summary>
    /// The address of a symbol, without what tells it from a namesake: that is there only while there is a namesake, and the place tells them apart.
    /// </summary>
    public static string KeyOf(Uri symbol)
        => symbol.IsAbsoluteUri
            ? $"{symbol.GetLeftPart(UriPartial.Query)}#{SymbolUri.QualifiedNameOf(symbol)}".ToLowerInvariant()
            : symbol.OriginalString.ToLowerInvariant();

    private NameMeaning MeaningOf(Uri symbol)
        => _places.TryGetValue(symbol.AbsoluteUri, out var place) ? place : new NameMeaning(KeyOf(symbol), -1, -1);

    private WrittenName? NameAt(SourceLocation location) => NameAt(location.Uri, location.Range.Start);

    private WrittenName? NameAt(Uri document, SourcePosition position)
        => ProofCompiler.FileOf(_files, document) is >= 0 and var file ? Texts[file].At(position) : null;

    private bool IsLoaded(Uri document) => _compiled.Loaded.Contains(ProofCompiler.FileOf(_files, document));

    private void Mean(WrittenName? name, Uri symbol)
    {
        if (name is null)
        {
            Unplaced++;
            return;
        }

        name.Meanings.Add(MeaningOf(symbol));
    }

    private void MarkDeadBranches()
    {
        foreach (var dead in _compiled.Dead)
        {
            if (ProofCompiler.FileOf(_files, dead.Uri) is >= 0 and var file)
            {
                foreach (var name in Texts[file].Within(dead.Range))
                {
                    name.IsDead = true;
                }
            }
        }
    }

    // the session's own symbols, each with where its declaration is written.
    private void Declare()
    {
        var scopes = _symbols.Scopes;
        foreach (var module in _compiled.Modules)
        {
            if (_symbols.TryGetModule(module.Uri, out var symbol))
            {
                Add(symbol, module.Documents);
            }

            var declared = scopes.TryGetScope(module.Uri, out var scope) ? scope.Declarations : _symbols.DeclaredIn(module.Uri);
            foreach (var member in declared.ToList())
            {
                AddWithMembers(scopes, member, module.Documents);
            }
        }
    }

    private void AddWithMembers(ScopeTree scopes, Symbol member, IEnumerable<Uri> documents)
    {
        // what a member declares is in the document of the member, when it says none itself.
        var near = DocumentsOf(member).Concat(documents).Distinct().ToList();
        Add(member, near);
        IEnumerable<Symbol> members = member switch
        {
            VBUserDefinedTypeMemberSymbol type => type.Members,
            VBEnumMemberSymbol { ResolvedType: VBEnumType type } => type.Members,
            VBEventMemberSymbol raised => raised.Parameters,
            VBProcedureMemberSymbol procedure => procedure.Parameters,
            VBReturningMemberSymbol function => function.Parameters,
            _ => [],
        };
        foreach (var inner in members)
        {
            Add(inner, near);
        }

        if (scopes.TryGetScope(member.Uri, out var scope) && scope.Kind == LexicalScopeKind.Procedure)
        {
            foreach (var local in scope.Declarations)
            {
                Add(local, near);
            }
        }
    }

    private static IEnumerable<WorkspaceSymbol> SitesOf(WorkspaceSymbol declared)
        => declared.Alternatives.IsDefaultOrEmpty ? [declared] : declared.Alternatives.Prepend(declared);

    private static IEnumerable<Uri> DocumentsOf(Symbol symbol)
        => symbol is WorkspaceSymbol declared ? SitesOf(declared).Select(site => site.DocumentUri).OfType<Uri>() : [];

    // where a definition writes its name: a parameter's, a Type's and an Enum's say no more than the range of the whole declaration, and its name is the first
    // like it there.
    private WrittenName? DeclaredAt(IEnumerable<Uri> documents, SymbolDefinition definition, string named)
    {
        bool IsNamed(WrittenName? name) => name is not null && name.Name.Equals(named, StringComparison.OrdinalIgnoreCase);
        foreach (var document in documents)
        {
            if (ProofCompiler.FileOf(_files, document) is >= 0 and var file
                && (Texts[file].At(definition.SelectionRange.Start) is { } at && IsNamed(at) ? at : Texts[file].Within(definition.Range).FirstOrDefault(IsNamed)) is { } name)
            {
                return name;
            }
        }

        return null;
    }

    private void Add(Symbol symbol, IEnumerable<Uri> near)
    {
        if (_places.ContainsKey(symbol.Uri.AbsoluteUri) || symbol is VBParameterSymbol { IsImplicitMe: true })
        {
            return;
        }

        var key = KeyOf(symbol.Uri);
        WrittenName? first = null;
        var written = new List<WrittenName>();
        if (symbol is WorkspaceSymbol declared)
        {
            foreach (var site in SitesOf(declared))
            {
                foreach (var definition in site.AllDefinitions)
                {
                    if (DeclaredAt(site.DocumentUri is { } document ? [document] : near, definition, symbol.Name) is { } name)
                    {
                        written.Add(name);
                        if (first is null || (first.IsDead && !name.IsDead))
                        {
                            first = name;
                        }
                    }
                }
            }
        }

        var meaning = first is null ? new NameMeaning(key, -1, -1) : new NameMeaning(key, first.File, first.Start);
        _places[symbol.Uri.AbsoluteUri] = meaning;
        _declared.Add(new DeclaredName(symbol, meaning, first));
        foreach (var name in written)
        {
            name.Meanings.Add(meaning);
            name.IsDeclaration = true;
            _declaredAt[(name.File, name.Start)] = symbol;
        }
    }

    private static VBType? DeclaredTypeOf(Symbol symbol) => (symbol as BoundTypedSymbol)?.ResolvedType;

    private static Symbol? SymbolOf(VBType? type) => type switch
    {
        VBArrayType array => SymbolOf(array.ItemType),
        VBClassType declared => declared.Symbol,
        VBEnumType declared => declared.Symbol,
        VBUserDefinedType declared => declared.Symbol,
        _ => null,
    };

    // what the nodes of a module say where the models have no fact by place: the types that declarations name, the event a RaiseEvent raises, the labels.
    private void ReadNodes(ParsedModule module)
    {
        if (module.Parse.SyntaxTree is not { } tree)
        {
            return;
        }

        foreach (var error in module.Parse.SyntaxErrors)
        {
            AddError(error, module);
        }

        var ofDeclarations = new HashSet<SyntaxNode>(ReferenceEqualityComparer.Instance);
        foreach (var node in tree.Descendants())
        {
            _nodes[node.Identity] = node;
            var nameRange = node switch
            {
                MemberDeclarationNode member => member.NameRange,
                VariableDeclarationNode variable => variable.NameRange,
                ConstantDeclarationNode constant => constant.NameRange,
                ParameterDeclarationNode parameter => parameter.NameRange,
                _ => null,
            };
            if (nameRange is { } range)
            {
                var symbol = NameAt(node.SourceLocation.Uri, range.Start) is { } name ? _declaredAt.GetValueOrDefault((name.File, name.Start)) : null;
                foreach (var type in node.Children.OfType<AsTypeExpressionNode>())
                {
                    ofDeclarations.Add(type);
                    ReadType(module, type, symbol);
                }
            }

            switch (node)
            {
                case MemberDeclarationNode member when Span(member) is { } span:
                    var procedure = nameRange is { } at && NameAt(member.SourceLocation.Uri, at.Start) is { } declaring
                        ? $"{declaring.File}:{declaring.Start}"
                        : $"{span.File}:{span.Start}";
                    _procedures.Add((span.File, span.Start, span.End, procedure));
                    break;

                case WithStatementNode block when Span(block) is { } span:
                    _withs.Add((span.File, span.Start, span.End, block.WithExpression));
                    break;

                case AsTypeExpressionNode type when !ofDeclarations.Contains(type):
                    ReadType(module, type, null);
                    break;

                case TypeOfIsExpressionNode typeOf:
                    ReadTypeExpression(module, typeOf.TypeExpression, null);
                    break;

                case NamedArgumentNode { Value: { } value } named:
                    _namedByValue[value.Identity] = named;
                    break;

                // the check of the statement asks the same (StatementStaticSemanticsEvaluator).
                case KeywordStatementNode { Token: Tokens.RaiseEvent, Inputs: [SimpleNameExpressionNode raised, ..] }:
                    if (_symbols.Scopes.TryGetScope(module.Uri, out var scope)
                        && RDCore.Runtime.LanguageCore.Static.StatementStaticSemanticsEvaluator.RaisedEventOf(scope, raised) is { } declared)
                    {
                        Mean(NameAt(raised.SourceLocation), declared.Uri);
                    }

                    break;
            }
        }

        ReadImplements(module);
        ReadAttributes(module);
    }

    private (int File, int Start, int End)? Span(SyntaxNode node)
        => ProofCompiler.FileOf(_files, node.SourceLocation.Uri) is >= 0 and var file
            ? (file, Texts[file].OffsetOf(node.SourceLocation.Range.Start), Texts[file].OffsetOf(node.SourceLocation.Range.End))
            : null;

    // the type of an As clause is the one its declaration has.
    private void ReadType(ParsedModule module, AsTypeExpressionNode node, Symbol? declared)
    {
        if (Span(node) is not { } span)
        {
            return;
        }

        var named = node.TypeName.Split('.')[^1].Trim('[', ']');
        var name = Texts[span.File].Within(span.Start, span.End).LastOrDefault(each => each.Name.Equals(named, StringComparison.OrdinalIgnoreCase));
        if (name is null || name.IsDead)
        {
            return;
        }

        var written = node.QualifierName is { Length: > 0 } qualifier ? $"{qualifier}.{node.TypeName}" : node.TypeName;
        var type = (declared is null ? null : SymbolOf(DeclaredTypeOf(declared)))
            ?? VBProjectSymbol.ResolveWrittenType(_symbols.Resolver, written, module.Uri).Symbol;
        if (type is not null)
        {
            Mean(name, type.Uri);
        }

        if (written.LastIndexOf('.') is > 0 and var dot)
        {
            foreach (var qualifying in written[..dot].Split('.').Select(part => part.Trim('[', ']')))
            {
                ReadQualifier(module.Uri, Texts[span.File].Within(span.Start, name.Start)
                    .LastOrDefault(each => each.Name.Equals(qualifying, StringComparison.OrdinalIgnoreCase)));
            }
        }
    }

    private void ReadQualifier(Uri module, WrittenName? name)
    {
        if (name is not null && _symbols.Resolver.ResolveQualifier(name.Name, ScopeKind.Global, module).Symbol is { } qualifier)
        {
            Mean(name, qualifier.Uri);
        }
    }

    // a type that an expression names: the one it was found to be, or the resolver's answer to what TypeOf ... Is asks it.
    private void ReadTypeExpression(ParsedModule? module, ExpressionNode node, Symbol? known)
    {
        var (qualifier, type) = node switch
        {
            SimpleNameExpressionNode simple => ((SimpleNameExpressionNode?)null, (SimpleNameExpressionNode?)simple),
            MemberAccessExpressionNode { Owner: SimpleNameExpressionNode owner } access => (owner, access.Member),
            _ => ((SimpleNameExpressionNode?)null, (SimpleNameExpressionNode?)null),
        };
        if (type is null)
        {
            return;
        }

        if (known is null && module is not null)
        {
            var written = qualifier is null ? type.IdentifierName : $"{qualifier.IdentifierName}.{type.IdentifierName}";
            known = VBProjectSymbol.ResolveWrittenType(_symbols.Resolver, written, module.Uri).Symbol;
        }

        if (known is not null)
        {
            Mean(NameAt(type.SourceLocation), known.Uri);
        }

        if (qualifier is not null && module is not null)
        {
            ReadQualifier(module.Uri, NameAt(qualifier.SourceLocation));
        }
    }

    // each interface is written last in its directive.
    private void ReadImplements(ParsedModule module)
    {
        if (!_symbols.TryGetModule(module.Uri, out var symbol) || symbol is not VBClassModuleSymbol implementing)
        {
            return;
        }

        foreach (var (written, location) in implementing.ImplementedInterfaceNames.Zip(implementing.ImplementedInterfaceLocations))
        {
            if (ProofCompiler.FileOf(_files, location.Uri) is >= 0 and var file
                && Texts[file].Within(location.Range).ToList() is [.., var last]
                && VBProjectSymbol.ResolveWrittenType(_symbols.Resolver, written, module.Uri).Symbol is { } implemented)
            {
                Mean(last, implemented.Uri);
            }
        }
    }

    // Attribute Name.VB_Description is of the member its module declares by that name.
    private void ReadAttributes(ParsedModule module)
    {
        if (!_symbols.Scopes.TryGetScope(module.Uri, out var scope))
        {
            return;
        }

        foreach (var document in module.Documents)
        {
            var file = ProofCompiler.FileOf(_files, document);
            if (file < 0)
            {
                continue;
            }

            foreach (var name in Texts[file].Names)
            {
                if (name.Region == TextRegion.Attribute && name.PreviousWord.Equals("Attribute", StringComparison.OrdinalIgnoreCase)
                    && name.After.StartsWith('.') && scope.DeclaredAs(name.Name).FirstOrDefault() is { } member)
                {
                    Mean(name, member.Uri);
                }
            }
        }
    }

    private void ReadModel(ModuleSemanticModel model)
    {
        var module = _compiled.Modules.FirstOrDefault(each => each.Uri.AbsoluteUri == model.Module.AbsoluteUri);
        foreach (var error in model.CompileErrors)
        {
            AddError(error, module);
        }

        foreach (var fact in model.Expressions.Values)
        {
            Read(fact, model.Module);
        }

        foreach (var procedure in model.Procedures)
        {
            foreach (var fact in procedure.Expressions.Values)
            {
                Read(fact, procedure.Procedure.Uri);
            }

            foreach (var argument in procedure.Arguments)
            {
                if (_namedByValue.TryGetValue(argument.Argument, out var named))
                {
                    Mean(NameAt(named.SourceLocation), argument.Parameter);
                }
            }
        }

        // a handler or an implementation is bound by its name to its source and to the event or the member.
        foreach (var declaration in model.Declarations)
        {
            if (declaration.Binding is { } binding && _places.TryGetValue(declaration.Symbol.Uri.AbsoluteUri, out var place) && place.File >= 0
                && Texts[place.File].At(place.Offset) is { } name)
            {
                name.Meanings.Add(new NameMeaning(
                    $"{binding.Role} of {KeyOf(binding.Source.Uri)} for {(binding.Bound is { } bound ? KeyOf(bound.Uri) : "nothing")}", -1, -1));
            }
        }
    }

    private void AddError(VBErrorInfo error, ParsedModule? module)
    {
        var file = ProofCompiler.FileOf(_files, error.Location.Uri);
        if (file < 0)
        {
            file = ProofCompiler.FileOf(_files, module?.Document);
        }

        Errors.Add(new CompiledError(error.ErrorId, file, file < 0 ? -1 : Texts[file].OffsetOf(error.Location.Range.Start)));
    }

    private void Read(ExpressionFact fact, Uri scope)
    {
        if (!_nodes.TryGetValue(fact.Node, out var node))
        {
            Unplaced++;
            return;
        }

        switch (node)
        {
            case SimpleNameExpressionNode name:
                Read(fact, NameAt(name.SourceLocation), null, scope);
                break;

            case MemberAccessExpressionNode access:
                Read(fact, NameAt(access.Member.SourceLocation), access.Owner ?? ObjectOfWith(access), scope);
                break;

            case DictionaryAccessExpressionNode access:
                // what follows a ! is an argument of the default member, and no name of anything declared, unless the run finds one.
                if (NameAt(access.Member.SourceLocation) is { } key)
                {
                    var owner = access.Owner ?? ObjectOfWith(access);
                    (key.LateReceiver, key.LateObject, key.LateScope) = ($"!{TextOf(owner)}", owner, scope);
                    key.Meanings.Add(new NameMeaning(Late, -1, -1));
                }

                break;

            case NewExpressionNode created when fact.DeclaredType is VBClassType type:
                ReadTypeExpression(null, created.TypeExpression, type.Symbol);
                if (created.TypeExpression is MemberAccessExpressionNode { Owner: SimpleNameExpressionNode qualifier })
                {
                    ReadQualifier(SymbolUri.Module(SymbolUri.ProjectRootOf(scope), SymbolUri.ModuleNameOf(scope)), NameAt(qualifier.SourceLocation));
                }

                break;
        }
    }

    private void Read(ExpressionFact fact, WrittenName? name, ExpressionNode? receiver, Uri scope)
    {
        if (fact.Binding is { } binding)
        {
            Mean(name, binding.Uri);
        }
        else if (name is not null && fact.Flags.HasFlag(ValueExpressionSemanticFlags.LateBound))
        {
            (name.LateReceiver, name.LateObject, name.LateScope) = (TextOf(receiver), receiver, scope);
            name.Meanings.Add(new NameMeaning(Late, -1, -1));
        }
    }

    // the object of the innermost With that an access with nothing before its '.' is in the body of: a With's own object is not in its body.
    private ExpressionNode? ObjectOfWith(ExpressionNode access)
        => Span(access) is { } span
            ? _withs.Where(block => block.File == span.File && block.Start <= span.Start && span.End <= block.End
                    && !(Span(block.Object) is { } target && target.Start <= span.Start && span.End <= target.End))
                .OrderByDescending(block => block.Start).FirstOrDefault().Object
            : null;

    private string TextOf(ExpressionNode? node)
    {
        if (node is null || Span(node) is not { } span || span.Start < 0 || span.End < span.Start)
        {
            return "?";
        }

        var text = Texts[span.File].Source[span.Start..span.End];
        return text.Length > 60 ? text[..60] : text;
    }

    // MS-VBAL §5.4.2: a label is its procedure's. The names after GoTo, GoSub and Resume are matched with it here, and where the jumps go is what the
    // procedure's instructions say.
    private void ReadJumps()
    {
        var labels = new Dictionary<(string Procedure, string Name), NameMeaning>();
        foreach (var label in _nodes.Values.OfType<LineLabelNode>())
        {
            if (label is LineNumberNode || Span(label) is not { } span
                || Texts[span.File].At(label.NameRange is { } range ? Texts[span.File].OffsetOf(range.Start) : span.Start) is not { } name
                || ProcedureAt(span.File, span.Start) is not { } procedure)
            {
                continue;
            }

            var meaning = new NameMeaning($"label {name.Name}".ToLowerInvariant(), name.File, name.Start);
            labels[(procedure, name.Name.ToLowerInvariant())] = meaning;
            name.Meanings.Add(meaning);
            name.IsDeclaration = true;
            Labels.Add(name);
        }

        foreach (var name in Texts.SelectMany(text => text.Names).Where(name => name.IsJump && name.Meanings.Count == 0))
        {
            if (ProcedureAt(name.File, name.Start) is { } procedure && labels.TryGetValue((procedure, name.Name.ToLowerInvariant()), out var label))
            {
                name.Meanings.Add(label);
            }
        }

        foreach (var (procedure, body) in _compiled.Provider.Image)
        {
            Jumps[procedure.Uri.AbsoluteUri.ToLowerInvariant()]
                = string.Join(" ", body.Items.Select(item => $"{item.Target},{string.Join("/", item.Targets.IsDefault ? [] : item.Targets.AsEnumerable())}"));
        }
    }

    /// <summary>The line labels, where they are written.</summary>
    public List<WrittenName> Labels { get; } = [];

    /// <summary>
    /// Whether the procedure a name is in declares the name itself, at none of these places: with a parameter, or a local, of an excluded branch too.
    /// </summary>
    public bool IsDeclaredInItsProcedure(WrittenName name, IReadOnlyList<(int File, int Offset)> butAt)
        => ProcedureAt(name.File, name.Start) is { } procedure
            && Texts[name.File].Names.Any(other => other.Name.Equals(name.Name, StringComparison.OrdinalIgnoreCase)
                && (other.IsDeclaration || (other.IsDead && other.PreviousWord.ToUpperInvariant() is "DIM" or "STATIC" or "CONST" or "REDIM"))
                && !butAt.Contains((other.File, other.Start)) && ProcedureAt(other.File, other.Start) == procedure);

    /// <summary>The procedure, or another member, a place is in; null for one of no member.</summary>
    public string? ProcedureAt(int file, int offset)
        => _procedures.Where(each => each.File == file && each.Start <= offset && offset <= each.End)
            .Select(each => each.Procedure).FirstOrDefault();
}
