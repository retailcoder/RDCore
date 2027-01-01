using RDCore.Forms.Libraries;
using RDCore.Forms.Model;
using RDCore.Forms.Porting;
using RDCore.Runtime.LanguageCore.Refactoring;
using RDCore.SDK.Model;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Declarations;
using RDCore.SDK.Model.AST.Expressions;
using RDCore.SDK.Model.AST.Statements;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Model.Symbols.VBProject;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Model.Types.Complex;
using RDCore.SDK.Model.Values.Intrinsic;
using RDCore.SDK.Workspace.Forms;
using System.Collections.Immutable;
using StandardLibrary = RDCore.SDK.Runtime.StdLib.StandardLibrary;

namespace RDCore.Symbols;

// what a class of the library means once the form is ported. With no other form of the library left in the project, the classes are RDForms' in every module:
// nothing else in it makes an object of them, but for another library whose object the code names.
internal sealed partial class FormPortCode
{
    // Scripting.Dictionary holds what the project gives it, as VBA's Collection does.
    private const string ScriptingLibrary = "Scripting";

    // the library of fonts and pictures, which has no control.
    private const string FontLibrary = "stdole";

    // what the readers of a project share. IsWhole: no form of the library is left but the one that is ported. Scale: the one of the lengths of an object that
    // may be a control of any ported form. Valued: the names declared as a class whose value is another in RDForms. Form: the reader of the ported form's module.
    // Held: the variables of no class that only hold what the forms have. ReachesOthers: whether the code can get an object of another library at all.
    private sealed record class PortedProject(bool IsWhole, Lazy<OtherObjects> Others, Lazy<FormScale> Scale, Lazy<HashSet<string>> Valued,
        Lazy<FormPortCode?> Form, Lazy<HashSet<SemanticId>> Held, Lazy<bool> ReachesOthers)
    {
        // what a module is read by for a form of its own, which is not ported.
        public static readonly PortedProject Mixed = new(false, new(() => new([], [])), new(() => FormScale.Other), new(() => []),
            new(() => null), new(() => []), new(() => true));
    }

    // the declarations that the code gives an object of another library: their symbols, and where each is written.
    private sealed record class OtherObjects(HashSet<SemanticId> Symbols, HashSet<(string Module, SourcePosition Start)> Declarations);

    // a form that could not be read may be one of the library too.
    private static bool IsWholeOnce(FormsPortMap map, Uri form, IReadOnlyList<RenameModule> modules)
    {
        var kind = map.Library == FormsPortMap.VB6.Library ? FormDesignerKind.VisualBasic6 : FormDesignerKind.MSForms;
        return modules.All(module => module.Module.AbsoluteUri == form.AbsoluteUri
            || (module.Designer is { } designer ? designer.Kind != kind : !module.Document.AbsolutePath.EndsWith(".frm", StringComparison.OrdinalIgnoreCase)));
    }

    // a form that is RDForms' already, and whose controls VB6 did not place in twips: which form an object is of, its class does not say.
    private static bool HasAFormInAnotherScale(FormsPortMap map, Uri form, IReadOnlyList<RenameModule> modules)
        => map.Library == FormsPortMap.VB6.Library && modules.Any(module => module.Module.AbsoluteUri != form.AbsoluteUri
            && module.Designer is { Kind: FormDesignerKind.RDForms, Properties: var properties }
            && !(Enum.TryParse<ScaleMode>(properties.GetValueOrDefault(ScaleModeMember), out var scale) && scale == ScaleMode.Twip));

    private static VBClassType? ClassTypeOf(Symbol? symbol) => (symbol as ITypedSymbol)?.ResolvedType switch
    {
        VBClassType type => type,
        VBArrayType { ItemType: VBClassType type } => type,
        _ => null,
    };

    // whether the class the project's code declares the symbol as is RDForms' once the form is ported, which its members, its lengths and its value follow:
    // where it is declared says so (BecomesRDForms). While another form of the library is left, only the form's own module has such a class.
    private bool IsWrittenAgain(Symbol? symbol)
        => IsDeclaredAsAClass(symbol) && (_project.IsWhole ? !_project.Others.Value.Symbols.Contains(symbol!.SemanticId)
            : _project.Form.Value is { } form && IsOfTheForm(symbol!) && form.DeclaresAsRDForms(symbol!));

    // the class each declaration of the module is written with, by where the declaration starts.
    private Dictionary<SourcePosition, AsTypeExpressionNode> Typed => field ??= _module.Syntax.WrittenDescendants().OfType<AsTypeExpressionNode>()
        .GroupBy(type => _parents[type].SourceLocation.Range.Start).ToDictionary(declared => declared.Key, declared => declared.First());

    private bool DeclaresAsRDForms(Symbol symbol)
        => symbol is WorkspaceSymbol { AllDefinitions: var sites } && sites.All(site => Typed.TryGetValue(site.Range.Start, out var type)
            && TypeOf(type.TypeName, type.QualifierName) is { } port && BecomesRDForms(type, port, type.QualifierName));

    // a declaration of the project's code, of a class of the library that a form or a control is of.
    private bool IsDeclaredAsAClass(Symbol? symbol)
        => ClassTypeOf(symbol) is { Symbol: var type } && PortedClassOf(type) is not null
            && TypeOf(type.Name, type.GetProperty(SymbolProperties.Library)) is { Kind: TypePortKind.Class } port && !IsADataObject(port)
            && !symbol!.GetProperty(SymbolProperties.DesignerControl) && !IsAFormsMember(symbol) && NameOccurrences.IsOfAModule(_context, symbol);

    private bool IsOfAClassWrittenAgain(ExpressionNode? expression)
        => expression is not null && IsWrittenAgain(SymbolOf(CalleeOf(expression)));

    // whether what a class is written for, a declaration or the object a TypeOf tests, holds another library's object.
    private bool IsShownToBeAnothers(SyntaxNode written) => written is AsTypeExpressionNode { AsAutoObject: true } || _parents[written] switch
    {
        NewExpressionNode => true,
        TypeOfIsExpressionNode { Operand: var tested } => IsAnothers(tested)
            || (HolderOf(tested) is { } holder && _project.Others.Value.Symbols.Contains(holder.SemanticId)),
        var declared => _project.Others.Value.Declarations.Contains((_module.Module.AbsoluteUri, declared.SourceLocation.Range.Start)),
    };

    // the declarations of the project that are given another library's object: by a Set, by the collection a For Each goes through, or as an argument; from an
    // object that is shown to be one, or from a variable that is given one, or what such a variable hands out.
    private static OtherObjects OthersOf(IReadOnlyList<FormPortCode> readers)
    {
        var others = new Dictionary<SemanticId, Symbol>();
        var passed = new List<(Symbol From, Symbol To)>();
        foreach (var reader in readers)
        {
            foreach (var (value, to) in reader.GivenObjects())
            {
                if (reader.IsAnothers(value))
                {
                    others.TryAdd(to.SemanticId, to);
                }
                else if (reader.HolderOf(value) is { } from)
                {
                    passed.Add((from, to));

                    // a procedure that takes the variable ByRef may give it an object back.
                    if (IsTakenByRef(to) && reader.IsAHolder(to) && reader.SymbolOf(CalleeOf(value))?.SemanticId == from.SemanticId)
                    {
                        passed.Add((to, from));
                    }
                }
            }
        }

        while (passed.RemoveAll(each => others.ContainsKey(each.From.SemanticId) && (others.TryAdd(each.To.SemanticId, each.To) || true)) > 0)
        {
        }

        return new([.. others.Keys], [.. others.Values.OfType<WorkspaceSymbol>()
            .SelectMany(symbol => symbol.AllDefinitions.Select(site => (NameOccurrences.ModuleOf(symbol.Uri).AbsoluteUri, site.Range.Start)))]);
    }

    private static bool IsTakenByRef(Symbol symbol) => symbol is VBParameterSymbol { ParameterKind: not ParameterKind.ExplicitByVal };

    // a declaration of the project's code that may hold a control: of a class of the library, or of none.
    private bool IsAHolder(Symbol symbol)
        => IsDeclaredAsAClass(symbol) || (symbol is ITypedSymbol && ClassTypeOf(symbol) is null && !symbol.GetProperty(SymbolProperties.DesignerControl)
            && !IsAFormsMember(symbol) && NameOccurrences.IsOfAModule(_context, symbol));

    // the declaration that holds the object, or the one it is reached through: o of o.Object, whose class the code does not say.
    private Symbol? HolderOf(ExpressionNode? value)
    {
        while (value is not null)
        {
            value = CalleeOf(value);
            if (SymbolOf(value) is { } symbol && !IsOfLibrary(symbol))
            {
                return IsAHolder(symbol) ? symbol : null;
            }

            value = value switch
            {
                MemberAccessExpressionNode access => ReceiverOf(access),
                DictionaryAccessExpressionNode access => ReceiverOf(access),
                _ => null,
            };
        }

        return null;
    }

    // whether the object that a TypeOf tests is known to be a form's. An object of another library is never of a class of VB's.
    private bool IsKnownToBeOfAForm(ExpressionNode tested)
        => _map.Library == FormsPortMap.VB6.Library
            || (_project.IsWhole ? IsOfAForm(tested, _project.Held.Value) || !_project.ReachesOthers.Value : PlacedOf(tested) != Placed.Unknown);

    // whether the object is a form of the project, a control of one, or what one of these hands out; held are the variables of no class that hold only those.
    private bool IsOfAForm(ExpressionNode? value, IReadOnlySet<SemanticId> held)
    {
        value = value is null ? null : CalleeOf(value);
        if (value is null or InstanceExpressionNode)
        {
            return IsAForm(_module.Module);
        }

        if (value is LiteralExpressionNode { StaticValue: VBNothingValue })
        {
            return true;
        }

        if (value is NewExpressionNode { TypeExpression: var made })
        {
            return TypeNameOf(made) is var (name, _) && _context.Resolver.ResolveType(name, ScopeKind.Local, ScopeOf(value)).Symbol is { } type && IsAForm(type.Uri);
        }

        var symbol = SymbolOf(value);
        if (symbol is null || IsOfLibrary(symbol) || IsOf(RDFormsLibraries.RDForms, symbol))
        {
            return value switch
            {
                MemberAccessExpressionNode access => (symbol is not null || Handing.Contains(access.Member.IdentifierName)) && IsOfAForm(ReceiverOf(access), held),
                DictionaryAccessExpressionNode access => IsOfAForm(ReceiverOf(access), held),
                SimpleNameExpressionNode name => (symbol is not null || Handing.Contains(name.IdentifierName)) && IsAForm(_module.Module),
                _ => false,
            };
        }

        return symbol switch
        {
            VBPredeclaredInstanceSymbol { ClassModule: var type } => IsAForm(type.Uri),
            VBClassModuleSymbol type => IsAForm(type.Uri),
            _ when symbol.GetProperty(SymbolProperties.DesignerControl) || IsAFormsMember(symbol) => IsAForm(NameOccurrences.ModuleOf(symbol.Uri)),
            _ when IsDeclaredAsAClass(symbol) => !_project.Others.Value.Symbols.Contains(symbol.SemanticId),
            _ when ClassTypeOf(symbol) is { Symbol: var type } => IsAForm(type.Uri),
            _ => held.Contains(symbol.SemanticId),
        };
    }

    // the members of a form or a control that give another one, whose class the code may not say.
    private static readonly HashSet<string> Handing
        = new(StringComparer.OrdinalIgnoreCase) { ControlsCollection, AddMethod, "Item", "ActiveControl", "Parent", "Container", "Pages", "SelectedItem" };

    private bool IsAForm(Uri module) => _context.Modules.Any(each => each.Module.AbsoluteUri == module.AbsoluteUri && each.Designer is not null);

    // the variables, parameters and functions of no class that are given an object, and never one that is not known to be a form's.
    private static HashSet<SemanticId> HeldBy(IReadOnlyList<FormPortCode> readers)
    {
        var late = readers.SelectMany(reader => reader.NamesCalledLate()).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var given = new List<(Symbol To, Func<HashSet<SemanticId>, bool> IsOfAForm)>();
        foreach (var reader in readers)
        {
            foreach (var (value, to) in reader.GivenObjects())
            {
                given.Add((to, held => reader.IsOfAForm(value, held)));
                if (IsTakenByRef(to) && reader.SymbolOf(CalleeOf(value)) is { } from)
                {
                    given.Add((from, held => reader.IsDeclaredAsAClass(to)
                        ? !reader._project.Others.Value.Symbols.Contains(to.SemanticId) : held.Contains(to.SemanticId)));
                }
            }
        }

        var sources = given.ToLookup(each => each.To.SemanticId, each => each.IsOfAForm);
        var known = given.Where(each => !MayBeGivenUnseen(each.To)).Select(each => each.To.SemanticId).ToHashSet();
        while (known.RemoveWhere(holder => sources[holder].Any(isOfAForm => !isOfAForm(known))) > 0)
        {
        }

        return known;

        // an event, an interface or a call of a member of an Object gives what no line shows.
        bool MayBeGivenUnseen(Symbol to)
        {
            var called = to is VBParameterSymbol ? NameOccurrences.SymbolOf(readers[0]._context, new SemanticId(to.ParentUri)) : to;
            return called is null || (called is not VBLocalVariableSymbol && late.Contains(called.Name)) || (to is VBParameterSymbol && called.Name.Contains('_'));
        }
    }

    // the members that the module names of an object whose class it does not say.
    private IEnumerable<string> NamesCalledLate()
        => _module.Syntax.WrittenDescendants().OfType<MemberAccessExpressionNode>().Where(access => SymbolOf(access) is null)
            .Select(access => access.Member.IdentifierName);

    // the module of a document, and code that names an object of another library, makes one, or names one that the project does not declare.
    private bool ReachesAnothers()
        => IsADocument(_module.Module) || _module.Syntax.WrittenDescendants().Any(node => node switch
        {
            AsTypeExpressionNode type => _context.Resolver.ResolveType(type.TypeName, ScopeKind.Local, ScopeOf(type)).Symbol is { } named && HasControls(named),
            IndexExpressionNode call => MakesAnObject(call),
            SimpleNameExpressionNode name when !IsMemberName(name) => SymbolOf(name) is { } symbol
                ? HasControls(symbol) || symbol is VBLocalVariableSymbol { DeclaredBy: LocalDeclarationKind.Implicit } && IsAnOwner(name)
                : IsAnOwner(name) && !LibraryNames.Contains(name.IdentifierName),
            _ => false,
        });

    private bool HasControls(Symbol symbol) => IsOfAnotherLibrary(symbol) && !IsOf(FontLibrary, symbol);

    private static readonly HashSet<string> LibraryNames
        = new(StringComparer.OrdinalIgnoreCase) { FormDesigner.MSFormsLibrary, FormsPortMap.VB6.Library, RDFormsLibraries.RDForms, StandardLibrary.LibraryName, FontLibrary, "Debug" };

    private bool IsAnOwner(SimpleNameExpressionNode name) => _parents[name] is MemberAccessExpressionNode access && ReferenceEquals(access.Owner, name);

    // CreateObject("Excel.Application"), and GetObject.
    private static bool MakesAnObject(IndexExpressionNode call)
        => (call.Callee switch
        {
            SimpleNameExpressionNode name => name.IdentifierName,
            MemberAccessExpressionNode access => access.Member.IdentifierName,
            _ => null,
        }) is { } called && (called.Equals("CreateObject", StringComparison.OrdinalIgnoreCase) || called.Equals("GetObject", StringComparison.OrdinalIgnoreCase))
            && !(call.Arguments is [var made, ..] && TextOf(made)?.StartsWith($"{ScriptingLibrary}.", StringComparison.OrdinalIgnoreCase) == true);

    // each object the module's code gives to a declaration, and the declaration.
    private IEnumerable<(ExpressionNode Value, Symbol To)> GivenObjects()
    {
        foreach (var node in _module.Syntax.WrittenDescendants())
        {
            IEnumerable<(ExpressionNode Value, Symbol To)> given = node switch
            {
                // As New makes the object, as a Set of New does.
                AsTypeExpressionNode { AsAutoObject: true } made => DeclaredBy(_parents[made]) is { } to ? [((ExpressionNode)made, to)] : [],
                AssignmentStatementNode { Kind: AssignmentKind.Set } set => DeclarationsOf(SymbolOf(CalleeOf(set.Target))).Select(to => (set.Value, to)),
                ForEachStatementNode each => DeclarationsOf(SymbolOf(each.ControlExpression)).Select(to => (each.CollectionExpression, to)),
                CallStatementNode call => ArgumentsGiven(call.Callee, call.Arguments),
                IndexExpressionNode call => ArgumentsGiven(call.Callee, call.Arguments),
                _ => [],
            };
            foreach (var each in given)
            {
                yield return each;
            }
        }
    }

    private Symbol? DeclaredBy(SyntaxNode declaration) => declaration is not VariableDeclarationNode variable ? null
        : NameOccurrences.ScopeOf(_context, _module, variable.SourceLocation.Range.Start).DeclaredAs(variable.Name)
            .Concat(_context.ScopeTree.TryGetScope(_module.Module, out var module) ? module.DeclaredAs(variable.Name) : []).FirstOrDefault();

    private IEnumerable<(ExpressionNode Value, Symbol To)> ArgumentsGiven(ExpressionNode callee, ImmutableArray<ExpressionNode> arguments)
    {
        var parameters = arguments.IsEmpty ? [] : ParametersOf(SymbolOf(callee)).ToList();
        for (var at = 0; at < arguments.Length; at++)
        {
            var parameter = arguments[at] is NamedArgumentNode named
                ? parameters.Find(declared => string.Equals(declared.Name, named.Name, StringComparison.OrdinalIgnoreCase))
                : parameters.ElementAtOrDefault(at);
            if (parameter is not null)
            {
                yield return (GivenBy(arguments[at]), parameter);
            }
        }
    }

    // what a Set of the symbol gives an object to. A property's accessors are declared as one class (MS-VBAL §5.3.1.7), so it is given to each: what the Get
    // returns, and the last parameter of the Set.
    private IEnumerable<Symbol> DeclarationsOf(Symbol? target)
        => target is not (VBPropertyGetMemberSymbol or VBPropertySetMemberSymbol or VBPropertyLetMemberSymbol) ? target is null ? [] : [target]
            : _context.ScopeTree.TryGetScope(NameOccurrences.ModuleOf(target.Uri), out var module)
            ? module.DeclaredAs(target.Name).Select(accessor => accessor is VBPropertyGetMemberSymbol ? accessor : ParametersOf(accessor).LastOrDefault())
                .OfType<Symbol>()
            : [target];

    // whether an object is another library's, a worksheet's, or one of the library's that the code makes itself: what the code writes is bound to a class or a
    // member of one, or is reached through it. What is bound to nothing, or to an Object, says nothing.
    private bool IsAnothers(ExpressionNode? value)
    {
        while (value is not null)
        {
            value = CalleeOf(value);
            // the font that New makes: RDForms gives a control's own, and makes none.
            if (value is NewExpressionNode or AsTypeExpressionNode)
            {
                var (name, library) = value is NewExpressionNode { TypeExpression: var made } ? TypeNameOf(made).GetValueOrDefault()
                    : (((AsTypeExpressionNode)value).TypeName, ((AsTypeExpressionNode)value).QualifierName);
                return name is not null && IsPortedType(name, library, value);
            }

            if (value is InstanceExpressionNode)
            {
                return IsADocument(_module.Module);
            }

            if (SymbolOf(value) is { } symbol && symbol is not VBLocalVariableSymbol { DeclaredBy: LocalDeclarationKind.Implicit })
            {
                return IsAnothers(symbol);
            }

            // a name that nothing declares is, in the module of a worksheet, one of its controls.
            if (value is SimpleNameExpressionNode)
            {
                return IsADocument(_module.Module);
            }

            value = value switch
            {
                MemberAccessExpressionNode access => ReceiverOf(access),
                DictionaryAccessExpressionNode access => ReceiverOf(access),
                _ => null,
            };
        }

        return false;
    }

    // the module of a host's document, such as a worksheet. A project that does not say of which kind it is has it in a .doccls still.
    private bool IsADocument(Uri module)
        => _context.Modules.Any(each => each.Module.AbsoluteUri == module.AbsoluteUri
            && Path.GetExtension(each.Document.AbsolutePath).Equals(".doccls", StringComparison.OrdinalIgnoreCase))
            || NameOccurrences.SymbolOf(_context, new SemanticId(module)) is VBClassModuleSymbol { IsDocument: true };

    // a control of a form of the project, or an array of them, is none: the port refuses a form with a control of a library that RDForms has nothing for.
    private bool IsAnothers(Symbol symbol)
        => !symbol.GetProperty(SymbolProperties.DesignerControl)
            && (IsAnothersClass(symbol is VBPredeclaredInstanceSymbol { ClassModule: var module } ? module : symbol) || (symbol.GetProperty(SymbolProperties.Library) is null && ClassTypeOf(symbol) is { Symbol: var type } && IsAnothersClass(type)));

    private bool IsAnothersClass(Symbol symbol) => IsOfAnotherLibrary(symbol)
        || (symbol is VBClassModuleSymbol or VBStandardModuleSymbol && IsADocument(symbol.Uri));

    // a library that has objects of its own: neither the map's or RDForms, nor one whose objects hold what the project gives them.
    private bool IsOfAnotherLibrary(Symbol symbol)
        => SymbolProperties.IsOfALibraryProject(symbol) && !IsOfLibrary(symbol) && !IsOf(RDFormsLibraries.RDForms, symbol)
            && !IsOf(StandardLibrary.LibraryName, symbol) && !IsOf(ScriptingLibrary, symbol) && PortedClassOf(symbol) is null;
}
