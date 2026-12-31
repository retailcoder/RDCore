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

    // what the readers of a project share. IsWhole: no form of the library is left but the one that is ported. Scale: the one of the lengths of an object that
    // may be a control of any ported form. Valued: the names declared as a class whose value is another in RDForms.
    private sealed record class PortedProject(bool IsWhole, Lazy<OtherObjects> Others, Lazy<FormScale> Scale, Lazy<HashSet<string>> Valued)
    {
        // what a module is read by for a form of its own.
        public static readonly PortedProject Mixed = new(false, new(() => new([], [])), new(() => FormScale.Other), new(() => []));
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

    // the class the project's code declares the symbol as is RDForms' in the project once the form is ported.
    private bool IsWrittenAgain(Symbol? symbol)
        => _project.IsWhole && IsDeclaredAsAClass(symbol) && !_project.Others.Value.Symbols.Contains(symbol!.SemanticId);

    // a declaration of the project's code, of a class of the library that a form or a control is of.
    private bool IsDeclaredAsAClass(Symbol? symbol)
        => ClassTypeOf(symbol) is { Symbol: var type } && PortedClassOf(type) is not null
            && TypeOf(type.Name, type.GetProperty(SymbolProperties.Library)) is { Kind: TypePortKind.Class } port && !IsADataObject(port)
            && !symbol!.GetProperty(SymbolProperties.DesignerControl) && !IsAFormsMember(symbol) && NameOccurrences.IsOfAModule(_context, symbol);

    private bool IsOfAClassWrittenAgain(ExpressionNode? expression)
        => _project.IsWhole && expression is not null && IsWrittenAgain(SymbolOf(CalleeOf(expression)));

    // whether what a class is written for, a declaration or the object a TypeOf tests, holds another library's object.
    private bool IsShownToBeAnothers(SyntaxNode written) => written is AsTypeExpressionNode { AsAutoObject: true } || _parents[written] switch
    {
        NewExpressionNode => true,
        TypeOfIsExpressionNode { Operand: var tested } => IsAnothers(tested)
            || (SymbolOf(CalleeOf(tested)) is { } symbol && _project.Others.Value.Symbols.Contains(symbol.SemanticId)),
        var declared => _project.Others.Value.Declarations.Contains((_module.Module.AbsoluteUri, declared.SourceLocation.Range.Start)),
    };

    // the declarations of the project that are given another library's object: by a Set, by the collection a For Each goes through, or as an argument; from an
    // object that is shown to be one, or from a variable of a class of the library that is given one.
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
                else if (reader.SymbolOf(CalleeOf(value)) is { } from && reader.IsDeclaredAsAClass(from))
                {
                    passed.Add((from, to));

                    // a procedure that takes the variable ByRef may give it an object back.
                    if (to is VBParameterSymbol { ParameterKind: not ParameterKind.ExplicitByVal } && reader.IsDeclaredAsAClass(to))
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
