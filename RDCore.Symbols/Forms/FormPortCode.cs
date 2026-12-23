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
using RDCore.SDK.Model.Types.Complex;
using RDCore.SDK.Model.Values.Intrinsic;
using RDCore.SDK.Semantics;
using RDCore.SDK.Workspace.Forms;
using System.Collections.Immutable;
using System.Text.RegularExpressions;
using ControlOrientation = RDCore.Forms.Model.ControlOrientation;

namespace RDCore.Symbols;

// where the code of a project has to change for a form to work once it is ported: the place, the name as it is written there, and the edits that change it;
// none when the port does not rewrite it, and an empty list when what is written stands.
internal sealed record class FormCodeUse(Uri Document, SourceRange Range, string Written, IReadOnlyList<FormCodeEdit>? Edits)
{
    // a control's position or size, which is in its container's scale.
    public bool IsInAScale { get; init; }
}

// text written before and after a range of a document, or in place of it.
internal readonly record struct FormCodeEdit(Uri Document, SourceRange Range, string Before, string After, string? Instead = null);

// the code FormsPortMap has an entry for, in the form's module and in the others: a type, a member or a ProgID of the form's library, and a procedure that
// handles an event whose handlers port to another name, other parameters or another unit. A name is taken for what it is bound to; one that is bound to
// nothing, as a late-bound member is, may be the form's and counts, where the form or a control of it has a member of that name. In another module, what is
// shown to be another form's does not.
internal sealed partial class FormPortCode
{
    // VBA.Interaction.CallByName, whose second argument names the member (MS-VBAL §6.1.2.8.1.1).
    private const string CallByName = "CallByName";
    private const string ControlsCollection = "Controls";
    private const string AddMethod = "Add";

    // VBA.Information.TypeName, which gives a scroll bar's class one name in RDForms and two in VB6.
    private const string TypeNameFunction = "TypeName";

    // what a control with a value is worth where the code names the control alone: VB describes it as a hidden _Default.
    private const string ValueMember = "Value";

    private readonly FormsPortMap _map;
    private readonly ILookup<SemanticId, (VBClassModuleSymbol Class, Symbol Member)> _described;
    private readonly RenameContext _context;
    private readonly RenameModule _module;
    private readonly bool _isForm;
    private readonly Uri _form;
    private readonly FormDescriptor? _designer;
    private readonly IReadOnlySet<string> _members;

    // those of _members that the form, or a control its designer declares, has a row for; every one where the controls are not known.
    private readonly IReadOnlySet<string> _membersOfTheForm;
    private readonly IReadOnlySet<string> _valued;

    // the names the map gives members of the form's own class in RDForms. An event's name is none of the form's scope, and hides nothing.
    private readonly IReadOnlySet<string> _newNamesOfTheForm;
    private readonly IReadOnlyDictionary<SyntaxNode, SyntaxNode> _parents;
    private readonly Lazy<Func<ExpressionNode, ExpressionFact?>> _facts;
    private readonly string[] _lines;

    // the line ending of the form's file, which a procedure the port writes there ends its lines with.
    private readonly string _newLine;

    // whether a map row's NeverRaisedWhen holds for the control of a name (a ListBox of MSForms whose MultiSelect is not 0 raises no Click): its handler
    // of that event never ran, and is renamed <name>_Legacy, called by nothing.
    private readonly Func<string, EventSuppression, bool> _suppresses;

    // the module read for a form of its own, which is not the one that is ported; none for a module of another kind.
    private readonly FormPortCode? _own;

    // whether the code adds controls to the form, whose classes its designer does not say.
    private bool _isGivenControls;

    // whether a string of the module may be compared with the TypeName of a control of the form.
    private bool _readsTypeNames;

    private FormPortCode(FormsPortMap map, ILookup<SemanticId, (VBClassModuleSymbol Class, Symbol Member)> described, RenameContext context,
        RenameModule module, Uri form, FormDescriptor? designer, string text, Func<string, EventSuppression, bool> suppresses)
    {
        (_map, _described, _context, _module, _form, _designer, _suppresses) = (map, described, context, module, form, designer, suppresses);
        _isForm = module.Module.AbsoluteUri == form.AbsoluteUri;
        _lines = _isForm && text.Length > 0 ? [.. text.Split('\n').Select(line => line.TrimEnd('\r'))] : [];
        _newLine = text.Contains('\n') && !text.Contains("\r\n", StringComparison.Ordinal) ? "\n" : "\r\n";
        _members = map.Members.Select(member => member.LegacyName).ToHashSet(StringComparer.OrdinalIgnoreCase);
        _membersOfTheForm = designer is null or { IsMissingState: true } ? _members : MembersOf(designer);
        _valued = (designer?.AllControls() ?? []).Where(HasPortedValue).Select(control => control.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        _newNamesOfTheForm = map.Members.Where(member => member.IsRenamed && IsFormClass(member.LegacyClass)).Select(member => member.RDFormsName)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        _parents = module.Syntax.WrittenParents();
        // a module that writes none of the names is not analyzed.
        _facts = new(() => NameOccurrences.ExpressionFactsOf(context, module));
        _own = !_isForm && module.Designer is { } its
            ? new FormPortCode(map, described, context, module, module.Module, its, string.Empty, (_, _) => false)
            : null;
    }

    // the uses in the order of the modules, and of the text of each. text is the form's file; inTwips, whether every scale its designer gives is twips. What
    // sets another scale makes the factor of a control's lengths unknown: they are not rewritten then, and neither is it. designer is null when the form's
    // controls could not be read: their names are not known. suppresses tells whether a map row's NeverRaisedWhen holds for the form's control of a name; none
    // does where it is not given.
    public static IReadOnlyList<FormCodeUse> UsesOf(FormsPortMap map, Uri form, FormDescriptor? designer, string text, bool inTwips,
        IReadOnlyList<ParsedModule> modules, WorkspaceComposition composition, Func<string, EventSuppression, bool>? suppresses = null)
    {
        var context = new RenameContext(composition.Resolver, composition.ScopeTree,
            [.. modules.Select(module => new RenameModule(module.Uri, module.Parse.SyntaxTree!, string.Empty, module.Parse.Designer))]);

        // a member of a library's class is declared by no scope: it is found by what a name is bound to. Several classes have it: the class and its default
        // interface (CheckBox, _CheckBox), and those of one name in two libraries (VB.CheckBox, MSForms.CheckBox), which the object's own class tells apart.
        var described = (composition.Symbols ?? []).OfType<VBClassModuleSymbol>().Where(type => type.GetProperty(SymbolProperties.Library) is not null)
            .SelectMany(type => type.Members.Select(member => (Class: type, Member: (Symbol)member))).ToLookup(each => each.Member.SemanticId);
        var readers = context.Modules.Select(module => new FormPortCode(map, described, context, module, form, designer, text, suppresses ?? ((_, _) => false)))
            .ToArray();
        if (readers.Any(reader => reader.AddsControls()))
        {
            foreach (var reader in readers)
            {
                reader._isGivenControls = true;
            }
        }

        // what a procedure of another module gives may be the TypeName; a form's module that asks for none compares its own controls'.
        var asking = readers.Where(reader => reader.AsksForTypeNames()).ToHashSet();
        foreach (var reader in readers)
        {
            reader._readsTypeNames = asking.Contains(reader) || (asking.Count > 0 && reader._own is null);
        }

        var moves = readers.FirstOrDefault(reader => reader._isForm)?.MovesOfHandlers() ?? HandlerMoves.None;
        var uses = readers.SelectMany(reader => reader.Uses(moves)).ToList();
        if (uses.Any(use => use.IsInAScale))
        {
            var scales = readers.SelectMany(reader => reader.ScaleChanges()).ToList();
            if (!inTwips || scales.Count > 0)
            {
                uses = [.. uses.Select(use => use.IsInAScale ? use with { Edits = null } : use), .. scales];
            }
        }

        var order = context.Modules.Select(module => module.Document.AbsoluteUri).ToList();
        return [.. uses.DistinctBy(use => (use.Document.AbsoluteUri, use.Range, use.Written))
            .OrderBy(use => order.IndexOf(use.Document.AbsoluteUri)).ThenBy(use => use.Range.Start)];
    }

    // the names of the map's rows for the form's own class and the classes of its controls.
    private IReadOnlySet<string> MembersOf(FormDescriptor designer)
    {
        var classes = designer.AllControls().Where(control => control.Class.Library == _map.Library).Select(control => control.Class.Name)
            .OfType<string>().Append(FormClass).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        return _members.Where(member => classes.Any(type => _map.MemberOf(type, member) is not null)).ToHashSet(StringComparer.OrdinalIgnoreCase);
    }

    // a call of the form's Controls.Add, in its module or in another, or its Controls used as a value, whose Add may be called through what holds it.
    private bool AddsControls()
        => _module.Syntax.WrittenDescendants().OfType<ExpressionNode>()
            .Any(node => IsControls(node) && !(node is SimpleNameExpressionNode name && IsMemberName(name))
                && _parents[node] switch
                {
                    MemberAccessExpressionNode access => string.Equals(access.Member.IdentifierName, AddMethod, StringComparison.OrdinalIgnoreCase),
                    IndexExpressionNode index => !ReferenceEquals(index.Callee, node),
                    ForEachStatementNode or DictionaryAccessExpressionNode => false,
                    _ => true,
                }
                && (_isForm || !IsOfAnotherForm(OwnerOf(node))));

    // a call of TypeName with what may be a control of the form.
    private bool AsksForTypeNames()
        => _module.Syntax.WrittenDescendants().OfType<IndexExpressionNode>()
            .Any(call => string.Equals(CalledName(call.Callee), TypeNameFunction, StringComparison.OrdinalIgnoreCase)
                && call.Arguments is [var argument] && (argument is NamedArgumentNode named ? named.Value : argument) is var asked
                && asked is not InstanceExpressionNode && MayBeOfTheForm(asked));

    // whether the form may have a scroll bar of an orientation: one its designer declares, and any where its controls are not all known.
    private bool MayHaveABar(ControlOrientation orientation)
        => _isGivenControls || _designer is null or { IsMissingState: true }
            || _designer.AllControls().Any(control => control.Class.Library == _map.Library && control.Class.Name is { } name
                && _map.TypeOf(name)?.Orientation == orientation);

    // the class is one of VB's two scroll bars, and the form may have the other, which TypeOf ... Is RDForms.ScrollBar would take too.
    private bool IsOneOfTwoBars(string type)
        => _map.TypeOf(type)?.Orientation is { } orientation
            && MayHaveABar(orientation == ControlOrientation.Horizontal ? ControlOrientation.Vertical : ControlOrientation.Horizontal);

    // the text is, or lists, the class name of a scroll bar the form may have, which TypeName gives no more.
    private bool NamesABar(string text)
        => _readsTypeNames && _map.Types.Any(type => type.Orientation is { } orientation
            && Regex.IsMatch(text, $@"\b{type.LegacyName}\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant) && MayHaveABar(orientation));

    // a name that is bound to nothing, or written in a string, may be the member of the map only where the form or a control of it has one of that name.
    private bool MayNameAMember(string name) => _members.Contains(name) && (_isGivenControls || _membersOfTheForm.Contains(name));

    // a control whose own value, when the code names the control for it (Check1 = 1), ports to others.
    private bool HasPortedValue(FormControlDescriptor control)
        => control.Class is { Library: { } library, Name: { } name } && library == _map.Library && _map.MemberOf(name, ValueMember)?.Value is not null;

    private IEnumerable<FormCodeUse> Uses(HandlerMoves moves)
    {
        foreach (var node in _module.Syntax.WrittenDescendants())
        {
            switch (node)
            {
                case MemberDeclarationNode procedure when _isForm && moves.Procedures.TryGetValue(procedure, out var moved):
                    foreach (var use in moved)
                    {
                        yield return use;
                    }

                    break;

                case MemberDeclarationNode procedure when _isForm && procedure.MemberKind.IsProcedure() && IsPortedHandler(procedure.Name):
                    yield return Use(procedure.NameRange ?? procedure.SourceLocation.Range, node, procedure.Name);
                    break;

                // the declaration of a handler's parameter that the port writes again, as the handler's own use does.
                case AsTypeExpressionNode type when _parents[type] is ParameterDeclarationNode declared && moves.Parameters.Contains(declared):
                    break;

                case AsTypeExpressionNode type when IsPortedType(type.TypeName, type.QualifierName, node) && !IsOfItsOwnForm(type):
                    yield return Use(node, Qualified(type.TypeName, type.QualifierName), TypeEdits(node, type.TypeName));
                    break;

                case NewExpressionNode { TypeExpression: var created } when TypeNameOf(created) is var (name, library) && IsPortedType(name, library, node):
                    yield return Use(created, Qualified(name, library), TypeEdits(created, name));
                    break;

                case TypeOfIsExpressionNode { TypeExpression: var tested, Operand: var operand } when TypeNameOf(tested) is var (name, library)
                    && IsPortedType(name, library, node) && _own?.PlacedOf(operand) is null or Placed.Unknown:
                    yield return Use(tested, Qualified(name, library), IsOneOfTwoBars(name) ? null : TypeEdits(tested, name));
                    break;

                case SimpleNameExpressionNode name when !IsMemberName(name):
                    if ((RenamedUse(name, name, receiver: null, moves) ?? MemberUse(name, name, receiver: null) ?? TakenNameUse(name)) is { } own)
                    {
                        yield return own;
                    }

                    break;

                case MemberAccessExpressionNode access:
                    if ((RenamedUse(access, access.Member, ReceiverOf(access), moves) ?? MemberUse(access, access.Member, ReceiverOf(access))) is { } used)
                    {
                        yield return used;
                    }

                    break;

                case DictionaryAccessExpressionNode access when IsPortedValue(access, access.Member.IdentifierName):
                    yield return Use(access.Member, access.Member.IdentifierName);
                    break;

                // a VB6 ProgID names the RDForms class of its name to the form host: only Controls.Add's is written again, where it makes a control of the form.
                case LiteralExpressionNode { StaticValue: VBStringValue { Value: var text } } literal when _map.ProgIdOf(text) is { } progId:
                    if (_map.Library != FormsPortMap.VB6.Library)
                    {
                        yield return Use(node, $"\"{text}\"");
                    }
                    else if (IsAddedToTheForm(literal))
                    {
                        // the RDForms class of a scroll bar does not say which way the bar goes.
                        yield return Use(node, $"\"{text}\"", _map.TypeOf(text)?.Orientation is not null
                            ? null
                            : [new(node.SourceLocation.Uri, node.SourceLocation.Range, "", "", $"\"{progId}\"")]);
                    }

                    break;

                case LiteralExpressionNode { StaticValue: VBStringValue { Value: var compared } } when NamesABar(compared):
                    yield return Use(node, $"\"{compared}\"");
                    break;

                case LiteralExpressionNode { StaticValue: VBStringValue { Value: var window } }
                    when string.Equals(window, _map.FormWindowClass, StringComparison.OrdinalIgnoreCase):
                    yield return Use(node, $"\"{window}\"");
                    break;

                // a handler the port renames, named by a string (CallByName Me, "Check1_Click"): what the string names is not known.
                case LiteralExpressionNode { StaticValue: VBStringValue { Value: var named } } when moves.OldNames.ContainsKey(named):
                    yield return Use(node, $"\"{named}\"");
                    break;

                case IndexExpressionNode call when IsComputed(call, call.Callee, call.Arguments) is { } written:
                    yield return Use(node, written);
                    break;

                case CallStatementNode call when IsComputed(call, call.Callee, call.Arguments) is { } written:
                    yield return Use(node, written);
                    break;

                case UnbuiltExpressionTriviaNode unbuilt:
                    foreach (var name in unbuilt.Names.Where(name => _members.Contains(name.Name) || moves.OldNames.ContainsKey(name.Name)))
                    {
                        yield return Use(name.Range, node, name.Name);
                    }

                    break;
            }
        }
    }

    private static FormCodeUse Use(SyntaxNode node, string written, IReadOnlyList<FormCodeEdit>? edits = null)
        => new(node.SourceLocation.Uri, node.SourceLocation.Range, written, edits);

    private static FormCodeUse Use(SourceRange range, SyntaxNode node, string written) => new(node.SourceLocation.Uri, range, written, null);

    private static string Qualified(string name, string? library) => library is null ? name : $"{library}.{name}";

    // the procedure handles an event of the form, or of one of its controls, by its name (MS-VBAL §5.3.1.8); of any object, when the controls are not known:
    // no designer, or a UserForm without its .frx, whose designer has no controls.
    private bool IsPortedHandler(string procedure)
        => _designer is null or { IsMissingState: true }
            ? procedure.LastIndexOf('_') is > 0 and var at && _map.Events.Any(raised
                => ChangesItsHandler(raised) && procedure.AsSpan(at + 1).Equals(raised.LegacyName, StringComparison.OrdinalIgnoreCase))
            : SourcesOf(procedure).Any(source => _map.HandlerObjectOf(source.Name) is not null
                || (_map.EventOf(source.Class, procedure[(source.Name.Length + 1)..]) is { } handled && ChangesItsHandler(handled)));

    // RDForms raises a mouse event's X and Y in twips, and a form's in its scale, as a VB6 form's code expects them.
    private bool ChangesItsHandler(EventPort handled)
        => _map.LegacyUnit != LegacyUnit.Twips || handled.IsRenamed || handled.Parameters.Any(parameter => parameter.IsAdded);

    private static (string Name, string? Library)? TypeNameOf(ExpressionNode type) => type switch
    {
        SimpleNameExpressionNode name => (name.IdentifierName, null),
        MemberAccessExpressionNode { Owner: SimpleNameExpressionNode library } access => (access.Member.IdentifierName, library.IdentifierName),
        _ => null,
    };

    private bool IsPortedType(string name, string? library, SyntaxNode node)
        => _map.TypeOf(name) is not null
            && (library is not null
                ? string.Equals(library, _map.Library, StringComparison.OrdinalIgnoreCase)
                : _context.Resolver.ResolveType(name, ScopeKind.Local, ScopeOf(node)).Symbol is not { } type || IsOfLibrary(type));

    private Uri ScopeOf(SyntaxNode node) => NameOccurrences.ScopeOf(_context, _module, node.SourceLocation.Range.Start).Uri;

    private bool IsPortedMember(ExpressionNode node, string name, ExpressionNode? receiver)
    {
        if (!_members.Contains(name))
        {
            return false;
        }

        if (BindingOf(node) is not { } binding)
        {
            // a name alone is none of a control's: a member of the form, or a variable that is not declared.
            return (node is SimpleNameExpressionNode ? _map.MemberOf(FormClass, name) is not null : MayNameAMember(name)) && MayBeOfTheForm(receiver);
        }

        if (_described.Contains(binding))
        {
            return _described[binding].Any(each => IsOfLibrary(each.Class) && _map.MemberOf(each.Class.Name, name) is not null) && MayBeOfTheForm(receiver);
        }

        // a member that a form's class has of the library's, such as its Left, is the form's own.
        return NameOccurrences.SymbolOf(_context, binding) is { } own && IsAFormsMember(own) && IsOfTheForm(own) && _map.MemberOf(FormClass, name) is not null;
    }

    private bool MayBeOfTheForm(ExpressionNode? receiver) => !IsOfAnotherClass(receiver) && (_isForm || !IsOfAnotherForm(receiver));

    private string FormClass => _map.Library == FormDesigner.MSFormsLibrary ? "UserForm" : "Form";

    private bool IsFormClass(string legacyClass) => string.Equals(legacyClass, FormClass, StringComparison.OrdinalIgnoreCase);

    private static bool IsAFormsMember(Symbol symbol)
        => symbol.GetProperty(SymbolProperties.ExternalTarget) is not null && !symbol.GetProperty(SymbolProperties.DesignerControl)
            && symbol.GetProperty(SymbolProperties.Library) is null;

    // an object that is declared as a class of another library, or of the project, and not as a form's, is not a control of the form.
    private bool IsOfAnotherClass(ExpressionNode? receiver)
        => receiver is not null && SymbolOf(CalleeOf(receiver)) is { } symbol
            && (symbol.GetProperty(SymbolProperties.DesignerControl)
                ? !IsOfTheForm(symbol)
                : symbol is ITypedSymbol { ResolvedType: VBClassType { Symbol: var type } } && !IsOfLibrary(type) && type.Uri.AbsoluteUri != _form.AbsoluteUri);

    private static ExpressionNode CalleeOf(ExpressionNode expression) => expression is IndexExpressionNode index ? CalleeOf(index.Callee) : expression;

    // in a module that is not the form's: its own members, its own controls, and another form or its controls, named as such.
    private bool IsOfAnotherForm(ExpressionNode? receiver)
    {
        if (receiver is null or InstanceExpressionNode || _own?.PlacedOf(receiver) is Placed.Form or Placed.Control)
        {
            return true;
        }

        return SymbolOf(CalleeOf(receiver)) switch
        {
            VBClassModuleSymbol type => type.Uri.AbsoluteUri != _form.AbsoluteUri,
            VBPredeclaredInstanceSymbol { ClassModule: var type } => type.Uri.AbsoluteUri != _form.AbsoluteUri,
            ITypedSymbol { ResolvedType: VBClassType { Symbol: var type } } when type.GetProperty(SymbolProperties.Library) is null
                => type.Uri.AbsoluteUri != _form.AbsoluteUri,
            { } control when control.GetProperty(SymbolProperties.DesignerControl) => !IsOfTheForm(control),
            _ => false,
        };
    }

    // the control is used for its value: named where its object is not what is asked for.
    private bool IsPortedValue(ExpressionNode node, string name)
    {
        if (!_valued.Contains(name)
            || (SymbolOf(node) is { } symbol && !(symbol.GetProperty(SymbolProperties.DesignerControl) && IsOfTheForm(symbol))))
        {
            return false;
        }

        SyntaxNode used = node;
        while (_parents[used] is IndexExpressionNode element && ReferenceEquals(element.Callee, used))
        {
            used = element;
        }

        return IsUsedForItsValue(used);
    }

    private bool IsUsedForItsValue(SyntaxNode used) => _parents[used] switch
    {
        MemberAccessExpressionNode access => !ReferenceEquals(access.Owner, used),
        WithStatementNode with => !ReferenceEquals(with.WithExpression, used),
        AssignmentStatementNode assignment => assignment.Kind != AssignmentKind.Set,
        _ => true,
    };

    // a member or a class named by a value the code computes, or by a string: CallByName's member, the class Controls.Add makes, and the value of
    // a control found by its name (Controls("Check1") = 1).
    private string? IsComputed(SyntaxNode call, ExpressionNode callee, ImmutableArray<ExpressionNode> arguments)
    {
        var name = CalledName(callee);
        if (string.Equals(name, CallByName, StringComparison.OrdinalIgnoreCase) && arguments.Length > 1)
        {
            return TextOf(arguments[1]) is { } member && !MayNameAMember(member) ? null : CallByName;
        }

        if (string.Equals(name, AddMethod, StringComparison.OrdinalIgnoreCase) && arguments.Length > 0
            && callee is MemberAccessExpressionNode { } added && ReceiverOf(added) is { } collection && IsControls(collection))
        {
            return TextOf(arguments[0]) is null && _map.Library != FormsPortMap.VB6.Library ? $"{ControlsCollection}.{AddMethod}" : null;
        }

        return IsControls(callee) && arguments is [var key] && TextOf(key) is { } control && _valued.Contains(control) && IsUsedForItsValue(call)
            ? control
            : null;
    }

    private static string? CalledName(ExpressionNode callee) => callee switch
    {
        SimpleNameExpressionNode simple => simple.IdentifierName,
        MemberAccessExpressionNode access => access.Member.IdentifierName,
        _ => null,
    };

    private static bool IsControls(ExpressionNode expression) => expression switch
    {
        SimpleNameExpressionNode name => string.Equals(name.IdentifierName, ControlsCollection, StringComparison.OrdinalIgnoreCase),
        MemberAccessExpressionNode access => string.Equals(access.Member.IdentifierName, ControlsCollection, StringComparison.OrdinalIgnoreCase),
        _ => false,
    };

    private static string? TextOf(ExpressionNode argument)
        => (argument is NamedArgumentNode named ? named.Value : argument) is LiteralExpressionNode { StaticValue: VBStringValue text } ? text.Value : null;

    // the object a member is of: what is before its dot, or the object of the With block it is in; none for the module's own.
    private ExpressionNode? ReceiverOf(MemberAccessExpressionNode access)
    {
        if (access.Owner is { } owner)
        {
            return owner;
        }

        SyntaxNode within = access;
        while (_parents.TryGetValue(within, out var outer))
        {
            if (outer is WithStatementNode with && !ReferenceEquals(with.WithExpression, within))
            {
                return with.WithExpression;
            }

            within = outer;
        }

        return null;
    }

    private bool IsMemberName(SimpleNameExpressionNode name) => _parents[name] switch
    {
        MemberAccessExpressionNode access => ReferenceEquals(access.Member, name),
        DictionaryAccessExpressionNode access => ReferenceEquals(access.Member, name),
        _ => false,
    };

    private bool IsOfLibrary(Symbol symbol)
        => string.Equals(symbol.GetProperty(SymbolProperties.Library), _map.Library, StringComparison.OrdinalIgnoreCase);

    private bool IsOfTheForm(Symbol symbol) => NameOccurrences.ModuleOf(symbol.Uri).AbsoluteUri == _form.AbsoluteUri;

    private SemanticId? BindingOf(ExpressionNode node) => _facts.Value(node)?.Binding;

    private Symbol? SymbolOf(ExpressionNode node)
        => BindingOf(node) is not { } binding ? null
            : _described[binding].Select(each => each.Member).OrderByDescending(IsOfLibrary).FirstOrDefault() ?? NameOccurrences.SymbolOf(_context, binding);
}
