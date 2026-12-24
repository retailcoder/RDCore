using RDCore.External.Automation;
using RDCore.External.Forms;
using RDCore.Runtime.Execution.External.Automation;
using RDCore.Runtime.LanguageCore.Errors;
using RDCore.Runtime.Semantics.Conversion;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Model.Values;
using RDCore.SDK.Model.Values.Abstract;
using RDCore.SDK.Model.Values.Intrinsic;
using RDCore.SDK.Model.Values.Runtime;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Runtime.Shared;
using RDCore.SDK.Semantics;
using static RDCore.Runtime.Execution.External.Application.GlobalObjects;

namespace RDCore.Runtime.Execution.External.Application;

/// <summary>
/// Runs <c>Clipboard</c>, the object of Visual Basic 6.0's <c>VB.Global</c> and the one of RDForms (an <c>RDForms.DataObject</c>), and its members for text:
/// <c>SetText</c>, <c>GetText</c>, <c>GetFormat</c> and <c>Clear</c>.
/// </summary>
/// <remarks>
/// <para>
/// The form host reads and writes the clipboard: error 429 when it has no RDForms, and 521 when another program holds the clipboard. A program that runs
/// unattended has a clipboard in memory, never the system's.
/// </para>
/// <para>
/// A format is one of Visual Basic 6.0's numbers. Another kind of data than text, and every other member, raises error 438.
/// </para>
/// </remarks>
/// <param name="session">The session whose program asks.</param>
public sealed class ClipboardCallProvider(IRuntimeSession session) : IExternalCallProvider, IExternalObjectOwner
{
    /// <summary>
    /// The form host that reads and writes the clipboard: <see cref="UnavailableFormHost.Instance"/> unless it is set.
    /// </summary>
    public IFormHost Forms { get; init; } = UnavailableFormHost.Instance;

    private const string VisualBasicKey = "VB.Global.Clipboard/get";
    private const string RDFormsKey = "RDForms.Globals.Clipboard/method";
    private const string VisualBasicPrefix = "VB.Clipboard.";
    private const string RDFormsPrefix = "RDForms.DataObject.";

    // VBRUN's ClipBoardConstants: text, and the kinds of data that are not implemented.
    private const short Text = 1;
    private const short Link = -16640;
    private const short RichText = -16639;
    private static readonly short[] OtherKinds = [2, 3, 8, 9, 14, 15, RichText, Link];

    /// <inheritdoc/>
    public bool CanDispatch(ExternalCallRequest request)
        => !request.IsCreation
            && request.Member.GetProperty(SymbolProperties.ExternalTarget) is { } key
            && (key is VisualBasicKey or RDFormsKey
                || (key.StartsWith(VisualBasicPrefix, StringComparison.Ordinal) || key.StartsWith(RDFormsPrefix, StringComparison.Ordinal)) && IsClipboard(request));

    /// <inheritdoc/>
    public RuntimeSemanticsEvaluationResult Dispatch(ExternalCallRequest request, IRuntimeSymbolResolver resolver)
        => request.Member.GetProperty(SymbolProperties.ExternalTarget)! switch
        {
            VisualBasicKey => Instance(session, resolver, this, SessionClipboard.Of(session, rdForms: false), "VB", "Clipboard"),
            RDFormsKey => Instance(session, resolver, this, SessionClipboard.Of(session, rdForms: true), "RDForms", "DataObject"),
            var key => Member(request, resolver, key),
        };

    /// <inheritdoc/>
    public void Release(object handle) => GlobalObjects.Release(handle);

    private RuntimeSemanticsEvaluationResult Member(ExternalCallRequest request, IRuntimeSymbolResolver resolver, string key)
    {
        if (!LibrarySymbolReader.TryParseExternalTarget(key, out var target))
        {
            return RuntimeSemanticsEvaluationResult.InternalError();
        }

        var arguments = Arguments(request, resolver);
        var ofRDForms = key.StartsWith(RDFormsPrefix, StringComparison.Ordinal);
        return target.Member.ToUpperInvariant() switch
        {
            "CLEAR" => Written(request, null),
            "GETFORMAT" => GetFormat(request, arguments, ofRDForms),
            "GETTEXT" => TextFormat(request, arguments, 1, ofRDForms) ?? GetText(request),
            "SETTEXT" => TextFormat(request, arguments, 2, ofRDForms) ?? SetText(request, arguments),
            _ => NotImplemented(request, target.Member),
        };
    }

    // a number that is no kind of data is one the clipboard does not hold; a kind that is not implemented is not said to be missing.
    private RuntimeSemanticsEvaluationResult GetFormat(ExternalCallRequest request, VBTypedValue?[] arguments, bool ofRDForms)
    {
        if (ReadFormat(request, arguments, 1, ofRDForms, VBRuntimeErrorId.InvalidUseOfNull, out var format) is { } refused)
        {
            return refused;
        }

        return format == Text ? Asked(request, unattended => new VBBooleanValue(Forms.ClipboardHasText(unattended)))
            : OtherKinds.Contains(format) ? NotImplemented(request, $"the format {format}")
            : Success(new VBBooleanValue(false));
    }

    private RuntimeSemanticsEvaluationResult GetText(ExternalCallRequest request)
        => Asked(request, unattended => new VBStringValue(Forms.GetClipboardText(unattended) ?? string.Empty));

    // the text ends at its first Chr$(0), as in Visual Basic 6.0: what follows it is not on the clipboard.
    private RuntimeSemanticsEvaluationResult SetText(ExternalCallRequest request, VBTypedValue?[] arguments)
    {
        var text = arguments is [_, VBStringValue { Value: { } given }, ..] ? given : string.Empty;
        return Written(request, text.IndexOf('\0') is var end and >= 0 ? text[..end] : text);
    }

    private RuntimeSemanticsEvaluationResult Written(ExternalCallRequest request, string? text) => Asked(request, unattended =>
    {
        Forms.SetClipboardText(text, unattended);
        return VBVoidValue.Void;
    });

    // what refuses the optional format of GetText and SetText; null when the call is for text, which it is with no format.
    private RuntimeSemanticsEvaluationResult? TextFormat(ExternalCallRequest request, VBTypedValue?[] arguments, int index, bool ofRDForms)
        => arguments.Length <= index || Held(arguments[index]) is null or VBMissingValue ? null
            : ReadFormat(request, arguments, index, ofRDForms, VBRuntimeErrorId.TypeMismatch, out var format) is { } refused ? refused
            : format == Text ? null
            : format is RichText or Link ? NotImplemented(request, $"the format {format}")
            : Error(VBRuntimeErrorId.InvalidClipboardFormat, request, $"{format} is not a format of text");

    // a format as the Integer it is, and what refuses it. Null is an error of its own for each member (measured in VB6).
    private RuntimeSemanticsEvaluationResult? ReadFormat(
        ExternalCallRequest request, VBTypedValue?[] arguments, int index, bool ofRDForms, VBRuntimeErrorId ofNull, out short format)
    {
        format = 0;
        var given = index < arguments.Length ? Held(arguments[index]) : null;

        // the name of a kind of data of the program's own, in RDForms; Visual Basic 6.0 converts a String to a number.
        if (ofRDForms && given is VBStringValue { Value: var name })
        {
            return NotImplemented(request, $"the format \"{name}\"");
        }

        if (given is VBNullValue)
        {
            return Error(ofNull, request, "a format is no Null");
        }

        var converted = given is null ? ValueConversionResult.NotApplicable : ValueConversions.ToNumeric(given, VBIntegerType.TypeInfo, session.Environment.Regional);
        if (converted is not { IsSuccess: true, Value: VBIntegerValue { Value: var number } })
        {
            return Error(converted.Error ?? VBRuntimeErrorId.TypeMismatch, request, "a format is an Integer");
        }

        format = number;
        return null;
    }

    // the host is asked with the turn given up, as for a call of a form: it can be handling an event of this session.
    private RuntimeSemanticsEvaluationResult Asked(ExternalCallRequest request, Func<bool, VBTypedValue> ask)
    {
        var unattended = session.RunsUnattended;
        try
        {
            using (session.Turn.Yield())
            {
                return Success(ask(unattended));
            }
        }
        catch (AutomationException failure) when (failure.HResult == IFormHost.ClipboardBusy)
        {
            return Error(VBRuntimeErrorId.CantOpenClipboard, request, failure.Message);
        }
        catch (AutomationException failure)
        {
            return RuntimeSemanticsEvaluationResult.Error(AutomationErrors.ToError(failure, request.CallSite, request.Describe(), creating: true));
        }
    }

    private static RuntimeSemanticsEvaluationResult NotImplemented(ExternalCallRequest request, string what)
        => Error(VBRuntimeErrorId.ObjectDoesntSupportThisPropertyOrMethod, request, $"{what} is not implemented for the clipboard");

    // the arguments as the types their parameters declare, the object itself first.
    private static VBTypedValue?[] Arguments(ExternalCallRequest request, IRuntimeSymbolResolver resolver)
    {
        var parameters = MemberParameters.Of(request.Member);
        return [.. request.Arguments.Select((argument, index) => index < parameters.Length ? Read(argument, parameters[index].ResolvedType, resolver) : null)];
    }

    private static VBTypedValue? Held(VBTypedValue? value) => value is VBVariantValue { TypedValue: var held } ? Held(held) : value;

    private bool IsClipboard(ExternalCallRequest request)
        => request.Arguments is [VBRuntimeValue<VBRuntimeObjectId> { StoredValue: var receiver }, ..]
            && session.ExternalObjects.TryGet(receiver, out var owner, out var handle) && owner is ClipboardCallProvider && handle is SessionClipboard;
}
