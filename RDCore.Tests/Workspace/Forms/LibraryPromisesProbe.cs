using RDCore.External;
using RDCore.Forms.Libraries;
using RDCore.Forms.Model;
using RDCore.Forms.Porting;
using RDCore.Forms.Xaml;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Workspace;
using RDCore.SDK.Workspace.Forms;
using RDCore.Tests.Cli;
using System.Runtime.Versioning;
using System.Text;
using System.Text.RegularExpressions;

namespace RDCore.Tests.Workspace.Forms;

/// <summary>
/// A measurement, not a test of the suite: what an object of each class of <c>RDForms</c>, <c>VB</c>, <c>MSComctlLib</c> and <c>MSForms</c> answers for each
/// member its class declares, early bound, and which names it answers that its class does not declare, late bound. It writes its rows to the folder
/// RDCORE_PROMISES names, and does nothing where the variable is not set.
/// </summary>
[TestClass]
[TestCategory(TestCategories.Slow)]
[TestCategory("Probe")]
[DoNotParallelize]
public sealed partial class LibraryPromisesProbe
{
    // a form of the workspace, its libraries and its world.
    private sealed record Fixture(string Form, string Source, FormDescriptor Designer, string[] References, Func<(ExternalWorld World, IDisposable? Held)> World,
        SupportedLanguage? Language);

    // an object of a class: what makes it once (Init), what runs before each member (Setup), and the expression that gives it. Direct: the members are named
    // on the expression itself, not on a variable of the class. Late: the variable is an Object, where the class holds no object of the engine.
    private sealed record Target(string Library, string Class, string Expression, string[]? Init = null, string[]? Setup = null, bool Direct = false,
        string? Label = null, bool Late = false)
    {
        public string Name => Label ?? Class;
    }

    private sealed record Probe(string Member, string Kind, string? Type, string[] Lines);

    // a dialog, the system's print queue or event log, the clipboard of the person at the machine, or a drag that waits for a mouse: read, not called.
    private static readonly HashSet<string> NotCalled = new(StringComparer.OrdinalIgnoreCase)
    {
        "Show", "ShowOpen", "ShowSave", "ShowPrinter", "ShowColor", "ShowFont", "ShowHelp", "ShowWhatsThis", "WhatsThisMode", "PrintForm", "PopupMenu", "EndDoc",
        "NewPage", "KillDoc", "LogEvent", "StartLogging", "DoVerb", "StartDrag", "AboutBox",
        "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke",
    };

    private static readonly HashSet<string> NotCalledOfMSForms = new(StringComparer.OrdinalIgnoreCase)
    {
        "Copy", "Cut", "Paste", "GetFromClipboard", "PutInClipboard",
    };

    private static string? Folder => Environment.GetEnvironmentVariable("RDCORE_PROMISES");

    private static LibraryDescription Library(string name) => RDFormsLibraries.Instance.TryGet(name, out var library) ? library : throw new InvalidOperationException(name);

    private static readonly string[] Names = [RDFormsLibraries.RDForms, RDFormsLibraries.VB, RDFormsLibraries.MSComctlLib, RDFormsLibraries.MSForms];

    private static readonly Lazy<HashSet<string>> ClassNames = new(() =>
        Names.SelectMany(name => Library(name).Classes).Select(declared => declared.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));

    private static readonly Lazy<string[]> EveryName = new(() =>
        [.. Names.SelectMany(name => Library(name).Classes).SelectMany(declared => declared.Members).Select(member => member.Name)
            .Concat(ComponentClasses.All.SelectMany(modelled => modelled.Properties.Select(property => property.Name).Concat(modelled.Methods.Select(method => method.Name))))
            .Where(name => !NotCalled.Contains(name) && !NotCalledOfMSForms.Contains(name) && WordPattern().IsMatch(name))
            .Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.OrdinalIgnoreCase)]);

    private static bool IsText(string? type) => type is "Integer" or "Long" or "Byte" or "Single" or "Double" or "Currency" or "LongLong" or "LongPtr" or "String" or "Boolean" or "Date";

    private static string Unqualified(string type) => type[(type.LastIndexOf('.') + 1)..];

    private static bool IsObject(string? type) => type is not null && !IsText(type) && type is not "Variant"
        && (type == "Object" || ClassNames.Value.Contains(Unqualified(type)) || type.StartsWith("stdole.", StringComparison.OrdinalIgnoreCase));

    private static string LiteralOf(string? type) => type switch
    {
        "String" => "\"a\"",
        "Boolean" => "True",
        _ when IsObject(type) => "Nothing",
        _ => "0",
    };

    private static string ArgumentsOf(IEnumerable<ParameterDescription> parameters)
        => string.Join(", ", parameters.TakeWhile(parameter => !parameter.IsOptional && !parameter.IsParamArray).Select(parameter => LiteralOf(parameter.Type)));

    private static IEnumerable<Probe> ProbesOf(ClassDescription declared, bool msforms)
    {
        foreach (var member in declared.Members)
        {
            if (NotCalled.Contains(member.Name) || msforms && NotCalledOfMSForms.Contains(member.Name))
            {
                yield return new Probe(member.Name, member.Kind.ToString(), member.Type, []);
                continue;
            }

            var name = member.Name.StartsWith('_') || Graphics.ContainsKey(member.Name) ? $"[{member.Name}]" : member.Name;
            var arguments = ArgumentsOf(member.Kind is MemberKind.PropertyLet or MemberKind.PropertySet ? member.Parameters.SkipLast(1) : member.Parameters);
            var call = arguments.Length == 0 ? $"@.{name}" : $"@.{name}({arguments})";
            switch (member.Kind)
            {
                case MemberKind.PropertyGet when IsObject(member.Type):
                    yield return new Probe(member.Name, "get", member.Type, [$"Set o = {call}"]);
                    break;
                case MemberKind.PropertyGet when member.Type is null or "Variant":
                    yield return new Probe(member.Name, "get", member.Type, [$"v = {call}", $"If Err.Number = 438 Then Err.Clear: Set o = {call}"]);
                    break;
                case MemberKind.PropertyGet:
                    yield return new Probe(member.Name, "get", member.Type, [$"v = {call}"]);
                    break;
                case MemberKind.PropertyLet:
                    var type = member.Parameters.LastOrDefault()?.Type;
                    var held = IsText(type) ? type : type is null or "Variant" || IsObject(type) ? "Variant" : "Long";
                    yield return new Probe(member.Name, "let", type, [$"Dim t As {held}", .. HasGet(declared, member.Name) ? new[] { $"t = {call}", "Err.Clear" } : [], $"{call} = t"]);
                    break;
                case MemberKind.PropertySet:
                    yield return new Probe(member.Name, "set", member.Parameters.LastOrDefault()?.Type,
                        ["Set o = Nothing", .. HasGet(declared, member.Name) ? new[] { $"Set o = {call}", "Err.Clear" } : [], $"Set {call} = o"]);
                    break;
                case MemberKind.Method when Graphics.TryGetValue(member.Name, out var drawn):
                    yield return new Probe(member.Name, "call", member.Type, [$"@.{member.Name} {drawn}"]);
                    break;
                case MemberKind.Method:
                    yield return new Probe(member.Name, "call", member.Type, [$"@.{name} {arguments}".TrimEnd()]);
                    break;
            }
        }
    }

    private static readonly Dictionary<string, string> Graphics = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Line"] = "(0, 0)-(1, 1)", ["Circle"] = "(1, 1), 1", ["PSet"] = "(0, 0)", ["Scale"] = "(0, 0)-(10, 10)", ["Print"] = "\"a\"",
    };

    private static bool HasGet(ClassDescription declared, string name)
        => declared.Members.Any(member => member.Kind == MemberKind.PropertyGet && string.Equals(member.Name, name, StringComparison.OrdinalIgnoreCase));

    private static string ProgramOf(Target target, IReadOnlyList<Probe> probes)
    {
        var text = new StringBuilder("Attribute VB_Name = \"Program\"\r\nPrivate v As Variant\r\nPrivate o As Object\r\n");
        var receiver = target.Direct ? target.Expression : "c";
        if (!target.Direct)
        {
            _ = text.Append($"Private c As {(target.Late || target.Library.Length == 0 ? "Object" : $"{target.Library}.{target.Class}")}\r\n");
        }

        void Procedure(string name, params string[] lines) => text.Append($"Private Sub {name}()\r\n{string.Concat(lines.Select(line => line + "\r\n"))}End Sub\r\n");
        Procedure("Setup", ["On Error Resume Next", .. target.Setup ?? [], .. target.Direct ? Array.Empty<string>() : [$"Set c = {target.Expression}"]]);
        for (var index = 0; index < probes.Count; index++)
        {
            Procedure($"P{index}", ["On Error Resume Next", $"Debug.Print \"#{index}\"",
                .. probes[index].Lines.Select(line => line.Replace("@", receiver, StringComparison.Ordinal)),
                $"Debug.Print \"@{index}|\" & CStr(Err.Number) & \"|\" & Err.Description"]);
        }

        // in groups: a procedure of a thousand calls is not what is measured.
        var groups = probes.Select((_, index) => index).Chunk(50).ToArray();
        for (var group = 0; group < groups.Length; group++)
        {
            Procedure($"G{group}", [.. groups[group].SelectMany(index => new[] { "Setup", $"P{index}" })]);
        }

        var made = target.Direct ? $"Debug.Print \"OBJ|\" & TypeName({target.Expression})" : $"Set c = {target.Expression}\r\nDebug.Print \"OBJ|\" & TypeName(c) & \"|\" & CStr(Err.Number) & \"|\" & Err.Description";
        _ = text.Append($"Public Sub Main()\r\nOn Error Resume Next\r\n{string.Concat((target.Init ?? []).Select(line => line + "\r\n"))}Debug.Print \"OBJ|made first|\" & CStr(Err.Number) & \"|\" & Err.Description\r\nSetup\r\nErr.Clear\r\n{made}\r\n"
            + $"{string.Concat(groups.Select((_, group) => $"G{group}\r\n"))}Debug.Print \"END\"\r\nEnd Sub\r\n");
        return text.ToString();
    }

    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(120);

    // runs the probes, and gives the answer of each: an error number and its text, "compile" or "internal" with what stopped it.
    private static async Task RunAsync(Fixture fixture, Target target, IReadOnlyList<Probe> probes, Action<Probe, string, string> answer, Action<string> note)
    {
        var from = 0;
        while (from < probes.Count)
        {
            var asked = probes.Skip(from).ToArray();
            var (world, held) = fixture.World();
            using var _ = held;
            ExecuteResult ran;
            try
            {
                ran = await ModuleWorkspace.RunUnattendedAsync([], ProgramOf(target, asked),
                    new ModuleWorkspace.WorkspaceLibraries(fixture.References, VisualBasicFormLifecycleTests.Shipped, Outside: world),
                    [(fixture.Form, fixture.Source, fixture.Designer)], fixture.Language).WaitAsync(Patience);
            }
            catch (TimeoutException)
            {
                note($"HANG at or after {asked[0].Member} {asked[0].Kind} ({asked.Length} probes)");
                throw;
            }
            catch (AssertFailedException refused)
            {
                if (asked.Length == 1)
                {
                    answer(asked[0], "compile", refused.Message);
                    return;
                }

                var half = asked.Length / 2;
                await RunAsync(fixture, target, asked[..half], answer, note);
                await RunAsync(fixture, target, asked[half..], answer, note);
                return;
            }

            var last = -1;
            var answered = new HashSet<int>();
            var ended = false;
            foreach (var line in ran.Output.Select(line => line.Trim()))
            {
                if (line.StartsWith('#') && int.TryParse(line[1..], out var started))
                {
                    last = started;
                }
                else if (line.StartsWith('@') && line.Split('|', 3) is [var index, var number, var description] && int.TryParse(index[1..], out var done))
                {
                    answered.Add(done);
                    answer(asked[done], number, description);
                }
                else if (line.StartsWith("OBJ|", StringComparison.Ordinal))
                {
                    note(line);
                }
                else if (line == "END")
                {
                    ended = true;
                }
            }

            if (ended)
            {
                return;
            }

            if (last < 0)
            {
                note($"NOT RUN {ran.Outcome} {ran.ErrorMessage}");
                return;
            }

            if (!answered.Contains(last))
            {
                answer(asked[last], "internal", $"{ran.Outcome} {ran.ErrorMessage} {string.Join("; ", ran.Diagnostics ?? [])}");
            }

            from += last + 1;
        }
    }

    private static string Clean(string text) => WhitePattern().Replace(text, " ").Trim();

    private static async Task MeasureAsync(string file, IEnumerable<(Fixture Fixture, Target Target)> targets, bool reverse)
    {
        if (Folder is not { Length: > 0 } folder)
        {
            Assert.Inconclusive("RDCORE_PROMISES names no folder.");
            return;
        }

        var path = Path.Combine(folder, file);
        await File.WriteAllTextAsync(path, string.Empty);
        void Row(params string?[] cells) => File.AppendAllText(path, string.Join('\t', cells.Select(cell => Clean(cell ?? ""))) + "\n");
        foreach (var (fixture, target) in targets)
        {
            var declared = Library(target.Library).Classes.Single(candidate => candidate.Name == target.Class);
            var probes = ProbesOf(declared, target.Library == RDFormsLibraries.MSForms).ToList();
            void Note(string text) => Row("NOTE", target.Library, target.Name, text);
            foreach (var read in probes.Where(probe => probe.Lines.Length == 0))
            {
                Row("ROW", target.Library, target.Name, read.Member, read.Kind, read.Type, "read", "");
            }

            await RunAsync(fixture, target, [.. probes.Where(probe => probe.Lines.Length > 0)],
                (probe, number, text) => Row("ROW", target.Library, target.Name, probe.Member, probe.Kind, probe.Type, number, text), Note);
            if (!reverse || target.Direct)
            {
                continue;
            }

            var known = declared.Members.Select(member => member.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            await RunAsync(fixture, target with { Late = true },
                [.. EveryName.Value.Where(name => !known.Contains(name)).Select(name => new Probe(name, "late", null,
                    [$"Set o = @.[{name}]", $"If Err.Number = 438 Then Err.Clear: v = @.[{name}]"]))],
                (probe, number, text) =>
                {
                    if (number != "438")
                    {
                        Row("UNDECLARED", target.Library, target.Name, probe.Member, "late", "", number, text);
                    }
                }, Note);
        }
    }

    private const string Attributes =
        "Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = False\r\n";

    private static Fixture OnRDForms(string inside, string root = "Form")
    {
        var document = $"<{root} xmlns=\"https://rubberduckvba.ca/schemas/rdforms\" FormatVersion=\"1\" Name=\"Form2\" Width=\"300\" Height=\"200\">\n{inside}\n</{root}>\n";
        return new("Form2", "Attribute VB_Name = \"Form2\"\r\n" + Attributes, FormXamlDocumentReader.DescriptorOf(document), [],
            () => (VisualBasicFormLifecycleTests.RDFormsWorld(), null), SupportedLanguages.VB6);
    }

    private static Fixture OnVB6(string inside, string root = "VB.Form", string? reference = null)
    {
        var source = $"VERSION 5.00\r\n{(reference is null ? "" : "Object = \"{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0\"; \"MSCOMCTL.OCX\"\r\n")}Begin {root} Form2 \r\n   Caption         =   \"Form2\"\r\n{inside}End\r\n"
            + "Attribute VB_Name = \"Form2\"\r\n" + Attributes;
        return new("Form2", source, FormDesigner.Read(source)!, reference is null ? [] : [reference],
            () => (VisualBasicFormLifecycleTests.RDFormsWorld(), null), SupportedLanguages.VB6);
    }

    private const string Control1 = "Form2.Control1";

    private static IEnumerable<(Fixture, Target)> RDFormsTargets()
    {
        const string library = RDFormsLibraries.RDForms;
        foreach (var modelled in ComponentClasses.All.Where(modelled => modelled.Kind == ComponentKind.Control && modelled.ClassName != "Page"))
        {
            string[] setup = modelled.ClassName is "ListBox" or "ComboBox" ? [$"{Control1}.AddItem \"a\""] : [];
            var inside = modelled.ClassName == "MultiPage" ? "<MultiPage Name=\"Control1\"><Page Name=\"Page1\" Caption=\"a\" /></MultiPage>" : $"<{modelled.ClassName} Name=\"Control1\" />";
            yield return (OnRDForms(inside), new Target(library, modelled.ClassName, Control1, Setup: setup));
        }

        yield return (OnRDForms("<MultiPage Name=\"Control1\"><Page Name=\"Page1\" Caption=\"a\" /></MultiPage>"), new Target(library, "Page", "Form2.Page1"));
        yield return (OnRDForms("<Menu Name=\"Control1\" Caption=\"a\" />"), new Target(library, "Menu", Control1));
        yield return (OnRDForms("<TextBox Name=\"Control1\" />"), new Target(library, "Control", Control1, Label: "Control (a TextBox)", Late: true));
        yield return (OnRDForms("<Label Name=\"Control1\" />"), new Target(library, "Control", Control1, Label: "Control (a Label)", Late: true));
        yield return (OnRDForms("<Label Name=\"Control1\" />"), new Target(library, "Form", "Form2"));
        yield return (OnRDForms("<Label Name=\"Control1\" />"), new Target(library, "Form", "Form2", Direct: true, Label: "Form (by its name)"));
        yield return (OnRDForms("<Label Name=\"Control1\" />"), new Target(library, "Controls", "Form2.Controls", Late: true));
        yield return (OnRDForms("", "MDIForm"), new Target(library, "MDIForm", "Form2"));
        yield return (OnRDForms("", "UserControl"), new Target(library, "UserControl", "Form2"));
        yield return (OnRDForms("", "PropertyPage"), new Target(library, "PropertyPage", "Form2"));
        yield return (OnRDForms("<Label Name=\"Control1\" />"), new Target(library, "Font", $"{Control1}.Font"));
        yield return (OnRDForms(""), new Target(library, "DataObject", "RDForms.Globals.Clipboard"));
        yield return (OnRDForms(""), new Target(library, "Screen", "RDForms.Globals.Screen"));
        foreach (var (control, items, item) in new[] { ("ListBox", "ListItems", "ListItem"), ("StatusBar", "StatusBarItems", "StatusBarItem"),
            ("TreeView", "TreeItems", "TreeItem"), ("TabStrip", "Tabs", "Tab"), ("ImageList", "ListImages", "ListImage") })
        {
            var held = control switch { "TabStrip" => "Tabs", "ImageList" => "ListImages", _ => "Items" };
            var fixture = OnRDForms($"<{control} Name=\"Control1\" />");
            string[] setup = [control == "ListBox" ? $"{Control1}.AddItem \"a\"" : $"{Control1}.{held}.Add \"a\""];
            yield return (fixture, new Target(library, items, $"{Control1}.{held}", Setup: setup));
            yield return (fixture, new Target(library, item, $"{Control1}.{held}(0)", Setup: setup));
        }
    }

    private static string Vb(string type)
        => $"   Begin {type} Control1 \r\n      {type switch { "VB.Menu" => "Caption         =   \"a\"", "VB.Line" => "X1              =   0", _ => "Left            =   0" }}\r\n   End\r\n";

    private static IEnumerable<(Fixture, Target)> VB6Targets()
    {
        const string library = RDFormsLibraries.VB;
        foreach (var port in FormsPortMap.VB6.Types.Where(port => port.LegacyLibrary == library && port.Kind == TypePortKind.Class
            && port.LegacyName is not ("Form" or "MDIForm" or "UserControl" or "PropertyPage" or "DataObject" or FormsPortMap.ExtenderClass)))
        {
            string[] setup = port.LegacyName is "ListBox" or "ComboBox" ? [$"{Control1}.AddItem \"a\""] : [];
            yield return (OnVB6(Vb($"VB.{port.LegacyName}")), new Target(library, port.LegacyName, Control1, Setup: setup));
        }

        yield return (OnVB6(Vb("VB.OLE")), new Target(library, "OLE", Control1));
        yield return (OnVB6(Vb("VB.Label")), new Target(library, "Form", "Form2"));
        yield return (OnVB6(Vb("VB.Label")), new Target(library, "Form", "Form2", Direct: true, Label: "Form (by its name)"));
        yield return (OnVB6("", "VB.MDIForm"), new Target(library, "MDIForm", "Form2"));
        foreach (var global in new[] { "App", "Screen", "Clipboard", "Printer" })
        {
            yield return (OnVB6(""), new Target(library, global, global));
        }
    }

    private static IEnumerable<(Fixture, Target)> CommonControlsTargets()
        => new[] { "ProgressBar", "StatusBar", "TabStrip", "Toolbar", "TreeView", "ListView", "ImageList", "Slider", "ImageCombo" }
            .Select(name => (OnVB6(Vb($"MSComctlLib.{(name == "ProgressBar" ? "ProgressBar" : name)}"), reference: RDFormsLibraries.MSComctlLib),
                new Target(RDFormsLibraries.MSComctlLib, name, Control1)));

    [SupportedOSPlatform("windows")]
    private static IEnumerable<(Fixture, Target)> MSFormsTargets()
    {
        const string library = RDFormsLibraries.MSForms;
        const string added = "ExampleView.Controls(\"Control1\")";
        var (name, source, designer) = FormHostingTests.ExampleView();
        var fixture = new Fixture(name, source, designer, [library], () => FormHostingTests.InProcess(), null);
        static string[] Add(string control) => [$"ExampleView.Controls.Add \"Forms.{control}.1\", \"Control1\""];
        foreach (var control in new[] { "CommandButton", "Label", "TextBox", "ListBox", "ComboBox", "CheckBox", "OptionButton", "ToggleButton", "Frame", "Image",
            "ScrollBar", "SpinButton", "MultiPage", "TabStrip" })
        {
            yield return (fixture, new Target(library, control, added, Add(control), control is "ListBox" or "ComboBox" ? [$"{added}.AddItem \"a\""] : []));
        }

        yield return (fixture, new Target(library, "Control", added, Add("TextBox"), Label: "Control (a TextBox)"));
        yield return (fixture, new Target(library, "UserForm", "ExampleView"));
        yield return (fixture, new Target(library, "Controls", "ExampleView.Controls"));
        yield return (fixture, new Target(library, "Pages", $"{added}.Pages", Add("MultiPage")));
        yield return (fixture, new Target(library, "Page", $"{added}.Pages(0)", Add("MultiPage")));
        yield return (fixture, new Target(library, "Tabs", $"{added}.Tabs", Add("TabStrip")));
        yield return (fixture, new Target(library, "Tab", $"{added}.Tabs(0)", Add("TabStrip")));
        yield return (fixture, new Target(library, "NewFont", $"{added}.Font", Add("Label")));
        yield return (fixture, new Target(library, "DataObject", "New MSForms.DataObject"));
    }

    [TestMethod]
    public Task RDForms_WhatEachClassAnswers() => MeasureAsync("rdforms.tsv", RDFormsTargets(), reverse: true);

    [TestMethod]
    public Task VB_WhatEachClassAnswers() => MeasureAsync("vb.tsv", VB6Targets(), reverse: true);

    [TestMethod]
    public Task MSComctlLib_WhatEachClassAnswers() => MeasureAsync("mscomctllib.tsv", CommonControlsTargets(), reverse: true);

    [TestMethod]
    [TestCategory("MSForms")]
    [SupportedOSPlatform("windows")]
    public Task MSForms_WhatEachClassAnswers()
    {
        FormHostingTests.RequireMicrosoftForms();
        return MeasureAsync("msforms.tsv", MSFormsTargets(), reverse: false);
    }

    // the classes as described, with their members and events, and the events the model's class raises: what the rows are read against.
    [TestMethod]
    public async Task TheLibraries_AsDescribed()
    {
        if (Folder is not { Length: > 0 } folder)
        {
            Assert.Inconclusive("RDCORE_PROMISES names no folder.");
            return;
        }

        var rows = new StringBuilder();
        foreach (var declared in Names.SelectMany(name => Library(name).Classes.Select(declared => (Library: name, Class: declared))))
        {
            foreach (var member in declared.Class.Members)
            {
                _ = rows.Append($"MEMBER\t{declared.Library}\t{declared.Class.Name}\t{member.Name}\t{member.Kind}\t{member.Type}\t{member.IsHidden}\t{member.IsAddition}\n");
            }

            var modelled = declared.Library == RDFormsLibraries.RDForms ? ComponentClasses.ByTypeName($"RDForms.{declared.Class.Name}") : null;
            foreach (var raised in declared.Class.Events)
            {
                _ = rows.Append($"EVENT\t{declared.Library}\t{declared.Class.Name}\t{raised.Name}\t{(modelled is null ? "" : modelled.Event(raised.Name) is null ? "not in the model" : "modelled")}\n");
            }
        }

        foreach (var port in FormsPortMap.VB6.Members.Select(port => (Map: "VB", Port: port)).Concat(FormsPortMap.MSForms.Members.Select(port => (Map: "MSForms", Port: port))))
        {
            _ = rows.Append($"PORT\t{port.Map}\t{port.Port.LegacyClass}\t{port.Port.LegacyName}\t{port.Port.RDFormsName}\n");
        }

        await File.WriteAllTextAsync(Path.Combine(folder, "described.tsv"), rows.ToString());
    }

    // which classes hold a control of each kind of form, and what a legacy ProgID or class gives on it.
    [TestMethod]
    public async Task TheLegacyClasses_OnEachKindOfForm()
    {
        if (Folder is not { Length: > 0 } folder)
        {
            Assert.Inconclusive("RDCORE_PROMISES names no folder.");
            return;
        }

        var rows = new StringBuilder();
        foreach (var (kind, fixture) in new[] { ("RDForms form", OnRDForms("<TextBox Name=\"Control1\" />")), ("VB6 form", OnVB6(Vb("VB.TextBox"))) })
        {
            foreach (var made in new[] { "", "VB.TextBox", "Forms.TextBox.1", "RDForms.TextBox" })
            {
                foreach (var held in new[] { "Object", "RDForms.TextBox", "VB.TextBox", "MSForms.TextBox", "RDForms.Control", "VB.Control", "MSForms.Control" })
                {
                    var expression = made.Length == 0 ? Control1 : $"Form2.Controls.Add(\"{made}\", \"Added1\")";
                    var program = $"Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\nOn Error Resume Next\r\nDim c As {held}\r\nDim o As Object\r\nDim v As Variant\r\n"
                        + $"Set c = {expression}\r\nDebug.Print \"Set \" & CStr(Err.Number) & \" \" & TypeName(c)\r\nErr.Clear\r\nSet o = c\r\n"
                        + string.Concat(new[] { "Text", "Value", "SelStart", "CurLine", "Name" }.Select(member =>
                            $"Err.Clear\r\nv = o.{member}\r\nDebug.Print \"{member} \" & CStr(Err.Number)\r\n")) + "End Sub\r\n";
                    string answer;
                    try
                    {
                        var ran = await ModuleWorkspace.RunUnattendedAsync([], program,
                            new ModuleWorkspace.WorkspaceLibraries([RDFormsLibraries.MSForms, RDFormsLibraries.RDForms], VisualBasicFormLifecycleTests.Shipped,
                                Outside: VisualBasicFormLifecycleTests.RDFormsWorld()),
                            [(fixture.Form, fixture.Source, fixture.Designer)], SupportedLanguages.VB6).WaitAsync(Patience);
                        answer = $"{string.Join(", ", ran.Output.Select(line => line.Trim()))} {ran.ErrorMessage}";
                    }
                    catch (AssertFailedException refused)
                    {
                        answer = refused.Message;
                    }

                    _ = rows.Append($"{kind}\t{(made.Length == 0 ? "designer" : made)}\t{held}\t{Clean(answer)}\n");
                }
            }
        }

        await File.WriteAllTextAsync(Path.Combine(folder, "legacy.tsv"), rows.ToString());
    }

    [GeneratedRegex(@"^\w+$")]
    private static partial Regex WordPattern();

    [GeneratedRegex(@"\s+")]
    private static partial Regex WhitePattern();
}
