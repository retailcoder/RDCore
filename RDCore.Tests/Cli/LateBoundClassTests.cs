using RDCore.External.Automation;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Server.Configuration;
using RDCore.Tests.Runtime.Libraries;
using System.Globalization;
using System.Reflection;
using static RDCore.Tests.Cli.ModuleWorkspace;

namespace RDCore.Tests.Cli;

/// <summary>
/// An object that a member declared <c>Object</c> or <c>Variant</c> returns is late-bound, as in MS-VBA, whether or not the project references a library that
/// declares its class. Its server is asked what its class is only when something needs it: <c>TypeName</c>, and also <c>TypeOf</c> or a Set to a variable of a
/// class when the server cannot tell whether the object is one. The server here is a fake that counts how often it is asked.
/// </summary>
[TestClass]
public sealed class LateBoundClassTests
{
    private static readonly LibraryDescription Lab = new()
    {
        Name = "Lab",
        Classes =
        [
            new ClassDescription
            {
                Name = "Shelf",
                ProgId = "Lab.Shelf",
                IsCreatable = true,
                Members =
                [
                    new MemberDescription
                    {
                        Name = "Value", Kind = MemberKind.PropertyGet, Type = "Variant", DispId = 0,
                        Parameters = [new ParameterDescription { Name = "Index", Type = "Variant", IsOptional = true }],
                    },
                    new MemberDescription
                    {
                        Name = "Value", Kind = MemberKind.PropertyLet, DispId = 0,
                        Parameters = [new ParameterDescription { Name = "Value", Type = "Variant", IsByVal = true }],
                    },
                    new MemberDescription { Name = "Label", Kind = MemberKind.PropertyGet, Type = "String" },
                    new MemberDescription { Name = "Label", Kind = MemberKind.PropertyLet, Parameters = [new ParameterDescription { Name = "Value", Type = "String", IsByVal = true }] },
                    new MemberDescription
                    {
                        Name = "Child", Kind = MemberKind.Method, Type = "Object",
                        Parameters = [new ParameterDescription { Name = "Index", Type = "Long", IsByVal = true }],
                    },
                ],
            },
            new ClassDescription
            {
                Name = "Rack",
                ProgId = "Lab.Rack",
                Members =
                [
                    new MemberDescription
                    {
                        Name = "Item", Kind = MemberKind.PropertyGet, Type = "Variant", DispId = 0,
                        Parameters = [new ParameterDescription { Name = "Index", Type = "Long", IsByVal = true, IsOptional = true }],
                    },
                    new MemberDescription
                    {
                        Name = "Item", Kind = MemberKind.PropertyLet, DispId = 0,
                        Parameters =
                        [
                            new ParameterDescription { Name = "Index", Type = "Long", IsByVal = true, IsOptional = true },
                            new ParameterDescription { Name = "Value", Type = "Variant", IsByVal = true },
                        ],
                    },
                ],
            },
            new ClassDescription { Name = "Crate", ProgId = "Lab.Crate", Members = [] },
        ],
    };

    // classes whose members name their own class (a node's peer, as a tree node's parent), and two classes that name each other.
    private static readonly LibraryDescription Ring = new()
    {
        Name = "Ring",
        Classes =
        [
            new ClassDescription
            {
                Name = "Node",
                ProgId = "Ring.Node",
                IsCreatable = true,
                Members =
                [
                    new MemberDescription { Name = "Peer", Kind = MemberKind.PropertyGet, Type = "Node" },
                    new MemberDescription { Name = "Peer", Kind = MemberKind.PropertySet, Parameters = [new ParameterDescription { Name = "Value", Type = "Node", IsByVal = true }] },
                    new MemberDescription { Name = "Link", Kind = MemberKind.Method, Parameters = [new ParameterDescription { Name = "Other", Type = "Node", IsByVal = true }] },
                    new MemberDescription { Name = "LinkOpt", Kind = MemberKind.Method, Parameters = [new ParameterDescription { Name = "Other", Type = "Node", IsByVal = true, IsOptional = true }] },
                    new MemberDescription { Name = "LinkOptRef", Kind = MemberKind.Method, Parameters = [new ParameterDescription { Name = "Other", Type = "Node", IsOptional = true }] },
                    new MemberDescription { Name = "Mark", Kind = MemberKind.Method, Parameters = [new ParameterDescription { Name = "Count", Type = "Long" }] },
                    new MemberDescription
                    {
                        Name = "Tag", Kind = MemberKind.PropertyLet,
                        Parameters =
                        [
                            new ParameterDescription { Name = "Index", Type = "Node", IsByVal = true },
                            new ParameterDescription { Name = "Value", Type = "String", IsByVal = true },
                        ],
                    },
                    new MemberDescription { Name = "Mate", Kind = MemberKind.PropertyGet, Type = "Twin" },
                    new MemberDescription { Name = "Mate", Kind = MemberKind.PropertySet, Parameters = [new ParameterDescription { Name = "Value", Type = "Twin", IsByVal = true }] },
                ],
            },
            new ClassDescription
            {
                Name = "Twin",
                ProgId = "Ring.Twin",
                Members =
                [
                    new MemberDescription { Name = "Mate", Kind = MemberKind.PropertyGet, Type = "Node" },
                    new MemberDescription { Name = "LinkOpt", Kind = MemberKind.Method, Parameters = [new ParameterDescription { Name = "Other", Type = "Node", IsByVal = true, IsOptional = true }] },
                    new MemberDescription { Name = "Mate", Kind = MemberKind.PropertySet, Parameters = [new ParameterDescription { Name = "Value", Type = "Node", IsByVal = true }] },
                ],
            },
        ],
    };

    private sealed class Shelf
    {
        public string Label { get; set; } = "empty";

        // the member the server calls its default one (DISPID_VALUE).
        public object? Value { get; set; } = 42;

        // an object a member with arguments returns, as Excel's Cells(1, 1) returns a Range.
        public Shelf Child(int index) => new() { Label = $"child {index}" };

        // the objects of the classes that name their own: a node's peer, a method that takes another node.
        public object? Peer { get; set; }

        public object? Mate { get; set; }

        public void Link(object other) => Peer = other;

        // an optional parameter of the class that names its own class, which the server is given Nothing for when the call leaves it out.
        public void LinkOpt(object? other) => Peer = other;

        public void LinkOptRef(object? other) => Peer = other;

        public void Mark(int count) => Peer = count;
    }

    private sealed class FakeServer(bool tells, string[]? alsoInstanceOf = null) : IAutomationServer
    {
        private int _asked;

        /// <summary>
        /// How many times the server was asked what an object's class is.
        /// </summary>
        public int Asked => Volatile.Read(ref _asked);

        public bool IsAvailable => true;

        public object CreateObject(string progId) => new Shelf();

        public object GetObject(ExternalObjectRequest request) => new Shelf();

        /// <summary>
        /// The members the server was asked to call, by name.
        /// </summary>
        public System.Collections.Concurrent.ConcurrentQueue<string> Calls { get; } = [];

        /// <summary>
        /// What the server was given for the object it takes in LinkOpt and LinkOptRef: the type of what it got (a DispatchWrapper of no object is how Nothing is given).
        /// </summary>
        public System.Collections.Concurrent.ConcurrentQueue<string> Received { get; } = [];

        public object? Invoke(object target, string member, AutomationInvocation invocation, object?[] arguments, bool[] byReference, CultureInfo culture)
        {
            Calls.Enqueue(member);
            if (member.StartsWith("LinkOpt", StringComparison.Ordinal))
            {
                Received.Enqueue(arguments.Length == 1 ? arguments[0]?.GetType().Name ?? "null" : $"{arguments.Length} arguments");
            }

            var name = member == "[DISPID=0]" ? nameof(Shelf.Value) : member;
            if (name == "Tag")
            {
                return null;
            }

            var flags = BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase | invocation switch
            {
                AutomationInvocation.Get => BindingFlags.GetProperty | BindingFlags.InvokeMethod,
                AutomationInvocation.Let or AutomationInvocation.Set => BindingFlags.SetProperty,
                _ => BindingFlags.InvokeMethod,
            };

            return typeof(Shelf).InvokeMember(name, flags, null, target, arguments, CultureInfo.InvariantCulture);
        }

        public string? ClassNameOf(object target)
        {
            _ = Interlocked.Increment(ref _asked);
            return target is Shelf ? "Lab.Shelf" : null;
        }

        // what the object answers to (QueryInterface), when the server tells; null leaves it to the class the object is.
        public bool? IsInstanceOf(object target, string library, string className) => tells ? target is Shelf && (className == "Shelf" || alsoInstanceOf?.Contains(className) == true) : null;

        public void Release(object handle)
        {
        }

        public bool MoveNext(object enumerator, out object? current)
        {
            current = null;
            return false;
        }

        public void Reset(object enumerator)
        {
        }

        public void Advise(object source, IAutomationEventSink sink)
        {
        }

        public void Unadvise(object source)
        {
        }
    }

    private static async Task<(string[] Output, int Asked)> Run(bool referenced, bool tells, params string[] lines)
    {
        var server = new FakeServer(tells);
        var output = await RunAsync([], $"Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\n{string.Join("\r\n", lines)}\r\nEnd Sub\r\n",
            new WorkspaceLibraries(referenced ? ["Lab"] : [], new InMemoryLibrarySource(Lab), server, true));
        return (output, server.Asked);
    }

    // calls, the objects they return, the default member as a value, Is: none of it needs the class.
    [TestMethod]
    [DataRow(true, DisplayName = "the project references the library")]
    [DataRow(false, DisplayName = "the project references nothing")]
    public async Task AnObjectNothingNeedsTheClassOf_IsNeverAskedForIt(bool referenced)
    {
        var (output, asked) = await Run(referenced, tells: false,
            "Dim s As Object",
            "Set s = CreateObject(\"Lab.Shelf\")",
            "Debug.Print s.Label",
            "Debug.Print s.Child(1).Label",
            "Dim c As Object",
            "Set c = s.Child(2)",
            "Debug.Print c.Label",
            "Debug.Print c Is c",
            "Debug.Print s",
            "Dim v As Variant",
            "v = s.Child(3)",
            "Debug.Print v + 1",
            "Debug.Print VarType(s)",
            "Debug.Print IsObject(c)");

        CollectionAssert.AreEqual(new[] { "empty", "child 1", "child 2", "True", "42", "43", "3", "True" }, output);
        Assert.AreEqual(0, asked);
    }

    // MS-VBAL §5.4.3.8: a value let-assigned to an object is assigned to its default member, which a late-bound object's server calls DISPID_VALUE.
    [TestMethod]
    [DataRow(true, DisplayName = "the project references the library")]
    [DataRow(false, DisplayName = "the project references nothing")]
    public async Task AValueAssignedToTheObject_IsAssignedToItsDefaultMember(bool referenced)
    {
        var (output, _) = await Run(referenced, tells: false,
            "Dim s As Object",
            "Set s = CreateObject(\"Lab.Shelf\")",
            "s = 5",
            "Debug.Print s",
            "Debug.Print s.Value");

        CollectionAssert.AreEqual(new[] { "5", "5" }, output);
    }

    [TestMethod]
    [DataRow(true, DisplayName = "the project references the library")]
    [DataRow(false, DisplayName = "the project references nothing")]
    public async Task TypeName_AsksTheServer_EachTime(bool referenced)
    {
        var (output, asked) = await Run(referenced, tells: false,
            "Dim s As Object",
            "Set s = CreateObject(\"Lab.Shelf\")",
            "Debug.Print TypeName(s)",
            "Debug.Print TypeName(s)",
            "Debug.Print TypeName(s.Child(1))");

        CollectionAssert.AreEqual(new[] { "Shelf", "Shelf", "Shelf" }, output);
        Assert.AreEqual(3, asked);
    }

    [TestMethod]
    [DataRow(true, 0, DisplayName = "the server tells what the object is")]
    [DataRow(false, 2, DisplayName = "the server cannot tell: the class is asked")]
    public async Task TypeOf_IsTheObjectsClass(bool tells, int expectedAsked)
    {
        var (output, asked) = await Run(referenced: true, tells,
            "Dim s As Object",
            "Set s = CreateObject(\"Lab.Shelf\")",
            "Debug.Print TypeOf s Is Lab.Shelf",
            "Debug.Print TypeOf s Is Lab.Crate");

        CollectionAssert.AreEqual(new[] { "True", "False" }, output);
        Assert.AreEqual(expectedAsked, asked);
    }

    // a variable of the class holds the object, and its members are those of the class.
    [TestMethod]
    [DataRow(true, 0, DisplayName = "the server tells what the object is")]
    [DataRow(false, 1, DisplayName = "the server cannot tell: the class is asked")]
    public async Task ASetToAVariableOfTheClass_HoldsTheObject(bool tells, int expectedAsked)
    {
        var (output, asked) = await Run(referenced: true, tells,
            "Dim s As Object",
            "Set s = CreateObject(\"Lab.Shelf\")",
            "Dim t As Lab.Shelf",
            "Set t = s.Child(2)",
            "Debug.Print t.Label",
            "t.Label = \"relabelled\"",
            "Debug.Print t.Label",
            "Debug.Print t.Child(4).Label");

        CollectionAssert.AreEqual(new[] { "child 2", "relabelled", "child 4" }, output);
        Assert.AreEqual(expectedAsked, asked);
    }

    [TestMethod]
    [DataRow(true, DisplayName = "the server tells what the object is")]
    [DataRow(false, DisplayName = "the server cannot tell: the class is asked")]
    public async Task ASetToAVariableOfAnotherClass_IsATypeMismatch(bool tells)
    {
        var (output, _) = await Run(referenced: true, tells,
            "On Error Resume Next",
            "Dim s As Object",
            "Set s = CreateObject(\"Lab.Shelf\")",
            "Dim c As Lab.Crate",
            "Set c = s",
            "Debug.Print Err.Number",
            "Debug.Print c Is Nothing");

        CollectionAssert.AreEqual(new[] { "13", "True" }, output);
    }

    // a member the library's class declares, reached through an expression declared as that class, is matched by the rules for the library whatever made the
    // object, when it is read and when it is assigned; reached through an expression declared Object, the same object's member is bound late, and only the
    // category decides it.
    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task ARuleOnTheLibrary_RefusesAReadAndAnAssignmentThroughAVariableOfItsClass_AndNotThroughAnObject(VBExecutionEngine engine)
    {
        var (ran, _) = await RanUnderABlockOfLabAsync(engine, "Shelf", [], "",
            "Debug.Print t.Label",
            "Debug.Print Err.Number: Err.Clear",
            "t.Label = \"x\"",
            "Debug.Print Err.Number: Err.Clear",
            "Set o = t",
            "Debug.Print o.Label",
            "Debug.Print Err.Number");

        CollectionAssert.AreEqual(new[] { "0", "70", "70", "empty", "0" }, ran.Output.Select(line => line.Trim()).ToArray(), ran.ErrorMessage);
    }

    // the default member of the library's class, reached through an expression declared as that class: matched by the rules for the library when it is
    // indexed and when the object is assigned a value, with or without an index, and through a With block.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "Shelf", "Debug.Print t(1)")]
    [DataRow(VBExecutionEngine.Compiled, "Shelf", "Debug.Print t(1)")]
    [DataRow(VBExecutionEngine.Interpreter, "Shelf", "t = 7")]
    [DataRow(VBExecutionEngine.Compiled, "Shelf", "t = 7")]
    [DataRow(VBExecutionEngine.Interpreter, "Rack", "t(1) = 7")]
    [DataRow(VBExecutionEngine.Compiled, "Rack", "t(1) = 7")]
    [DataRow(VBExecutionEngine.Interpreter, "Shelf", "With t: .Value = 7: End With")]
    [DataRow(VBExecutionEngine.Compiled, "Shelf", "With t: .Value = 7: End With")]
    public async Task ARuleOnTheLibrary_RefusesTheDefaultMemberThroughAVariableOfItsClass_IndexedOrAssigned(
        VBExecutionEngine engine, string declaredAs, string statement)
    {
        var (ran, server) = await RanUnderABlockOfLabAsync(engine, declaredAs, [], "", statement, "Debug.Print Err.Number");

        CollectionAssert.AreEqual(new[] { "0", "70" }, ran.Output.Select(line => line.Trim()).ToArray(), ran.ErrorMessage);
        CollectionAssert.AreEqual(Array.Empty<string>(), server.Calls.ToArray());
    }

    // the object's own value, which Print reads through its default member, is read late and only the category decides it: a rule on the library would
    // refuse it as it refuses the indexed read.
    [TestMethod]
    [Ignore("not implemented: a rule on the library refuses the value of an object of its class read through its default member")]
    public async Task ARuleOnTheLibrary_RefusesTheValueOfAnObjectOfItsClass()
    {
        var (ran, _) = await RanUnderABlockOfLabAsync(VBExecutionEngine.Interpreter, "Shelf", [], "", "Debug.Print t", "Debug.Print Err.Number");

        CollectionAssert.AreEqual(new[] { "0", "70" }, ran.Output.Select(line => line.Trim()).ToArray(), ran.ErrorMessage);
    }

    // a member of a With block's target and of Me is declared as the type of the expression it is a member of, as any other is: the rule applies.
    private static readonly string Holder = ClassModule("Holder",
        "Public F As Lab.Rack",
        "Public H As Holder",
        "Public Sub Init()", "    Set F = GetObject(\"C:\\Data\\Shelf.lab\")", "    Set H = Me", "End Sub",
        "Public Sub Go(ByVal n As Long)",
        "    On Error Resume Next",
        "    Dim x As Variant",
        "    Select Case n",
        "    Case 1: Me.F = 7",
        "    Case 2: Me.F(1) = 7",
        "    Case 3: Me.F.Item = 7",
        "    Case 4: x = Me.F(1)",
        "    Case 5: With Me: With .F: .Item = 7: End With: End With",
        "    End Select",
        "    Debug.Print Err.Number",
        "End Sub");

    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "With c: .F = 7: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: .F = 7: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: .F(1) = 7: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: .F(1) = 7: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: .F.Item = 7: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: .F.Item = 7: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: x = .F(1): End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: x = .F(1): End With")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go 1")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go 1")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go 2")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go 2")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go 3")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go 3")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go 4")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go 4")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go 5")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go 5")]
    public async Task ARuleOnTheLibrary_RefusesAMemberReachedThroughWithOrMe_AsThroughAVariable(VBExecutionEngine engine, string statement)
    {
        var (ran, server) = await RanUnderABlockOfLabAsync(
            engine, "Rack", [("Holder", Holder)], "", "Dim c As New Holder, x As Variant", "c.Init", statement, "Debug.Print Err.Number");

        // the first line is the error of the GetObject; the second the error of the statement, which Go prints where it is written in Me's class.
        Assert.AreEqual("70", ran.Output.Select(line => line.Trim()).Skip(1).First(), ran.ErrorMessage);
        CollectionAssert.AreEqual(Array.Empty<string>(), server.Calls.ToArray());
    }

    // the member of a With block's target is declared as the type of the block's expression (.F), which is a member of the block around it, at any depth.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .F: .Item = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .F: .Item = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .F: x = .Item(1): End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .F: x = .Item(1): End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: .F = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: .F = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: .F(1) = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: .F(1) = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: With .F: .Item = 7: End With: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: With .F: .Item = 7: End With: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: With .H: x = .F(1): End With: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: With .H: x = .F(1): End With: End With: End With")]
    public async Task ARuleOnTheLibrary_RefusesAMemberReachedThroughNestedWithBlocks_AsThroughAVariable(VBExecutionEngine engine, string statement)
    {
        var (ran, server) = await RanUnderABlockOfLabAsync(
            engine, "Rack", [("Holder", Holder)], "", "Dim c As New Holder, x As Variant", "c.Init", statement, "Debug.Print Err.Number");

        Assert.AreEqual("70", ran.Output.Select(line => line.Trim()).Skip(1).First(), ran.ErrorMessage);
        CollectionAssert.AreEqual(Array.Empty<string>(), server.Calls.ToArray());
    }

    // which blocks a statement is in is the statement's, wherever control came from: a GoSub into the nested block, and the Return out of it.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task ARuleOnTheLibrary_RefusesAMemberOfANestedWithBlock_ReachedByAGoSub(VBExecutionEngine engine)
    {
        var (ran, server) = await RanUnderABlockOfLabAsync(
            engine, "Rack", [("Holder", Holder)], "", "Dim c As New Holder", "c.Init",
            "With c", "With .H", "GoSub Inner", "Debug.Print \"back\"", "GoTo Done",
            "Inner:", ".F.Item = 7", "Debug.Print Err.Number", "Return",
            "Done:", "End With", "End With");

        CollectionAssert.AreEqual(new[] { "70", "back" }, ran.Output.Select(line => line.Trim()).Skip(1).ToArray(), ran.ErrorMessage);
        CollectionAssert.AreEqual(Array.Empty<string>(), server.Calls.ToArray());
    }

    // the block of a record is typed as the record's own type, and a block of an object the record holds is a member of it.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task ARuleOnTheLibrary_RefusesAMemberReachedThroughAWithBlockOfAnObjectOfARecord(VBExecutionEngine engine)
    {
        var (ran, server) = await RanUnderABlockOfLabAsync(
            engine, "Rack", [],
            "Private Type Rec\r\nS As Lab.Rack\r\nEnd Type\r\n",
            "Dim r As Rec", "Set r.S = t", "With r: With .S: .Item = 7: End With: End With", "Debug.Print Err.Number");

        Assert.AreEqual("70", ran.Output.Select(line => line.Trim()).Last(), ran.ErrorMessage);
        CollectionAssert.AreEqual(Array.Empty<string>(), server.Calls.ToArray());
    }

    private static readonly (string Name, string Source)[] RingClasses =
    [
        ("Other", ClassModule("Other", "Public X As Long", "Public Sub Mark(Count As Long)", "End Sub")),
        ("Box", ClassModule("Box",
            "Public N As Ring.Node",
            "Public Sub Init()", "    Set N = GetObject(\"C:\\Data\\Shelf.lab\")", "End Sub",
            "Public Sub Go()", "    On Error Resume Next", "    Set Me.N.Peer = N", "    Debug.Print Err.Number", "End Sub")),
    ];

    private static async Task<(string[] Output, FakeServer Server)> RunRing(VBExecutionEngine engine, string statement)
    {
        if (engine is VBExecutionEngine.Compiled)
        {
            CompiledExecutionTests.RequirePayloads();
        }

        var server = new FakeServer(tells: true, alsoInstanceOf: ["Node", "Twin"]);
        var output = await RunAsync(RingClasses,
            "Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\nDim c As New Box, n As Ring.Node, w As Ring.Twin, o As Object\r\nc.Init\r\n" +
            "Set w = GetObject(\"C:\\Data\\Shelf.lab\")\r\nSet o = GetObject(\"C:\\Data\\Shelf.lab\")\r\n" +
            $"On Error Resume Next\r\n{statement}\r\nDebug.Print Err.Number\r\nEnd Sub\r\n",
            new WorkspaceLibraries(["Ring"], new InMemoryLibrarySource(Ring), server, true), engine);
        return (output, server);
    }

    // a member of a library's class that names the class itself - the value of a Property Set, a parameter of a method or the index of a Property Let - takes an
    // object of the class, whichever way the class is reached; the library is read a class at a time, so the name is resolved where the member is used.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "Set n = c.N: Set n.Peer = n", "Peer")]
    [DataRow(VBExecutionEngine.Compiled, "Set n = c.N: Set n.Peer = n", "Peer")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: Set .N.Peer = .N: End With", "Peer")]
    [DataRow(VBExecutionEngine.Compiled, "With c: Set .N.Peer = .N: End With", "Peer")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go", "Peer")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go", "Peer")]
    [DataRow(VBExecutionEngine.Interpreter, "With c.N: Set .Peer = Nothing: End With", "Peer")]
    [DataRow(VBExecutionEngine.Compiled, "With c.N: Set .Peer = Nothing: End With", "Peer")]
    [DataRow(VBExecutionEngine.Interpreter, "c.N.Link c.N", "Link")]
    [DataRow(VBExecutionEngine.Compiled, "c.N.Link c.N", "Link")]
    [DataRow(VBExecutionEngine.Interpreter, "c.N.Tag(c.N) = \"x\"", "Tag")]
    [DataRow(VBExecutionEngine.Compiled, "c.N.Tag(c.N) = \"x\"", "Tag")]
    [DataRow(VBExecutionEngine.Interpreter, "Set c.N.Mate = w: Set w.Mate = c.N", "Mate")]
    [DataRow(VBExecutionEngine.Compiled, "Set c.N.Mate = w: Set w.Mate = c.N", "Mate")]
    [DataRow(VBExecutionEngine.Interpreter, "Set c.N.Peer = o", "Peer")]
    [DataRow(VBExecutionEngine.Compiled, "Set c.N.Peer = o", "Peer")]
    [DataRow(VBExecutionEngine.Interpreter, "c.N.Link o", "Link")]
    [DataRow(VBExecutionEngine.Compiled, "c.N.Link o", "Link")]
    [DataRow(VBExecutionEngine.Interpreter, "Set c.N.Mate = o", "Mate")]
    [DataRow(VBExecutionEngine.Compiled, "Set c.N.Mate = o", "Mate")]
    public async Task AMemberOfALibraryClassThatNamesItsOwnClass_TakesAnObjectOfTheClass(VBExecutionEngine engine, string statement, string reached)
    {
        var (output, server) = await RunRing(engine, statement);

        Assert.AreEqual("0", output.First().Trim(), string.Join(",", output));
        Assert.AreEqual(reached, server.Calls.LastOrDefault() ?? "");
    }

    // an Optional parameter of the class that names its own class takes what a parameter of another class of the library takes when the
    // call leaves its argument out: Nothing, which the server is given (a DispatchWrapper of no object).
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "c.N.LinkOpt")]
    [DataRow(VBExecutionEngine.Compiled, "c.N.LinkOpt")]
    [DataRow(VBExecutionEngine.Interpreter, "c.N.LinkOptRef")]
    [DataRow(VBExecutionEngine.Compiled, "c.N.LinkOptRef")]
    [DataRow(VBExecutionEngine.Interpreter, "With c.N: .LinkOpt: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c.N: .LinkOpt: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "w.LinkOpt")]
    [DataRow(VBExecutionEngine.Compiled, "w.LinkOpt")]
    public async Task AnOptionalParameterOfTheClassItself_LeftOut_IsNothing(VBExecutionEngine engine, string statement)
    {
        var (output, server) = await RunRing(engine, statement);

        Assert.AreEqual("0", output.First().Trim(), string.Join(",", output));
        CollectionAssert.AreEqual(new[] { nameof(System.Runtime.InteropServices.DispatchWrapper) }, server.Received.ToArray());
    }

    // CallByName gives a parameter of the class itself an object of it, or Nothing, by value, by reference and as what a Property Set assigns; what is no object
    // is a type mismatch, and the server is not called. A variable is given a library's ByRef parameter by its value.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "5", "13")]
    [DataRow(VBExecutionEngine.Compiled, "5", "13")]
    [DataRow(VBExecutionEngine.Interpreter, "Empty", "13")]
    [DataRow(VBExecutionEngine.Compiled, "Empty", "13")]
    [DataRow(VBExecutionEngine.Interpreter, "New Ring.Node", "0")]
    [DataRow(VBExecutionEngine.Compiled, "New Ring.Node", "0")]
    [DataRow(VBExecutionEngine.Interpreter, "Nothing", "0")]
    [DataRow(VBExecutionEngine.Compiled, "Nothing", "0")]
    [DataRow(VBExecutionEngine.Interpreter, "n", "0")]
    [DataRow(VBExecutionEngine.Compiled, "n", "0")]
    public async Task CallByName_GivesAParameterOfTheDeclaringClass_AnObjectOfTheClassOrNothing(VBExecutionEngine engine, string value, string error)
    {
        var (output, server) = await RunRing(engine, "Set n = New Ring.Node\r\n" + string.Join("\r\nDebug.Print Err.Number: Err.Clear\r\n",
            $"CallByName n, \"Link\", VbMethod, {value}", $"CallByName n, \"LinkOptRef\", VbMethod, {value}", $"CallByName n, \"Peer\", VbSet, {value}"));

        Assert.AreEqual($"{error},{error},{error}", string.Join(",", output.Select(line => line.Trim())));
        CollectionAssert.AreEqual(error == "0" ? new[] { "Link", "LinkOptRef", "Peer" } : [], server.Calls.ToArray());
    }

    // MS-VBAL §5.3.1.11: compiled code holds a variable it passes by reference in a cell, which a library's member knows nothing of: the member is given the
    // variable, early bound and late bound, where a class of the workspace has a member of the same name and parameters.
    [TestMethod]
    [DataRow("n.Mark i", DisplayName = "early bound")]
    [DataRow("Set o = n: o.Mark i", DisplayName = "late bound")]
    public async Task ANumericVariable_GivenByReferenceToALibrarysMember_IsGivenByCompiledCode(string statement)
    {
        var (output, server) = await RunRing(VBExecutionEngine.Compiled, $"Dim i As Long\r\ni = 5\r\nSet n = New Ring.Node\r\n{statement}");

        Assert.AreEqual("0", output.First().Trim(), string.Join(",", output));
        CollectionAssert.AreEqual(new[] { "Mark" }, server.Calls.ToArray());
    }

    // an object of an unrelated class is a type mismatch there, as it is for a parameter of any other library class: the member is not called.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "Set c.N.Peer = New Other")]
    [DataRow(VBExecutionEngine.Compiled, "Set c.N.Peer = New Other")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: Set .N.Peer = New Other: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: Set .N.Peer = New Other: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "c.N.Link New Other")]
    [DataRow(VBExecutionEngine.Compiled, "c.N.Link New Other")]
    public async Task AnObjectOfAnotherClass_IsATypeMismatchForAParameterOfTheDeclaringClass(VBExecutionEngine engine, string statement)
    {
        var (output, server) = await RunRing(engine, statement);

        Assert.AreEqual("13", output.First().Trim(), string.Join(",", output));
        Assert.AreEqual("", server.Calls.LastOrDefault() ?? "");
    }

    // a library class that declares no default member has no declared one for the rule to match: the object's own is assigned, as it is when the variable
    // is declared Object.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task AValueAssignedToAVariableOfALibraryClassWithNoDefaultMember_IsAssignedToTheObjectsDefaultMember(VBExecutionEngine engine)
    {
        if (engine is VBExecutionEngine.Compiled)
        {
            CompiledExecutionTests.RequirePayloads();
        }

        var libraries = new WorkspaceLibraries(["Lab"], new InMemoryLibrarySource(Lab), new FakeServer(tells: true, alsoInstanceOf: ["Crate"]), true);
        var output = await RunAsync([], "Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\n" +
            "Dim t As Lab.Crate, o As Object\r\nSet t = GetObject(\"C:\\Data\\Shelf.lab\")\r\nt = 7\r\nSet o = t\r\nDebug.Print o.Value\r\nEnd Sub\r\n", libraries, engine);

        CollectionAssert.AreEqual(new[] { "7" }, output.Select(line => line.Trim()).ToArray());
    }

    // a program that holds the server's object, which GetObject gives by its path, in a variable t of the class declaredAs, under a rule of the settings that
    // blocks the library; it goes on after an error, and prints the error of the GetObject first.
    private static async Task<(ExecuteResult Ran, FakeServer Server)> RanUnderABlockOfLabAsync(
        VBExecutionEngine engine, string declaredAs, IReadOnlyList<(string Name, string Source)> classes, string declarations, params string[] lines)
    {
        if (engine is VBExecutionEngine.Compiled)
        {
            CompiledExecutionTests.RequirePayloads();
        }

        var options = new SdkExecutionPolicyOptions();
        options.Automation.Rules["Lab"] = new SdkExecutionChildRuleOptions { Mode = ExecutionPolicyMode.Block };
        var policy = options.ToPolicy(out var issues);
        Assert.IsEmpty(issues, string.Join("; ", issues));
        string[] program =
        [
            "On Error Resume Next",
            $"Dim t As Lab.{declaredAs}, o As Object",
            "Set t = GetObject(\"C:\\Data\\Shelf.lab\")",
            "Debug.Print Err.Number: Err.Clear",
            .. lines,
        ];

        ExecuteResult? ran = null;
        var server = new FakeServer(tells: true, alsoInstanceOf: ["Rack"]);
        await InspectAsync(classes, $"Attribute VB_Name = \"Program\"\r\n{declarations}Public Sub Main()\r\n{string.Join("\r\n", program)}\r\nEnd Sub\r\n", (_, run, _) =>
        {
            ran = run;
            return Task.CompletedTask;
        }, libraries: new WorkspaceLibraries(["Lab"], new InMemoryLibrarySource(Lab), server, true), engine: engine,
            environment: profile => profile with { Policy = policy });
        return (ran!, server);
    }
}
