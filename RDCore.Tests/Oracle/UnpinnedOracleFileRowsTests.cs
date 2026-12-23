using RDCore.SDK.Runtime.Libraries;
using System.IO.Abstractions;
using static RDCore.Tests.Cli.ModuleWorkspace;
using Template = RDCore.Tests.Oracle.OracleRowProgram;

namespace RDCore.Tests.Oracle;

/// <summary>
/// The rows of <see cref="UnpinnedOracleRowsTests"/> that read or write real files: a program's own file, in the temporary folder (a program's files are
/// on the real disk in these runs, <c>ModuleWorkspace</c> has no in-memory side for them), or the shipped description of a library. Slow, as every test
/// that does real I/O is. Written from the grids on 2026-12-23 and not run then.
/// </summary>
[TestClass]
[TestCategory(TestCategories.Slow)]
public sealed class UnpinnedOracleFileRowsTests
{
    // stdole as StdFontTests has it: the font is the platform's own, and the machine of these tests has no automation server.
    private static WorkspaceLibraries Stdole => new(
        ["stdole"], new DirectoryLibrarySource(new FileSystem(), RDCore.Tests.Runtime.Libraries.ShippedLibrariesTests.Symbols),
        RDCore.External.Automation.UnavailableAutomationServer.Instance);

    private static Task AssertRowAsync(Template program, string id, string body, string expected, WorkspaceLibraries libraries)
        => program.AssertRowAsync(id, body, expected, libraries);

    private static Task AssertRowAsync(Template program, string id, string body, string expected) => program.AssertRowAsync(id, body, expected, file: true);

    // ====================================================================================================
    // callbyname-class-check: StdFont (the stdole library is read from the shipped library files)
    // ====================================================================================================

    // the StdFont rows (K379-K459): they need the stdole library, as RDCore.Tests/Runtime/Fonts/StdFontTests.cs:18-20 gives it to ModuleWorkspace.RunAsync
    // (a DirectoryLibrarySource over the shipped libraries: real files, so this method is for the class marked as the file tests are, or needs a helper
    // overload that takes ModuleWorkspace.WorkspaceLibraries). The oracle made the font with CreateObject("StdFont") for the late-bound and CallByName
    // rows; here it is New StdFont held in an Object variable, which is the same object reached late.
    [TestMethod]
    [DataRow("KN/K379", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|size=\" & fnt.Size",
        "0|size=5.25", DisplayName = "CallByName, StdFont.Size = V, given n5")]
    [DataRow("KN/K380", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 "
        + "& \"|size=\" & fnt.Size", "13|size=8.25", DisplayName = "CallByName, StdFont.Size = V, given nStr")]
    [DataRow("KN/K381", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 "
        + "& \"|size=\" & fnt.Size", "380|size=8.25", DisplayName = "CallByName, StdFont.Size = V, given nEmpty")]
    [DataRow("KN/K382", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 "
        + "& \"|size=\" & fnt.Size", "13|size=8.25", DisplayName = "CallByName, StdFont.Size = V, given nNull")]
    [DataRow("KN/K383", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = "
        + "r1 & \"|size=\" & fnt.Size", "13|size=8.25", DisplayName = "CallByName, StdFont.Size = V, given nNothing")]
    [DataRow("KN/K384", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|size=\" & fnt.Size", "13|size=8.25", DisplayName = "CallByName, StdFont.Size = V, given nWidget (project class)")]
    [DataRow("KN/K385", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|size=\" & fnt.Size",
        "13|size=8.25", DisplayName = "CallByName, StdFont.Size = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K386", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, rt ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|size=\" & fnt.Size",
        "0|size=12", DisplayName = "CallByName, StdFont.Size = V, given nRight")]
    [DataRow("KN/K387", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Size\", VbLet, rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|size=\" & fnt.Size",
        "0|size=12", DisplayName = "CallByName, StdFont.Size = V, given nVarRight")]
    [DataRow("KN/K388", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "0|size=5.25",
        DisplayName = "late-bound, StdFont.Size = V, given n5")]
    [DataRow("KN/K389", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size", "13|size=8.25",
        DisplayName = "late-bound, StdFont.Size = V, given nStr")]
    [DataRow("KN/K390", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size", "380|size=8.25",
        DisplayName = "late-bound, StdFont.Size = V, given nEmpty")]
    [DataRow("KN/K391", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "13|size=8.25",
        DisplayName = "late-bound, StdFont.Size = V, given nNull")]
    [DataRow("KN/K392", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size", "13|size=8.25",
        DisplayName = "late-bound, StdFont.Size = V, given nNothing")]
    [DataRow("KN/K393", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size",
        "13|size=8.25", DisplayName = "late-bound, StdFont.Size = V, given nWidget (project class)")]
    [DataRow("KN/K394", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "13|size=8.25",
        DisplayName = "late-bound, StdFont.Size = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K396", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "0|size=12",
        DisplayName = "late-bound, StdFont.Size = V, given nVarRight")]
    [DataRow("KN/K397", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "0|size=5.25",
        DisplayName = "early-bound, StdFont.Size = V, given n5")]
    [DataRow("KN/K398", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size", "13|size=8.25",
        DisplayName = "early-bound, StdFont.Size = V, given nStr")]
    [DataRow("KN/K399", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size", "380|size=8.25",
        DisplayName = "early-bound, StdFont.Size = V, given nEmpty")]
    [DataRow("KN/K400", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "13|size=8.25",
        DisplayName = "early-bound, StdFont.Size = V, given nNull")]
    [DataRow("KN/K401", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size", "13|size=8.25",
        DisplayName = "early-bound, StdFont.Size = V, given nNothing")]
    [DataRow("KN/K402", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & " + "fnt.Size",
        "13|size=8.25", DisplayName = "early-bound, StdFont.Size = V, given nWidget (project class)")]
    [DataRow("KN/K403", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "13|size=8.25",
        DisplayName = "early-bound, StdFont.Size = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K405", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = 12 ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Size = rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|size=\" & fnt.Size", "0|size=12",
        DisplayName = "early-bound, StdFont.Size = V, given nVarRight")]
    [DataRow("KN/K406", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|name=\" & fnt.Name", "0|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given n5")]
    [DataRow("KN/K407", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "0|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given nStr")]
    [DataRow("KN/K408", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "0|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given nEmpty")]
    [DataRow("KN/K409", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "13|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given nNull")]
    [DataRow("KN/K410", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "13|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given nNothing")]
    [DataRow("KN/K411", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear "
        + ";; Probe = r1 & \"|name=\" & fnt.Name", "13|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given nWidget (project class)")]
    [DataRow("KN/K412", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "13|name=MS Sans Serif", DisplayName = "CallByName, StdFont.Name = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K413", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, rt ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "0|name=Arial", DisplayName = "CallByName, StdFont.Name = V, given nRight")]
    [DataRow("KN/K414", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; CallByName fnt, \"Name\", VbLet, rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|name=\" & fnt.Name", "0|name=Arial", DisplayName = "CallByName, StdFont.Name = V, given nVarRight")]
    [DataRow("KN/K415", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" & " + "fnt.Name",
        "0|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given n5")]
    [DataRow("KN/K416", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" " + "& fnt.Name",
        "0|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given nStr")]
    [DataRow("KN/K417", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" " + "& fnt.Name",
        "0|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given nEmpty")]
    [DataRow("KN/K418", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" " + "& fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given nNull")]
    [DataRow("KN/K419", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|" + "name=\" & fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given nNothing")]
    [DataRow("KN/K420", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|" + "name=\" & fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given nWidget (project class)")]
    [DataRow("KN/K421", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" & " + "fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "late-bound, StdFont.Name = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K423", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" & " + "fnt.Name",
        "0|name=Arial", DisplayName = "late-bound, StdFont.Name = V, given nVarRight")]
    [DataRow("KN/K424", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" & " + "fnt.Name",
        "0|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given n5")]
    [DataRow("KN/K425", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" " + "& fnt.Name",
        "0|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given nStr")]
    [DataRow("KN/K426", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" " + "& fnt.Name",
        "0|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given nEmpty")]
    [DataRow("KN/K427", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" " + "& fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given nNull")]
    [DataRow("KN/K428", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|" + "name=\" & fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given nNothing")]
    [DataRow("KN/K429", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|" + "name=\" & fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given nWidget (project class)")]
    [DataRow("KN/K430", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" & " + "fnt.Name",
        "13|name=MS Sans Serif", DisplayName = "early-bound, StdFont.Name = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K432", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = \"Arial\" ;; Dim rv As Variant: If IsObject(rt) "
        + "Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; "
        + "On Error Resume Next ;; fnt.Name = rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|name=\" & " + "fnt.Name",
        "0|name=Arial", DisplayName = "early-bound, StdFont.Name = V, given nVarRight")]
    [DataRow("KN/K433", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|bold=\" & fnt.Bold",
        "0|bold=True", DisplayName = "CallByName, StdFont.Bold = V, given n5")]
    [DataRow("KN/K434", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 "
        + "& \"|bold=\" & fnt.Bold", "13|bold=False", DisplayName = "CallByName, StdFont.Bold = V, given nStr")]
    [DataRow("KN/K435", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 "
        + "& \"|bold=\" & fnt.Bold", "0|bold=False", DisplayName = "CallByName, StdFont.Bold = V, given nEmpty")]
    [DataRow("KN/K436", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 "
        + "& \"|bold=\" & fnt.Bold", "13|bold=False", DisplayName = "CallByName, StdFont.Bold = V, given nNull")]
    [DataRow("KN/K437", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = "
        + "r1 & \"|bold=\" & fnt.Bold", "13|bold=False", DisplayName = "CallByName, StdFont.Bold = V, given nNothing")]
    [DataRow("KN/K438", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|bold=\" & fnt.Bold", "13|bold=False", DisplayName = "CallByName, StdFont.Bold = V, given nWidget (project class)")]
    [DataRow("KN/K439", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|bold=\" & fnt.Bold",
        "13|bold=False", DisplayName = "CallByName, StdFont.Bold = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K440", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, rt ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|bold=\" & fnt.Bold",
        "0|bold=True", DisplayName = "CallByName, StdFont.Bold = V, given nRight")]
    [DataRow("KN/K441", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; CallByName fnt, \"Bold\", VbLet, rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & " + "\"|bold=\" & fnt.Bold",
        "0|bold=True", DisplayName = "CallByName, StdFont.Bold = V, given nVarRight")]
    [DataRow("KN/K442", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & fnt.Bold", "0|bold=True",
        DisplayName = "late-bound, StdFont.Bold = V, given n5")]
    [DataRow("KN/K443", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold", "13|bold=False",
        DisplayName = "late-bound, StdFont.Bold = V, given nStr")]
    [DataRow("KN/K444", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold", "0|bold=False",
        DisplayName = "late-bound, StdFont.Bold = V, given nEmpty")]
    [DataRow("KN/K445", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & fnt.Bold", "13|bold=False",
        DisplayName = "late-bound, StdFont.Bold = V, given nNull")]
    [DataRow("KN/K446", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold", "13|bold=False",
        DisplayName = "late-bound, StdFont.Bold = V, given nNothing")]
    [DataRow("KN/K447", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold",
        "13|bold=False", DisplayName = "late-bound, StdFont.Bold = V, given nWidget (project class)")]
    [DataRow("KN/K448", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & fnt.Bold", "13|bold=False",
        DisplayName = "late-bound, StdFont.Bold = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K449", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = rt ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & fnt.Bold", "0|bold=True",
        DisplayName = "late-bound, StdFont.Bold = V, given nRight")]
    [DataRow("KN/K450", "Dim fnt As Object: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then Set "
        + "rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error "
        + "Resume Next ;; fnt.Bold = rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & fnt.Bold", "0|bold=True",
        DisplayName = "late-bound, StdFont.Bold = V, given nVarRight")]
    [DataRow("KN/K451", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold", "0|bold=True",
        DisplayName = "early-bound, StdFont.Bold = V, given n5")]
    [DataRow("KN/K452", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold",
        "13|bold=False", DisplayName = "early-bound, StdFont.Bold = V, given nStr")]
    [DataRow("KN/K453", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold",
        "0|bold=False", DisplayName = "early-bound, StdFont.Bold = V, given nEmpty")]
    [DataRow("KN/K454", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold",
        "13|bold=False", DisplayName = "early-bound, StdFont.Bold = V, given nNull")]
    [DataRow("KN/K455", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" " + "& fnt.Bold",
        "13|bold=False", DisplayName = "early-bound, StdFont.Bold = V, given nNothing")]
    [DataRow("KN/K456", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|" + "bold=\" & fnt.Bold",
        "13|bold=False", DisplayName = "early-bound, StdFont.Bold = V, given nWidget (project class)")]
    [DataRow("KN/K457", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold",
        "13|bold=False", DisplayName = "early-bound, StdFont.Bold = V, given nOtherCom (Dictionary)")]
    [DataRow("KN/K459", "Dim fnt As StdFont: Set fnt = New StdFont ;; Dim rt As Variant: rt = True ;; Dim rv As Variant: If IsObject(rt) Then "
        + "Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On "
        + "Error Resume Next ;; fnt.Bold = rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|bold=\" & " + "fnt.Bold", "0|bold=True",
        DisplayName = "early-bound, StdFont.Bold = V, given nVarRight")]
    public async Task CallByNameClassCheck_StdFontRows(string id, string body, string expected)
        => await AssertRowAsync(UnpinnedOracleRowsTests.CallByNameClassCheck, id, body, expected, Stdole);

    // ====================================================================================================
    // s82-record-io: a record read from a file
    // ====================================================================================================

    // oracle\s82-record-io\xl-grid.txt, group DateMisalignedGet: two Doubles written, a Date read from the fourth byte.
    // The module is S82DateOps and RecordFileBytesTests' Dump (a byte at a time). Normalised as S82UnrepresentableDate ("amp"/"cstr" ok or err, no
    // "print"), with the grid's "dump" first and its "put" last; the oracle wrote "put" to a second file, here the same file is emptied
    // (Open For Output, Close) and written again.
    private static readonly Template S82DateMisalignedGet = new(Program: UnpinnedOracleRowsTests.S82DateOps + """
    Private Function Dump(ByVal Path As String) As String
        Dim F As Integer, B As Byte, I As Long, S As String
        F = FreeFile
        Open Path For Binary Access Read As #F
        For I = 1 To LOF(F)
            Get #F, I, B
            S = S & Right$("0" & Hex$(B), 2)
        Next
        Close #F
        Dump = S
    End Function
    Public Sub Main()
        Dim X As TD, Y As TT
        Open "{FILE}" For Binary As #1
    {BODY}
        Close #1
        Out "dump " & Dump("{FILE}")
        DateOps Y
        Open "{FILE}" For Output As #1
        Close #1
        Open "{FILE}" For Binary As #1
        Put #1, 1, Y
        Close #1
        Out "put " & Dump("{FILE}")
        Debug.Print acc
    End Sub
    """, Classes: []);

    [TestMethod]
    [TestCategory("MS-VBAL 5.4.5.12 Get")]
    [DataRow("s82-record-io/DateMisalignedGet", "X.D = 12345.5 ;; Put #1, 1, X ;; Put #1, , X ;; Get #1, 4, Y",
        "dump 00000000C01CC84000000000C01CC840|amp ok|cstr ok|cdbl 1.37466470732196E-312|copy 1.37466470732196E-312|vt 7|year " + "1899|fmt 1899-12-30" +
        "|isdate True|plus 1|cmp False|typename Date|put 00C01CC840000000",
        DisplayName = "a Date read from the middle of two Doubles is the eight bytes it read, a day")]
    public async Task S82DateMisalignedGet_Rows(string id, string body, string expected) => await AssertRowAsync(S82DateMisalignedGet, id, body, expected);

    // NOT a "can't tell" row, so not written as a DataRow: s95-array-records R24's third line differs by reading (oracle-rows-compared.md). If a pin
    // is wanted
    // once it is fixed, the program is (file rows, Random Len = 64, the file first holding the 13 bytes 01000300000001000000070809):
    //   gi = 3 : Get #1, 2, gi : gi = 6 : Put #1, , gi : Close #1 : FileLen = 66 in Excel (the Put is record 2, at byte 64), Loc 3, Seek 4.

}
