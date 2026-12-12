using RDCore.External.Native;
using RDCore.External.Protocol;
using System.Globalization;

namespace RDCore.Tests.External;

/// <summary>
/// The external host's side of a <c>Declare</c>: a call arrives described - which function, and how each argument is passed - and what comes back is what it
/// returned and what it left in the arguments that are variables. These call the C library of the platform they run on.
/// </summary>
[TestClass]
[TestCategory("External host")]
public sealed class NativeCallServiceTests
{
    // a function every platform has, under the name of its own C library.
    private static string CLibrary => OperatingSystem.IsWindows() ? "msvcrt" : OperatingSystem.IsMacOS() ? "libc.dylib" : "libc.so.6";

    private static NativeArgument Pass(NativeSlot slot, object? value, bool byReference = false, bool writesBack = false)
        => new() { Slot = slot, ByReference = byReference, Value = ExternalValues.ToWire(value, _ => 0), WritesBack = writesBack };

    [TestMethod]
    public void AStringByValue_IsPassedAsAnAnsiCopy_AndWhatTheFunctionReturnsIsItsNumber()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);

        var result = service.Call(new NativeCallParams
        {
            Library = CLibrary, EntryPoint = "strlen", Returns = NativeSlot.Pointer, Arguments = [Pass(NativeSlot.AnsiBuffer, "quack")], AnsiCodePage = 1252,
        });

        Assert.AreEqual(NativeLookup.Found, result.Lookup);
        Assert.AreEqual(5L, ExternalValues.FromWire(result.Returned, _ => new object()));
    }

    [TestMethod]
    public void ABufferTheFunctionWritesInto_IsWhatItLeft_TheLengthItWas()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);

        // strcpy(destination, source): the function writes "duck" and its terminator over the first five of the destination's eight characters.
        var result = service.Call(new NativeCallParams
        {
            Library = CLibrary, EntryPoint = "strcpy", Returns = NativeSlot.Pointer,
            Arguments = [Pass(NativeSlot.AnsiBuffer, "........", writesBack: true), Pass(NativeSlot.AnsiBuffer, "duck")],
            AnsiCodePage = 1252,
        });

        Assert.AreEqual("duck\0...", ExternalValues.FromWire(result.Written[0], _ => new object()));
        Assert.AreEqual(ExternalValueKind.Empty, result.Written[1].Kind, "an argument that does not write back says nothing");
    }

    [TestMethod]
    public void ANumberByReference_IsTheNumberTheFunctionLeftAtItsAddress()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);

        // time(&seconds): the function writes the time at the address it is given, and returns it.
        var result = service.Call(new NativeCallParams
        {
            Library = CLibrary, EntryPoint = OperatingSystem.IsWindows() ? "_time64" : "time", Returns = NativeSlot.Int64,
            Arguments = [Pass(NativeSlot.Int64, 0L, byReference: true, writesBack: true)],
            AnsiCodePage = 1252,
        });

        var written = Convert.ToInt64(ExternalValues.FromWire(result.Written[0], _ => new object()), CultureInfo.InvariantCulture);
        Assert.IsGreaterThan(1_700_000_000L, written);
        Assert.AreEqual(written, ExternalValues.FromWire(result.Returned, _ => new object()));
    }

    [TestMethod]
    public void APlaceInAnEarlierArgumentsRecord_IsAnAddressInItsBlock_SoTheFunctionCopiesWithinTheOneRecord()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);
        var quad = new NativeRecord
        {
            Size = 16,
            Fields = [.. Enumerable.Range(0, 4).Select(index => new NativeField { Offset = index * 4, Slot = NativeSlot.Int32 })],
            Values = ExternalValues.ToWire(new object?[] { 1, 2, 3, 4 }, _ => 0),
        };

        // memmove(&r.B, &r.A, 12): the two places overlap in the one record, and the copy shifts it by one field.
        var result = service.Call(new NativeCallParams
        {
            Library = CLibrary, EntryPoint = "memmove", Returns = NativeSlot.Pointer,
            Arguments =
            [
                new() { Slot = NativeSlot.Record, ByReference = true, Record = quad, Offset = 4, WritesBack = true },
                new() { Slot = NativeSlot.Record, ByReference = true, RecordOf = 0 },
                Pass(NativeSlot.Pointer, 12L),
            ],
            AnsiCodePage = 1252,
        });

        Assert.AreEqual(NativeLookup.Found, result.Lookup);
        var fields = (object?[])ExternalValues.FromWire(result.Written[0], _ => new object())!;
        CollectionAssert.AreEqual(new[] { 1L, 1L, 2L, 3L }, fields.Select(field => Convert.ToInt64(field, CultureInfo.InvariantCulture)).ToArray());
    }

    // a record of 16 bytes: a Long that crosses as a value at 0, the run, and another at 12.
    private static NativeRecord BetweenTwoLongs(NativeField run, byte[] bytes) => new()
    {
        Size = 16,
        Fields = [new NativeField { Offset = 0, Slot = NativeSlot.Int32 }, run, new NativeField { Offset = 12, Slot = NativeSlot.Int32 }],
        Values = ExternalValues.ToWire(new object?[] { 7, 9 }, _ => 0) with { Bytes = bytes },
    };

    // memmove(&r + destination, &r + source, count), the record the first argument.
    private static NativeCallParams MoveWithin(NativeRecord record, int destination, int source, long count) => new()
    {
        Library = CLibrary, EntryPoint = "memmove", Returns = NativeSlot.Pointer,
        Arguments =
        [
            new() { Slot = NativeSlot.Record, ByReference = true, Record = record, Offset = destination, WritesBack = true },
            new() { Slot = NativeSlot.Record, ByReference = true, RecordOf = 0, Offset = source },
            Pass(NativeSlot.Pointer, count),
        ],
        AnsiCodePage = 1252,
    };

    [TestMethod]
    public void ARunThatCrossesAsItsMemory_IsCopiedInAtItsOffset_BesideTheValues_AndBackOutAsTheFunctionLeftIt()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);
        var run = new NativeField { Offset = 4, Slot = NativeSlot.Int16, Count = 4, Stride = 2, AsBytes = true };

        // the function copies the first Long over the first two Integers of the run.
        var result = service.Call(MoveWithin(BetweenTwoLongs(run, [1, 0, 2, 0, 3, 0, 4, 0]), 4, 0, 4));

        Assert.AreEqual(NativeLookup.Found, result.Lookup);
        var values = (object?[])ExternalValues.FromWire(result.Written[0], _ => new object())!;
        CollectionAssert.AreEqual(new[] { 7L, 9L }, values.Select(value => Convert.ToInt64(value, CultureInfo.InvariantCulture)).ToArray(),
            "the fields that cross as values");
        CollectionAssert.AreEqual(new byte[] { 7, 0, 0, 0, 3, 0, 4, 0 }, result.Written[0].Bytes,
            "the run: the Long's bytes, then the Integers it did not reach");
    }

    // each run is refused for one reason only; the call would copy nothing (a count of 0) if it were made.
    [TestMethod]
    [DataRow(NativeSlot.Pointer, 1, 8, 8, DisplayName = "a run of pointers, whose width is the platform's")]
    [DataRow(NativeSlot.Int16, 2, 4, 8, DisplayName = "numbers spaced apart")]
    [DataRow(NativeSlot.Int16, 4, 2, 6, DisplayName = "fewer bytes than the run")]
    [DataRow(NativeSlot.Int16, 8, 2, 16, DisplayName = "a run past the end of the record")]
    public void ARunThatCannotCrossAsItsMemory_IsNotPassed(NativeSlot slot, int count, int stride, int bytes)
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);
        var run = new NativeField { Offset = 4, Slot = slot, Count = count, Stride = stride, AsBytes = true };

        Assert.AreEqual(NativeLookup.Unsupported, service.Call(MoveWithin(BetweenTwoLongs(run, new byte[bytes]), 0, 0, 0)).Lookup);
    }

    [TestMethod]
    public void ALibraryThatIsNotThere_AndAFunctionItDoesNotExport_AreToldApart()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);

        Assert.AreEqual(NativeLookup.NoLibrary, service.Call(new NativeCallParams { Library = "no-such-library-quack", EntryPoint = "quack" }).Lookup);
        Assert.AreEqual(NativeLookup.NoEntryPoint, service.Call(new NativeCallParams { Library = CLibrary, EntryPoint = "no_such_function_quack" }).Lookup);
    }

    [TestMethod]
    public void OnAPlatformWithNoBstrs_AByRefString_CannotBePassed_AndNoOrdinalIsFound()
    {
        var service = new NativeCallService(UnsupportedNativePlatform.Instance);

        var byReference = service.Call(new NativeCallParams
        {
            Library = CLibrary, EntryPoint = "strlen", Returns = NativeSlot.Pointer, Arguments = [Pass(NativeSlot.AnsiBstr, "quack", byReference: true)],
        });
        var ordinal = service.Call(new NativeCallParams { Library = CLibrary, EntryPoint = "#1" });

        Assert.AreEqual(NativeLookup.Unsupported, byReference.Lookup);
        Assert.AreEqual(NativeLookup.NoEntryPoint, ordinal.Lookup);
    }
}
