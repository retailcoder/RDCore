using System.IO.Abstractions;
using System.IO.Enumeration;

namespace RDCore.Runtime.Execution.Files;

// a path's last part as the file functions read it: its * and ?, matched as Excel was recorded to match them, and a dot or a space at its end, which
// Windows' path functions rewrite, so that it is read from the text. There are no 8.3 short names to match as well.
internal static class FileMask
{
    private static readonly char[] Separators = ['\\', '/'];

    // translated as Windows translates a mask (a ? before a dot may stand for nothing), once for all the names asked, whatever their case.
    public static Func<string, bool> Of(string mask)
    {
        var expression = FileSystemName.TranslateWin32Expression(mask);
        return name => FileSystemName.MatchesWin32Expression(expression, name, ignoreCase: true);
    }

    // the mask of a path's last part, given the name a path function made of it. One that ends in a dot is taken from the text: with no wildcard, the entry
    // of exactly that name (Linux and macOS keep one), else one dot less; with a wildcard, one dot less where a dot comes before it (*.txt. is *.txt, *. stays).
    public static string Read(IFileSystem files, string? directory, string path, string name)
    {
        var written = LastPart(path);
        if (!written.EndsWith('.') || NamesNothing(path))
        {
            return name;
        }

        var drops = written.AsSpan().IndexOfAny('*', '?') >= 0 ? written.AsSpan(0, written.Length - 1).Contains('.') : !Exists(files, directory, written);
        return drops ? written[..^1] : written;
    }

    // a name without the dots at its end, as Windows' path functions leave it; dots alone are kept, being no mask otherwise.
    public static string WithoutDotAtEnd(string name) => name.AsSpan().ContainsAnyExcept('.') ? name.TrimEnd('.') : name;

    // whether a directory has an entry of exactly this name, whatever its case.
    public static bool Exists(IFileSystem files, string? directory, string name)
        => directory is not null && files.Directory.Exists(directory)
            && files.Directory.EnumerateFileSystemEntries(directory).Any(entry => string.Equals(files.Path.GetFileName(entry), name, StringComparison.OrdinalIgnoreCase));

    // what follows the last separator, or a drive's colon.
    public static string LastPart(string path) => path[Math.Max(path is [_, ':', ..] ? 2 : 0, path.LastIndexOfAny(Separators) + 1)..];

    // whether a path's last part is empty, or of dots and spaces alone: it names no file to delete (recorded in Excel). Asked of the text as written, for
    // Windows' path functions take such a part away, leaving the folder before it.
    public static bool NamesNothing(string path) => !LastPart(path).AsSpan().ContainsAnyExcept('.', ' ');
}
