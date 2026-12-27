using System.IO.Enumeration;

namespace RDCore.Runtime.Execution.Files;

// the * and ? of a file mask, matched as Excel was recorded to match them. There are no 8.3 short names to match as well.
internal static class FileMask
{
    private static readonly char[] Separators = ['\\', '/'];

    // translated as Windows translates a mask (a ? before a dot may stand for nothing), once for all the names asked, whatever their case.
    public static Func<string, bool> Of(string mask)
    {
        var expression = FileSystemName.TranslateWin32Expression(mask);
        return name => FileSystemName.MatchesWin32Expression(expression, name, ignoreCase: true);
    }

    // the mask of a path, given the name a path function made of its last part: one with a dot at its end is taken from the text, Windows drops the dot.
    public static string AsWritten(string path, string name)
    {
        var last = LastPart(path);
        return HasDotAtEnd(last) ? last : name;
    }

    // a path without the dot at the end of its last part.
    public static string WithoutDotAtEnd(string path) => HasDotAtEnd(LastPart(path)) ? path.TrimEnd('.') : path;

    // . and .. are names of their own, and end in no dot to drop.
    private static bool HasDotAtEnd(string name) => name.EndsWith('.') && name.AsSpan().ContainsAnyExcept('.');

    // what follows the last separator, or a drive's colon.
    private static string LastPart(string path) => path[Math.Max(path is [_, ':', ..] ? 2 : 0, path.LastIndexOfAny(Separators) + 1)..];
}
