using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.Source;
using System.Text.RegularExpressions;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>What a part of a file is.</summary>
internal enum TextRegion
{
    Code,
    Attribute,
    Directive,
    Designer,
}

/// <summary>
/// A declaration a written name means: its address, and where it is written, which tells it from another of the same address. No file for one that is written
/// nowhere in the program.
/// </summary>
internal readonly record struct NameMeaning(string Key, int File, int Offset);

/// <summary>
/// An identifier as the text has it, outside of comments and strings, and what the compiler's facts say it means.
/// </summary>
internal sealed class WrittenName(int file, int start, int length, string name, TextRegion region)
{
    public int File { get; } = file;

    public int Start { get; } = start;

    public int Length { get; } = length;

    public int End => Start + Length;

    /// <summary>The identifier, without its brackets.</summary>
    public string Name { get; } = name;

    public TextRegion Region { get; } = region;

    /// <summary>The word right before it, when nothing but spaces is between them.</summary>
    public string PreviousWord { get; init; } = string.Empty;

    /// <summary>The character before it that is no space.</summary>
    public char Before { get; init; }

    /// <summary>The two characters after it and its type character that are no space.</summary>
    public string After { get; init; } = string.Empty;

    /// <summary>Whether it is an operand of a jump: <c>GoTo</c>, <c>GoSub</c> or <c>Resume</c>.</summary>
    public bool IsJump { get; init; }

    public HashSet<NameMeaning> Meanings { get; } = [];

    /// <summary>Whether a declaration writes it.</summary>
    public bool IsDeclaration { get; set; }

    /// <summary>Whether it is in a branch of an <c>#If</c> that is excluded.</summary>
    public bool IsDead { get; set; }

    /// <summary>What the member is accessed on, when only the run says what it is.</summary>
    public string? LateReceiver { get; set; }

    public ExpressionNode? LateObject { get; set; }

    /// <summary>The procedure, or the module, that the late access is in.</summary>
    public Uri? LateScope { get; set; }
}

/// <summary>
/// The identifiers of a text. It is read character by character, and not from a syntax tree: a name that no node has is among them.
/// </summary>
internal sealed partial class WrittenText
{
    private readonly List<int> _lines = [0];
    private readonly List<WrittenName> _names = [];
    private readonly Dictionary<int, WrittenName> _byStart = [];

    public WrittenText(int file, string source)
    {
        File = file;
        Source = source;
        for (var at = 0; at < source.Length; at++)
        {
            if (source[at] == '\n' || (source[at] == '\r' && (at + 1 == source.Length || source[at + 1] != '\n')))
            {
                _lines.Add(at + 1);
            }
        }

        Read();
    }

    public int File { get; }

    public string Source { get; }

    public IReadOnlyList<WrittenName> Names => _names;

    public int OffsetOf(SourcePosition position)
        => position.Line < 0 || position.Line >= _lines.Count ? -1 : Math.Min(_lines[position.Line] + position.Character, Source.Length);

    public SourcePosition PositionOf(int offset)
    {
        var line = _lines.BinarySearch(offset);
        line = line < 0 ? ~line - 1 : line;
        return new SourcePosition(line, offset - _lines[line]);
    }

    /// <summary>The name that starts there, whether or not its bracket is counted.</summary>
    public WrittenName? At(int offset) => _byStart.GetValueOrDefault(offset);

    public WrittenName? At(SourcePosition position) => At(OffsetOf(position));

    /// <summary>The names from one offset to another.</summary>
    public IEnumerable<WrittenName> Within(int start, int end)
    {
        var (low, high) = (0, _names.Count);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (_names[middle].Start < start)
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        for (; low < _names.Count && _names[low].End <= end; low++)
        {
            yield return _names[low];
        }
    }

    public IEnumerable<WrittenName> Within(SourceRange range) => Within(OffsetOf(range.Start), OffsetOf(range.End));

    public string LineAt(int offset)
    {
        var line = PositionOf(offset).Line;
        var end = line + 1 < _lines.Count ? _lines[line + 1] : Source.Length;
        return Source[_lines[line]..end].Trim();
    }

    [GeneratedRegex(@"\G#\s*(\d{1,4}[/\-:]\d[^#\r\n]*|\d{1,2}(:\d{2})*\s*[AP]M\s*)#", RegexOptions.IgnoreCase)]
    private static partial Regex DateLiteral { get; }

    [GeneratedRegex(@"\G&(H[0-9A-F]+|O?[0-7]+)(?![0-9A-Z_])", RegexOptions.IgnoreCase)]
    private static partial Regex RadixLiteral { get; }

    [GeneratedRegex(@"\G\s*#\s*(If|ElseIf|Else|End|Const)\b", RegexOptions.IgnoreCase)]
    private static partial Regex DirectiveLine { get; }

    [GeneratedRegex(@"\G\s*Attribute\s", RegexOptions.IgnoreCase)]
    private static partial Regex AttributeLine { get; }

    [GeneratedRegex(@"\G\s*VERSION\s", RegexOptions.IgnoreCase)]
    private static partial Regex HeaderLine { get; }

    private static bool Begins(char character) => char.IsLetter(character);

    private static bool Continues(char character) => char.IsLetterOrDigit(character) || character == '_';

    // whether the underscore there continues the line: it follows a space, and only spaces follow it.
    private bool ContinuesLine(int at)
    {
        if (Source[at] != '_' || at == 0 || (Source[at - 1] != ' ' && Source[at - 1] != '\t'))
        {
            return false;
        }

        for (at++; at < Source.Length && (Source[at] == ' ' || Source[at] == '\t'); at++)
        {
        }

        return at == Source.Length || Source[at] == '\r' || Source[at] == '\n';
    }

    private void Read()
    {
        var region = HeaderLine.IsMatch(Source, 0) ? TextRegion.Designer : TextRegion.Code;
        var inHeader = region == TextRegion.Designer;
        var (atLineStart, continued) = (true, false);
        var (before, previousWord, jumps) = ('\n', string.Empty, false);
        var at = 0;
        while (at < Source.Length)
        {
            if (atLineStart)
            {
                atLineStart = false;
                if (!continued)
                {
                    if (AttributeLine.IsMatch(Source, at))
                    {
                        (region, inHeader) = (TextRegion.Attribute, false);
                    }
                    else
                    {
                        region = inHeader ? TextRegion.Designer : DirectiveLine.IsMatch(Source, at) ? TextRegion.Directive : TextRegion.Code;
                    }

                    (before, previousWord, jumps) = ('\n', string.Empty, false);
                }

                continued = false;
            }

            var character = Source[at];
            if (character is '\r' or '\n')
            {
                at++;
                atLineStart = character == '\n' || at == Source.Length || Source[at] != '\n';
                continue;
            }

            if (character is ' ' or '\t')
            {
                at++;
                continue;
            }

            if (ContinuesLine(at))
            {
                continued = true;
                at++;
                continue;
            }

            if (character == '"')
            {
                at++;
                while (at < Source.Length && Source[at] is not ('\r' or '\n'))
                {
                    if (Source[at] == '"')
                    {
                        if (at + 1 < Source.Length && Source[at + 1] == '"')
                        {
                            at += 2;
                            continue;
                        }

                        at++;
                        break;
                    }

                    at++;
                }

                (before, previousWord) = ('"', string.Empty);
                continue;
            }

            if (character == '\'')
            {
                SkipComment(ref at);
                continue;
            }

            if (character == '#' && DateLiteral.Match(Source, at) is { Success: true } date)
            {
                at += date.Length;
                (before, previousWord) = ('#', string.Empty);
                continue;
            }

            if (character == '&' && RadixLiteral.Match(Source, at) is { Success: true } radix)
            {
                at += radix.Length;
                (before, previousWord) = ('0', string.Empty);
                continue;
            }

            if (char.IsDigit(character))
            {
                while (at < Source.Length && (char.IsLetterOrDigit(Source[at]) || Source[at] == '.'))
                {
                    at++;
                }

                (before, previousWord) = ('0', string.Empty);
                continue;
            }

            var bracketed = character == '[';
            if (bracketed || Begins(character))
            {
                var start = at;
                string name;
                if (bracketed)
                {
                    var close = Source.IndexOf(']', at);
                    var line = Source.IndexOf('\n', at);
                    if (close < 0 || (line >= 0 && close > line))
                    {
                        at++;
                        continue;
                    }

                    name = Source[(at + 1)..close];
                    at = close + 1;
                }
                else
                {
                    while (at < Source.Length && Continues(Source[at]))
                    {
                        at++;
                    }

                    name = Source[start..at];
                }

                if (!bracketed && region == TextRegion.Code && before is '\n' or ':' && name.Equals("Rem", StringComparison.OrdinalIgnoreCase))
                {
                    SkipComment(ref at);
                    continue;
                }

                var written = new WrittenName(File, start, at - start, name, region)
                {
                    PreviousWord = previousWord, Before = before, After = AfterName(at), IsJump = jumps && before is not ('.' or '!' or '('),
                };
                _names.Add(written);
                _byStart[start] = written;
                if (bracketed)
                {
                    _byStart[start + 1] = written;
                }

                jumps = (jumps && !name.Equals("Else", StringComparison.OrdinalIgnoreCase))
                    || (!bracketed && before != '.' && name.ToUpperInvariant() is "GOTO" or "GOSUB" or "RESUME");
                (before, previousWord) = ('a', name);

                // a type character is the name's.
                if (at < Source.Length && Source[at] is '%' or '&' or '^' or '!' or '#' or '@' or '$'
                    && (at + 1 == Source.Length || (!Continues(Source[at + 1]) && Source[at + 1] != '[')))
                {
                    at++;
                }

                continue;
            }

            jumps = jumps && character == ',';
            (before, previousWord) = (character, string.Empty);
            at++;
        }
    }

    // MS-VBAL §3.2.2: a comment goes on in the next line when a line of it ends with a continuation.
    private void SkipComment(ref int at)
    {
        while (at < Source.Length)
        {
            var continues = false;
            while (at < Source.Length && Source[at] is not ('\r' or '\n'))
            {
                continues = ContinuesLine(at) || (continues && Source[at] is ' ' or '\t');
                at++;
            }

            if (!continues)
            {
                return;
            }

            at += at + 1 < Source.Length && Source[at] == '\r' && Source[at + 1] == '\n' ? 2 : 1;
        }
    }

    private string AfterName(int at)
    {
        var after = string.Empty;
        for (; at < Source.Length && after.Length < 2 && Source[at] is not ('\r' or '\n'); at++)
        {
            if (Source[at] is not (' ' or '\t'))
            {
                after += Source[at];
            }
        }

        return after;
    }
}
