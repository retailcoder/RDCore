# 6.6 Clipboard Object

> [!NOTE]
> This section is RD-VBAL's own. MS-VBAL has no section for the libraries of Visual Basic 6.0 or RDForms.

`Clipboard` is the system's clipboard, whose text a program reads and writes. It is one object of the session.

|Project|`Clipboard`|
|---|---|
|Visual Basic 6.0|The `VB` library's object, also named `VB.Clipboard` and `VB.Global.Clipboard`. Its class is `VB.Clipboard`.|
|RD-VBA, with an RDForms form or a reference to `RDForms`|The `RDForms` library's function `RDForms.Globals.Clipboard`. Its class is `RDForms.DataObject`.|
|Any other RD-VBA project|None: the name is the project's to use.|

## Members

|Member|Effect|
|---|---|
|`SetText Text, [Format]`|Puts the text on the clipboard, in place of all it holds. The text ends at its first `Chr$(0)`.|
|`GetText([Format])`|A `String`: the text, or `""` when the clipboard holds none.|
|`GetFormat(Format)`|A `Boolean`: whether the clipboard holds that kind of data. An empty text is a text.|
|`Clear`|Empties the clipboard.|

Text is Unicode, and its line ends are kept as they are: text copied from a Linux program often has `vbLf` alone.

`Format` is one of `VBRUN`'s `ClipBoardConstants`. It is converted to `Integer` first, so `"1"` is `vbCFText`, `"bad"` raises `13` and `32768` raises `6`.

|`Format`|`GetText`, `SetText`|`GetFormat`|
|---|---|---|
|`vbCFText` (`1`)|The text.|Whether there is a text.|
|A number that is not a kind of text|Error `460` ([VBR00460](../diagnostics/vbr00460.md)). `SetText` changes nothing.|`False` for a number that is not a kind of data.|
|`Null`|Error `13`.|Error `94`.|

> [!NOTE]
> **Not implemented.** `GetData`, `SetData`, `vbCFRTF` and `vbCFLink` raise error `438`, and so does `GetFormat` with the kinds of pictures and files. In
> RDForms, a `String` as the format, `PutInClipboard`, `GetFromClipboard` and `StartDrag` raise it too.

**RD-VBA differs from VB6:** `SetText` also removes the picture, the files or the rich text the clipboard holds.

## Where the clipboard is

RDForms reads and writes the clipboard, with or without a form.

|Where the program runs|The clipboard|
|---|---|
|On a desktop|The system's.|
|With `--unattended`, or with headless windows|One in memory. The person's clipboard is neither read nor changed.|
|With no RDForms (a built program with no form, `Forms:VB` set to `Off`), or where its windows cannot be started|Error `429`.|

Once the program has ended, Windows keeps the text. On Linux, the text stays only if the desktop has a clipboard manager that keeps it.

## Waiting for another program

A call returns once the clipboard has answered, and waits two seconds at most. Error `521` ([VBR00521](../diagnostics/vbr00521.md)) says that another
program holds the clipboard, or did not answer in time. The program can wait and try again.

On Linux, the answer comes with the windows' other messages. A form's events that the user causes during the wait are raised after the call, in their order.
What their handlers assign to an argument, such as `KeyAscii` or `Cancel`, then has no effect.

## Implementation

|Type or member|Role|
|---|---|
|`ClipboardCallProvider`|Answers `Clipboard` and the members of its object.|
|`IFormHost.ClipboardHasText`, `GetClipboardText`, `SetClipboardText`|Read and write the clipboard, which RDForms does.|
