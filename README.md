# is_documents_module

intersyntactic's documents module: what a document holds, as Dart types, and
pure-Dart readers that turn a file's bytes into one. It starts with a Word
document's text, so an agent asked to read the incoming reports is given
their words, not their XML.

It is not a driver. Reading a file is an effect: a tool describes it, the
airlock decides and records it, and the file driver hands back bytes.
Turning those bytes into a document touches nothing, so it is here, in pure
Dart, and starts no process: it runs on every Flutter target
([#1069](https://github.com/enspyrco/intersyntactic/issues/1069),
[#466](https://github.com/enspyrco/intersyntactic/issues/466)).

```dart
import 'package:is_documents_module/is_documents_module.dart';

final report = WordDocument.read(bytes); // throws FormatException, saying why
print(report.text);
print(report.part(DocumentPartHandle.parse('c1')!)); // the comment its text calls c1
```

## Types

- `HasText`: a document whose words can be read as one string. Open, not
  sealed, so a format in another package can implement it; a module that
  reads prose accepts `HasText`, not a file format.
- `WordDocument implements HasText`: a `.docx`, read with
  `WordDocument.read(bytes)`. `part(handle)` gives back one part its text
  leaves a hole for, as a `DocumentPart`, or null when the text gave out no
  such handle.

## What a Word document's text is

The document as a person reading it sees it now, in light Markdown:

| In the document | In the text |
| --- | --- |
| A word Word split into several runs | the word, joined |
| A heading (by style name, outline level, or a style it is based on) | `#`, `##`, … |
| A numbered or bulleted paragraph | its label as Word shows it, `3.2`, `(ii)`, `-`, indented by level |
| A heading numbered through its style | `# 3. Findings` |
| A table | `\|` between cells, first row the header |
| A one-column table (a box drawn round paragraphs) | the paragraphs |
| A text box | its paragraphs, once, after the paragraph it sits in |
| A footnote or endnote | `[^1]` where it is referenced, `[^1]: …` after the body, numbered 1, 2, … in the order the body first refers to them; endnotes `[^e1]` |
| A field (page number, date, cross-reference) | the result Word shows |
| A comment | `[comment c1 by Priya Raman]` where its balloon is anchored |
| A tracked insertion not yet accepted | `[inserted i1 by Marcus Bell: approved]` |
| A tracked deletion not yet accepted | `[deleted d1 by Marcus Bell]` |
| An equation | `[equation eq1]` |
| An image, including one in a drawing canvas or group, one in VML, and an embedded object's preview picture | `[image im1: <its alt text>]`, or `[image im1]` with none |
| A chart | `[chart ch1]` |
| Any of those, or a header or footer | one line at the top: `[Also in this document: 1 header, 1 comment, …]` |

A part whose content isn't in the text leaves a hole that names it, so a
reader knows something is there rather than reading past a gap. Each is
numbered by kind in reading order (`c1`, `c2`, `d1`), as a handle for a
tool that reads that part. A handle is a `DocumentPartHandle` from
[is_document_part_vocabulary](https://pub.dev/packages/is_document_part_vocabulary),
which fixes its spelling.

## One part, by its handle

`part(handle)` reads the part back from the same reading that gave the
text its handles, so `c1` names the same comment in both; nothing counts
twice. What each kind gives:

| Part | What `part` gives |
| --- | --- |
| A comment | author, initials, its words, the text it is anchored to (none for a comment on a point), the time (Word's UTC one when it kept one, else its time with no zone), whether it is done, and the comment it replies to. A reply is a comment of its own, with its own handle |
| A tracked insertion or deletion | author, time, the text put in or taken out |
| An equation | the `m:oMath` element as stored |
| An embedded image | its bytes unconverted, its media type from `[Content_Types].xml`, alt text and title |
| A linked image | where it is, with no bytes |
| A chart | its chart part's XML, which holds the type, title, and the series' cached values |

Null too when the file lacks what the part is made from, such as an image
whose relationship points at no part.

Left out entirely: hidden text, field instructions, a table of contents (it
only repeats the headings), formatting, and the fallback copy Word stores of
anything new (`mc:AlternateContent`).

The parts are found as Office finds them, through the package's
relationships, not by fixed names. A part that unzips to more than 64 MiB is
refused, so a small file can't unzip into gigabytes.

`WordDocument.read` throws a `FormatException` when the bytes are not a
`.docx`: not a zip, a password-protected document or an old binary `.doc`
(both start the same way), or a zip with no document body.

## Reading a long text in windows

`TextWindow.of(whole, offset:, maxChars:)` is part of a text, so a tool can
hand a model a long document a piece at a time. A window that stops short of
the end is cut after a line break when there is one in its second half, and
never between the two halves of a surrogate pair. Offsets count UTF-16 code
units, as a Dart `String` does, so an offset the model is told is one it can
pass back unchanged.

The tools that read a SharePoint or OneDrive folder through Microsoft Graph
are in [is_share_point_module](https://github.com/intersyntactic/share_point_module).

## Trying it on a file

```sh
dart run is_documents_module:word_text report.docx
```

## Tests

`dart test` builds small `.docx` files in the test, one per trap, and reads
documents written by pandoc and by macOS's `textutil` as referees. Those two
are never runtime dependencies, and their tests skip where they are not
installed.
