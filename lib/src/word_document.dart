import 'package:is_document_part_vocabulary/is_document_part_vocabulary.dart';

import 'has_text.dart';
import 'word_numbering.dart';
import 'word_package.dart';
import 'word_part_reader.dart';
import 'word_styles.dart';
import 'word_text.dart';

/// A Word document (`.docx`), read for its words, and for each part the
/// words leave a hole for, by that hole's handle.
final class WordDocument implements HasText {
  WordDocument._(this.text, this._parts);

  /// Reads [bytes] as a `.docx`, or throws a [FormatException] saying why it
  /// can't: not a zip, a password-protected or old `.doc` file, or no
  /// document body.
  factory WordDocument.read(List<int> bytes) {
    final parts = openWordParts(bytes);
    final reader = WordText(
      styles: WordStyles.parse(parts.styles),
      numbering: WordNumbering.parse(parts.numbering),
      commentAuthors: WordText.authorsOf(parts.comments),
    );
    final body = reader.body(parts.body, parts.mainName);
    final notes = [
      if ((parts.footnotes, parts.footnotesName) case (
        final notes?,
        final name?,
      ))
        reader.notes(notes, WordNote.footnote, name),
      if ((parts.endnotes, parts.endnotesName) case (final notes?, final name?))
        reader.notes(notes, WordNote.endnote, name),
    ];
    // Read last, since the notes can hold parts of their own.
    final sections = [?reader.alsoInDocument, body, ...notes];
    return WordDocument._(
      sections.where((s) => s.isNotEmpty).join('\n\n'),
      WordPartReader(parts, reader.found),
    );
  }

  /// The document as it reads now, in light Markdown (see [WordText]):
  /// what a model is given in place of the file.
  @override
  final String text;

  final WordPartReader _parts;

  /// The part [text] names by [handle], such as `c1` or `im2`, or null
  /// when [text] gives no such handle or the file lacks what the part is
  /// made from. The handles are the ones [text] gives, from the same
  /// reading, so a handle names the same part in both.
  DocumentPart? part(DocumentPartHandle handle) => _parts.part(handle);
}
