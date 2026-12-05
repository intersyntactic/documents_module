import 'package:is_document_part_vocabulary/is_document_part_vocabulary.dart';
import 'package:xml/xml.dart';

import 'word_numbering.dart';
import 'word_package.dart';
import 'word_styles.dart';
import 'word_text.dart';
import 'word_xml.dart';

/// The values of a Word 2012 toggle attribute, such as `w15:done`, that
/// turn it on.
const _on = {'1', 'true', 'on'};

/// The WordprocessingML elements a comment's anchored text is read from,
/// by their local names.
enum _Anchoring {
  commentRangeStart,
  commentRangeEnd,
  t,
  delText,
  p;

  static _Anchoring? parse(XmlElement e) =>
      e.isWord ? values.asNameMap()[e.name.local] : null;
}

/// Reads one part of a Word document back by the handle its text gave it,
/// from the element the text found it at.
final class WordPartReader {
  WordPartReader(this._parts, this._found);

  final WordParts _parts;
  final Map<DocumentPartHandle, FoundPart> _found;

  /// [handle]'s part, or null when the text gave out no such handle, or
  /// the package lacks what the part is made from: a comment with no entry
  /// in `comments.xml`, an image or chart whose part is missing.
  DocumentPart? part(DocumentPartHandle handle) {
    final found = _found[handle];
    if (found == null) return null;
    return switch (handle) {
      CommentHandle() => _comment(handle, found),
      InsertionHandle() => InsertionPart(
        handle: handle,
        author: found.element.wordAttribute('author') ?? '',
        date: _changeDate(found.element),
        text: _textOf(found.element, 't'),
      ),
      DeletionHandle() => DeletionPart(
        handle: handle,
        author: found.element.wordAttribute('author') ?? '',
        date: _changeDate(found.element),
        text: _textOf(found.element, 'delText'),
      ),
      EquationHandle() => EquationPart(
        handle: handle,
        omml: found.element.toXmlString(),
      ),
      ImageHandle() => _image(handle, found),
      ChartHandle() => _chart(handle, found),
    };
  }

  /// A tracked change's time: the UTC newer Word gives in `w16du:dateUtc`,
  /// else its `w:date`.
  static RecordedTime? _changeDate(XmlElement change) =>
      _utc(change.attributeNamed('dateUtc')) ?? _date(change);

  /// `w:date`, a clock time in the author's zone. Word ends it in a `Z` it
  /// doesn't mean, so a trailing `Z` is dropped and the clock kept.
  static RecordedTime? _date(XmlElement e) => switch (e.wordAttribute('date')) {
    final date? when date.endsWith('Z') => RecordedTime.parse(
      date.substring(0, date.length - 1),
    ),
    final date? => RecordedTime.parse(date),
    null => null,
  };

  /// A `dateUtc` attribute's instant, which means its `Z`.
  static RecordedTime? _utc(String? dateUtc) =>
      dateUtc == null ? null : RecordedTime.parse(dateUtc);

  /// The text of every [local] element inside [e], in order.
  static String _textOf(XmlElement e, String local) => [
    for (final t in e.descendantElements)
      if (t.isWord && t.name.local == local) t.innerText,
  ].join();

  CommentPart? _comment(CommentHandle handle, FoundPart found) {
    final id = found.element.wordAttribute('id');
    final comment = _commentNamed(id);
    if (id == null || comment == null) return null;
    final paraId = _lastParaId(comment);
    final thread = paraId == null ? null : _threadEntry(paraId);
    return CommentPart(
      handle: handle,
      author: comment.wordAttribute('author') ?? '',
      initials: comment.wordAttribute('initials'),
      date: (paraId == null ? null : _utcDate(paraId)) ?? _date(comment),
      text: _commentText(comment),
      anchoredText: _anchored(found, id),
      inReplyTo: switch (thread?.attributeNamed('paraIdParent')) {
        final parent? => _commentHandleOfParaId(parent),
        null => null,
      },
      resolved: _on.contains(thread?.attributeNamed('done')),
    );
  }

  XmlElement? _commentNamed(String? id) => _parts.comments?.rootElement
      .wordChildren('comment')
      .where((c) => c.wordAttribute('id') == id)
      .firstOrNull;

  /// The `w14:paraId` of a comment's last paragraph, which newer Word's
  /// comment parts name the comment by.
  static String? _lastParaId(XmlElement comment) =>
      comment.wordChildren('p').lastOrNull?.attributeNamed('paraId');

  /// The first child of [part]'s root whose [attribute] is [value].
  static XmlElement? _entry(
    XmlDocument? part,
    String attribute,
    String value,
  ) => part?.rootElement.childElements
      .where((e) => e.attributeNamed(attribute) == value)
      .firstOrNull;

  XmlElement? _threadEntry(String paraId) =>
      _entry(_parts.threads.extended, 'paraId', paraId);

  /// The comment's time in UTC, through its durable id, when newer Word
  /// recorded one.
  RecordedTime? _utcDate(String paraId) {
    final durableId = _entry(
      _parts.threads.ids,
      'paraId',
      paraId,
    )?.attributeNamed('durableId');
    if (durableId == null) return null;
    final dateUtc = _entry(
      _parts.threads.extensible,
      'durableId',
      durableId,
    )?.attributeNamed('dateUtc');
    return _utc(dateUtc);
  }

  /// The handle the text gave the comment whose last paragraph is
  /// [paraId], or null when the body never refers to it.
  CommentHandle? _commentHandleOfParaId(String paraId) {
    for (final MapEntry(key: handle, value: found) in _found.entries) {
      if (handle is! CommentHandle) continue;
      final comment = _commentNamed(found.element.wordAttribute('id'));
      if (comment != null && _lastParaId(comment) == paraId) return handle;
    }
    return null;
  }

  /// The comment's own words, read as the body is but by a reader of its
  /// own, so nothing in them takes a handle from the document's count.
  String _commentText(XmlElement comment) => WordText(
    styles: WordStyles.parse(_parts.styles),
    numbering: WordNumbering.parse(_parts.numbering),
  ).body(comment, '');

  /// The text between the comment's range start and end, in the part its
  /// reference is in, paragraphs a line apart; null when it has no range.
  String? _anchored(FoundPart found, String id) {
    var inside = false;
    final text = StringBuffer();
    for (final e in found.element.root.descendantElements) {
      switch (_Anchoring.parse(e)) {
        case _Anchoring.commentRangeStart when e.wordAttribute('id') == id:
          inside = true;
        case _Anchoring.commentRangeEnd when e.wordAttribute('id') == id:
          return text.toString().trim();
        case _Anchoring.t || _Anchoring.delText when inside:
          text.write(e.innerText);
        case _Anchoring.p when inside && text.isNotEmpty:
          text.write('\n');
        case _Anchoring.commentRangeStart ||
            _Anchoring.commentRangeEnd ||
            _Anchoring.t ||
            _Anchoring.delText ||
            _Anchoring.p ||
            null:
          break;
      }
    }
    // A range Word never closed runs to the end of the part.
    return inside ? text.toString().trim() : null;
  }

  ImagePart? _image(ImageHandle handle, FoundPart found) {
    final image = found.element;
    final (:altText, :title) = imageLabels(image);
    final relationships = _parts.package.relationshipsOf(found.source);

    ImagePart? embedded(String id) {
      final related = relationships[id];
      if (related == null || related.external) return null;
      final bytes = _parts.package.bytes(related.target);
      if (bytes == null) return null;
      return EmbeddedImagePart(
        handle: handle,
        mediaType:
            ImageMediaType.parse(
              _parts.package.contentType(related.target) ?? '',
            ) ??
            ImageMediaType.parse('application/octet-stream')!,
        bytes: bytes,
        altText: altText,
        title: title,
      );
    }

    ImagePart? linked(String id) {
      final target = switch (relationships[id]) {
        final related? => Uri.tryParse(related.target),
        null => null,
      };
      if (target == null) return null;
      return LinkedImagePart(
        handle: handle,
        target: target,
        altText: altText,
        title: title,
      );
    }

    if (WordRole.parse(image) == WordRole.vmlPicture) {
      // VML has one `r:id` for both; the relationship says which it is.
      final id = image.attributeNamed('id');
      if (id == null) return null;
      return (relationships[id]?.external ?? false) ? linked(id) : embedded(id);
    }
    final blip = image.descendantNamed('blip');
    if (blip?.attributeNamed('embed') case final id?) return embedded(id);
    if (blip?.attributeNamed('link') case final id?) return linked(id);
    return null;
  }

  ChartPart? _chart(ChartHandle handle, FoundPart found) {
    final id = found.element.descendantNamed('chart')?.attributeNamed('id');
    final related = id == null
        ? null
        : _parts.package.relationshipsOf(found.source)[id];
    if (related == null || related.external) return null;
    return switch (_parts.package.text(related.target)) {
      final chartXml? => ChartPart(handle: handle, chartXml: chartXml),
      null => null,
    };
  }
}
