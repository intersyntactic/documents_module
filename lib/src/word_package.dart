import 'dart:convert';
import 'dart:typed_data';

import 'package:archive/archive.dart';
import 'package:path/path.dart' as p;
import 'package:xml/xml.dart';

import 'word_xml.dart';

/// The parts of a `.docx` its words are read from, each relationship found
/// the way Office finds it: through the package's `.rels` parts, not by a
/// fixed name.
typedef WordParts = ({
  XmlElement body,
  XmlDocument? styles,
  XmlDocument? numbering,
  XmlDocument? footnotes,
  XmlDocument? endnotes,
  XmlDocument? comments,
  CommentThreads threads,
  WordPackage package,

  /// The names of the parts the body and notes are read from, whose own
  /// relationships say where their images and charts are.
  String mainName,
  String? footnotesName,
  String? endnotesName,
});

/// The three parts newer Word keeps beside `comments.xml`: which comment
/// replies to which and which are done (`commentsExtended.xml`), each
/// comment's durable id (`commentsIds.xml`), and its time in UTC by that
/// id (`commentsExtensible.xml`).
typedef CommentThreads = ({
  XmlDocument? extended,
  XmlDocument? ids,
  XmlDocument? extensible,
});

/// One relationship of a part: where it points, and whether that is
/// outside the package.
typedef WordRelationship = ({String target, bool external});

/// The `.docx` as an archive, for the parts read only when one document
/// part is asked for: images, charts and the content types.
final class WordPackage {
  WordPackage._(this._archive);

  final Archive _archive;

  late final XmlElement? _contentTypes = _xml(
    _archive,
    '[Content_Types].xml',
  )?.rootElement;

  /// [source]'s relationships by id. A target inside the package is a part
  /// name, resolved against [source]'s folder; one outside is as written.
  Map<String, WordRelationship> relationshipsOf(String source) {
    final folder = p.posix.dirname(source);
    final root = _xml(_archive, _relsOf(source))?.rootElement;
    if (root == null) return const {};
    return {
      for (final relationship in root.childElements)
        if ((
              relationship.getAttribute('Id'),
              relationship.getAttribute('Target'),
            )
            case (final id?, final target?))
          id: relationship.getAttribute('TargetMode') == null
              ? (target: _resolve(folder, target), external: false)
              : (target: target, external: true),
    };
  }

  /// The part [name] as stored, or null when there is none.
  Uint8List? bytes(String name) => _content(_archive, name);

  /// The part [name] as text, or null when there is none.
  String? text(String name) => switch (bytes(name)) {
    final content? => _decode(content),
    null => null,
  };

  /// The content type `[Content_Types].xml` gives part [name]: its
  /// override, else the default for its extension.
  String? contentType(String name) {
    final types = _contentTypes;
    if (types == null) return null;
    final partName = '/$name'.toLowerCase();
    final extension = p.posix.extension(name).replaceFirst('.', '');
    String? find(String local, String attribute, String value) => types
        .childElements
        .where(
          (e) =>
              e.name.local == local &&
              e.getAttribute(attribute)?.toLowerCase() == value.toLowerCase(),
        )
        .firstOrNull
        ?.getAttribute('ContentType');
    return find('Override', 'PartName', partName) ??
        find('Default', 'Extension', extension);
  }
}

/// What a relationship points at, read from the last segment of its `Type`,
/// which transitional and strict packages share.
enum _Related {
  officeDocument,
  styles,
  numbering,
  footnotes,
  endnotes,
  comments,
  commentsExtended,
  commentsIds,
  commentsExtensible;

  static _Related? parse(String type) =>
      values.asNameMap()[type.substring(type.lastIndexOf('/') + 1)];
}

/// The most a part may hold once unzipped, so a small file that unzips into
/// gigabytes is refused rather than read.
const maxPartBytes = 64 << 20;

const _zipMagic = [0x50, 0x4b, 0x03, 0x04];
const _compoundFileMagic = [0xd0, 0xcf, 0x11, 0xe0];

/// Opens [bytes] as a `.docx`, or throws a [FormatException] saying why it
/// isn't one.
WordParts openWordParts(List<int> bytes) {
  if (_startsWith(bytes, _compoundFileMagic)) {
    throw const FormatException(
      'a password-protected document, or an old binary .doc, not a .docx',
    );
  }
  if (!_startsWith(bytes, _zipMagic)) {
    throw const FormatException('not a .docx: not a zip archive');
  }
  final Archive archive;
  try {
    archive = ZipDecoder().decodeBytes(bytes);
  } on ArchiveException catch (e) {
    throw FormatException('not a .docx: ${e.message}');
  }

  final main =
      _related(archive, '')[_Related.officeDocument] ?? 'word/document.xml';
  final document = _xml(archive, main);
  final body = document?.rootElement.wordChild('body');
  if (body == null) {
    throw const FormatException('not a .docx: no document body');
  }
  final related = _related(archive, main);
  XmlDocument? part(_Related kind) => switch (related[kind]) {
    final name? => _xml(archive, name),
    null => null,
  };
  return (
    body: body,
    styles: part(_Related.styles),
    numbering: part(_Related.numbering),
    footnotes: part(_Related.footnotes),
    endnotes: part(_Related.endnotes),
    comments: part(_Related.comments),
    threads: (
      extended: part(_Related.commentsExtended),
      ids: part(_Related.commentsIds),
      extensible: part(_Related.commentsExtensible),
    ),
    package: WordPackage._(archive),
    mainName: main,
    footnotesName: related[_Related.footnotes],
    endnotesName: related[_Related.endnotes],
  );
}

String _relsOf(String source) => p.posix.normalize(
  p.posix.join(
    p.posix.dirname(source),
    '_rels',
    '${p.posix.basename(source)}.rels',
  ),
);

/// [target] as a part name: from the package root when it starts with
/// `/`, else from [folder].
String _resolve(String folder, String target) => target.startsWith('/')
    ? p.posix.normalize(target.substring(1))
    : p.posix.normalize(p.posix.join(folder, target));

bool _startsWith(List<int> bytes, List<int> magic) =>
    bytes.length >= magic.length &&
    [for (var i = 0; i < magic.length; i++) bytes[i] == magic[i]]
        .every((same) => same);

/// The parts [source] relates to, by what each is, from its `.rels` part;
/// `''` is the package itself.
Map<_Related, String> _related(Archive archive, String source) {
  final folder = p.posix.dirname(source);
  final root = _xml(archive, _relsOf(source))?.rootElement;
  if (root == null) return const {};
  final related = <_Related, String>{};
  for (final relationship in root.childElements) {
    final type = relationship.getAttribute('Type');
    final target = relationship.getAttribute('Target');
    if (type == null || target == null) continue;
    if (relationship.getAttribute('TargetMode') != null) continue;
    final kind = _Related.parse(type);
    if (kind == null) continue;
    related.putIfAbsent(kind, () => _resolve(folder, target));
  }
  return related;
}

/// The part [name] parsed, or null when the package has no such part.
XmlDocument? _xml(Archive archive, String name) {
  final content = _content(archive, name);
  if (content == null) return null;
  try {
    return XmlDocument.parse(_decode(content));
  } on XmlException catch (e) {
    throw FormatException('$name: ${e.message}');
  }
}

/// [content] as UTF-8 text, without the byte order mark Word may start it
/// with.
String _decode(Uint8List content) {
  final text = utf8.decode(content, allowMalformed: true);
  const byteOrderMark = 0xfeff;
  return text.isNotEmpty && text.codeUnitAt(0) == byteOrderMark
      ? text.substring(1)
      : text;
}

/// The part [name] unzipped, or null when the package has no such part.
Uint8List? _content(Archive archive, String name) {
  final file = archive.findFile(name);
  if (file == null) return null;
  if (file.size > maxPartBytes) {
    throw FormatException('$name unzips to more than $maxPartBytes bytes');
  }
  final Uint8List content;
  try {
    content = file.content;
  } on ArchiveException catch (e) {
    throw FormatException('$name: ${e.message}');
  }
  if (content.length > maxPartBytes) {
    throw FormatException('$name unzips to more than $maxPartBytes bytes');
  }
  return content;
}
