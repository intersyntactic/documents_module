import 'dart:convert';
import 'dart:io';

import 'package:is_document_part_vocabulary/is_document_part_vocabulary.dart';
import 'package:is_documents_module/is_documents_module.dart';
import 'package:test/test.dart';

import 'word_document_test.dart' show docx, p, r;

const _w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const _rel =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const _w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const _w15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const _w16cid = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const _w16cex = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const _wp =
    'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const _a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const _pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const _c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

DocumentPartHandle _h(String spelling) => DocumentPartHandle.parse(spelling)!;

String _rels(String id, String type, String target, {bool external = false}) =>
    '<Relationship Id="$id" Type="$type" Target="$target"'
    '${external ? ' TargetMode="External"' : ''}/>';

String _picture(String blip, {String docPr = ''}) =>
    '<w:r><w:drawing><wp:inline xmlns:wp="$_wp">'
    '<wp:docPr id="1" name="x"$docPr/>'
    '<a:graphic xmlns:a="$_a"><a:graphicData uri="$_pic">'
    '<pic:pic xmlns:pic="$_pic" xmlns:r="$_rel"><pic:blipFill>$blip</pic:blipFill></pic:pic>'
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

void main() {
  group('a comment', () {
    // c1 starts a thread, c2 replies to it and is done; c2 has a UTC time
    // through its durable id, c1 only Word's zoneless one.
    final document = WordDocument.read(
      docx(
        '${p('<w:commentRangeStart w:id="0"/>${r('Rated')}')}'
        '${p('${r('moderate.')}<w:commentRangeEnd w:id="0"/>'
        '<w:r><w:commentReference w:id="0"/></w:r>'
        '<w:r><w:commentReference w:id="1"/></w:r>')}',
        comments:
            '<w:comments xmlns:w="$_w" xmlns:w14="$_w14">'
            '<w:comment w:id="0" w:author="Priya Raman" w:initials="PR" '
            'w:date="2026-11-20T10:00:00">'
            '<w:p w14:paraId="AA">${r('Check this.')}</w:p></w:comment>'
            '<w:comment w:id="1" w:author="Marcus Bell" w:date="2026-11-21T09:00:00">'
            '<w:p w14:paraId="BB">${r('Checked.')}</w:p></w:comment>'
            '</w:comments>',
        relationships:
            '${_rels('x', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml')}'
            '${_rels('y', 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds', 'commentsIds.xml')}'
            '${_rels('z', 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible', 'commentsExtensible.xml')}',
        files: {
          'word/commentsExtended.xml': utf8.encode(
            '<w15:commentsEx xmlns:w15="$_w15">'
            '<w15:commentEx w15:paraId="AA" w15:done="0"/>'
            '<w15:commentEx w15:paraId="BB" w15:paraIdParent="AA" w15:done="1"/>'
            '</w15:commentsEx>',
          ),
          'word/commentsIds.xml': utf8.encode(
            '<w16cid:commentsIds xmlns:w16cid="$_w16cid">'
            '<w16cid:commentId w16cid:paraId="BB" w16cid:durableId="5E"/>'
            '</w16cid:commentsIds>',
          ),
          'word/commentsExtensible.xml': utf8.encode(
            '<w16cex:commentsExtensible xmlns:w16cex="$_w16cex">'
            '<w16cex:commentExtensible w16cex:durableId="5E" '
            'w16cex:dateUtc="2026-11-20T22:00:00Z"/>'
            '</w16cex:commentsExtensible>',
          ),
        },
      ),
    );

    test('its words, author, initials, and Word\'s time without a zone', () {
      final c1 = document.part(_h('c1'))! as CommentPart;
      expect(c1.author, 'Priya Raman');
      expect(c1.initials, 'PR');
      expect(c1.text, 'Check this.');
      expect(c1.date, isA<RecordedTimeWithoutZone>());
      expect(c1.date?.toJson(), '2026-11-20T10:00:00.000');
      expect(c1.inReplyTo, isNull);
      expect(c1.resolved, isFalse);
    });

    test('the text it is anchored to, across paragraphs', () {
      final c1 = document.part(_h('c1'))! as CommentPart;
      expect(c1.anchoredText, 'Rated\nmoderate.');
    });

    test('a reply names the comment it answers, is done, and prefers the '
        'UTC time', () {
      final c2 = document.part(_h('c2'))! as CommentPart;
      expect(c2.inReplyTo, _h('c1'));
      expect(c2.resolved, isTrue);
      expect(c2.date, isA<RecordedTimeUtc>());
      expect(c2.date?.toJson(), '2026-11-20T22:00:00.000Z');
      expect(c2.anchoredText, isNull, reason: 'a point, with no range');
    });
  });

  test('a tracked insertion and deletion, with their text', () {
    final document = WordDocument.read(
      docx(
        p(
          '<w:del w:author="Marcus Bell" w:date="2026-11-21T09:00:00">'
          '<w:r><w:delText>upstairs</w:delText></w:r></w:del>'
          '<w:ins w:author="Marcus Bell">${r('in the laundry')}</w:ins>',
        ),
      ),
    );
    final d1 = document.part(_h('d1'))! as DeletionPart;
    expect((d1.author, d1.text), ('Marcus Bell', 'upstairs'));
    expect(d1.date?.toJson(), '2026-11-21T09:00:00.000');
    final i1 = document.part(_h('i1'))! as InsertionPart;
    expect(
      (i1.author, i1.text, i1.date),
      ('Marcus Bell', 'in the laundry', null),
    );
  });

  group('times as Mac Word 16.115 writes them, saved at 20:22 in Sydney', () {
    // Word spells `w:date` as local time with a `Z` it doesn't mean, and
    // gives the real UTC beside it: `w16du:dateUtc` on a tracked change,
    // `w16cex:dateUtc` through a comment's durable id.
    const w16du =
        'http://schemas.microsoft.com/office/word/2023/wordml/word16du';
    const local = '2026-12-03T20:22:00Z';
    const utc = '2026-12-03T09:22:00Z';

    test('a tracked change takes its time from w16du:dateUtc', () {
      final i1 =
          WordDocument.read(
                docx(
                  p(
                    '<w:ins xmlns:w16du="$w16du" w:id="1" w:author="Nick" '
                    'w:date="$local" w16du:dateUtc="$utc">${r('Inserted.')}</w:ins>',
                  ),
                ),
              ).part(_h('i1'))!
              as InsertionPart;
      expect(i1.date, isA<RecordedTimeUtc>());
      expect(i1.date?.toJson(), '2026-12-03T09:22:00.000Z');
    });

    test("without a UTC time, w:date's Z is dropped and the clock kept", () {
      final document = WordDocument.read(
        docx(
          p(
            '<w:del w:author="Nick" w:date="$local">'
            '<w:r><w:delText>gone</w:delText></w:r></w:del>'
            '<w:r><w:commentReference w:id="0"/></w:r>',
          ),
          comments:
              '<w:comments xmlns:w="$_w">'
              '<w:comment w:id="0" w:author="Nick" w:date="$local">'
              '${p(r('Note.'))}</w:comment></w:comments>',
        ),
      );
      for (final handle in ['d1', 'c1']) {
        final date = switch (document.part(_h(handle))) {
          DeletionPart(:final date) || CommentPart(:final date) => date,
          _ => null,
        };
        expect(date, isA<RecordedTimeWithoutZone>(), reason: handle);
        expect(date?.toJson(), '2026-12-03T20:22:00.000', reason: handle);
      }
    });
  });

  group('comment_threads.docx, as Mac Word wrote it, saved in Sydney', () {
    // c2 replies to c1, c3 is resolved. Word wrote every `w:date` as local
    // time with a false `Z`; each part reads the UTC beside it.
    final document = WordDocument.read(
      File('test/fixtures/comment_threads.docx').readAsBytesSync(),
    );
    CommentPart comment(String handle) =>
        document.part(_h(handle))! as CommentPart;

    test('a thread: the reply names the comment it answers', () {
      final (c1, c2) = (comment('c1'), comment('c2'));
      expect((c1.text, c1.anchoredText), ('Which patient?', 'patient'));
      expect((c1.inReplyTo, c1.resolved), (null, false));
      expect((c2.text, c2.anchoredText), ('Bed 4.', 'patient'));
      expect((c2.inReplyTo, c2.resolved), (_h('c1'), false));
    });

    test('a resolved comment is done and answers nothing', () {
      final c3 = comment('c3');
      expect((c3.text, c3.anchoredText), ('Admitted where?', 'admitted'));
      expect((c3.inReplyTo, c3.resolved), (null, true));
    });

    test('every time is the UTC Word recorded, not its local w:date', () {
      final dates = {
        for (final handle in ['c1', 'c2', 'c3', 'd1', 'i1'])
          handle: switch (document.part(_h(handle))) {
            CommentPart(:final date) ||
            DeletionPart(:final date) ||
            InsertionPart(:final date) => date?.toJson(),
            _ => null,
          },
      };
      expect(dates, {
        'c1': '2026-12-05T02:35:00.000Z',
        'c2': '2026-12-05T03:10:00.000Z',
        'c3': '2026-12-05T02:35:00.000Z',
        'd1': '2026-12-05T02:35:00.000Z',
        'i1': '2026-12-05T02:35:00.000Z',
      });
    });

    test('the tracked deletion and insertion, with their text', () {
      final d1 = document.part(_h('d1'))! as DeletionPart;
      final i1 = document.part(_h('i1'))! as InsertionPart;
      expect((d1.text, i1.text), ('on Monday.', ' She recovered.'));
    });
  });

  test('an equation, as its Office Math as stored', () {
    const m = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
    const omml = '<m:oMath xmlns:m="$m"><m:r><m:t>a</m:t></m:r></m:oMath>';
    final part = WordDocument.read(docx(p(omml))).part(_h('eq1'));
    expect((part! as EquationPart).omml, omml);
  });

  group('an image', () {
    final png = [0x89, 0x50, 0x4e, 0x47];
    final emf = [1, 0, 0, 0];
    final document = WordDocument.read(
      docx(
        p(
          '${_picture('<a:blip xmlns:a="$_a" r:embed="i1"/>', docPr: ' descr="Floor plan" title="Plan"')}'
          '${_picture('<a:blip xmlns:a="$_a" r:embed="i2"/>')}'
          '${_picture('<a:blip xmlns:a="$_a" r:link="i3"/>')}',
        ),
        relationships:
            '${_rels('i1', '$_rel/image', 'media/plan.png')}'
            '${_rels('i2', '$_rel/image', 'media/logo.emf')}'
            '${_rels('i3', '$_rel/image', 'https://example.com/site.jpg', external: true)}',
        files: {'word/media/plan.png': png, 'word/media/logo.emf': emf},
        contentTypes:
            '<Default Extension="emf" ContentType="image/x-emf"/>'
            '<Override PartName="/word/media/plan.png" ContentType="image/png"/>',
      ),
    );

    test('embedded: its bytes as stored, media type and alt text', () {
      final im1 = document.part(_h('im1'))! as EmbeddedImagePart;
      expect(im1.bytes, png);
      expect(im1.mediaType.toJson(), 'image/png');
      expect((im1.altText, im1.title), ('Floor plan', 'Plan'));
    });

    test('a format few readers open is still named, by its extension', () {
      final im2 = document.part(_h('im2'))! as EmbeddedImagePart;
      expect(
        im2.mediaType,
        isA<KnownImageMediaType>().having(
          (t) => t.format,
          'format',
          ImageFormat.emf,
        ),
      );
      expect((im2.altText, im2.title), (null, null));
    });

    test('linked: where it is, and no bytes', () {
      final im3 = document.part(_h('im3'))! as LinkedImagePart;
      expect(im3.target, Uri.parse('https://example.com/site.jpg'));
    });
  });

  group('an image in VML', () {
    const v = 'urn:schemas-microsoft-com:vml';
    final emf = [1, 0, 0, 0];
    String vml(String container, String shape) =>
        '<w:r><w:$container><v:shape xmlns:v="$v" xmlns:r="$_rel" $shape'
        '</v:shape></w:$container></w:r>';
    final document = WordDocument.read(
      docx(
        p(
          '${vml('object', 'alt="Budget sheet"><v:imagedata r:id="o1"/>')}'
          '${vml('pict', '><v:imagedata r:id="o2"/>')}',
        ),
        relationships:
            '${_rels('o1', '$_rel/image', 'media/image1.emf')}'
            '${_rels('o2', '$_rel/image', 'https://example.com/logo.png', external: true)}',
        files: {'word/media/image1.emf': emf},
        contentTypes: '<Default Extension="emf" ContentType="image/x-emf"/>',
      ),
    );

    test('an embedded object is its preview picture, with the shape\'s '
        'alt text', () {
      expect(document.text, startsWith('[Also in this document: 2 images.]'));
      expect(document.text, endsWith('[image im1: Budget sheet][image im2]'));
      final im1 = document.part(_h('im1'))! as EmbeddedImagePart;
      expect(im1.bytes, emf);
      expect(im1.mediaType.toJson(), 'image/x-emf');
      expect((im1.altText, im1.title), ('Budget sheet', null));
    });

    test('a relationship outside the package is a linked picture', () {
      final im2 = document.part(_h('im2'))! as LinkedImagePart;
      expect(im2.target, Uri.parse('https://example.com/logo.png'));
    });
  });

  group('older_and_grouped_pictures.docx, as Mac Word wrote it', () {
    // im1 is VML, im2 sits in a group and im3 on a canvas, all the same
    // dot; Word kept a VML copy of the last two in a fallback, unread.
    final document = WordDocument.read(
      File('test/fixtures/older_and_grouped_pictures.docx').readAsBytesSync(),
    );

    test('each reads back its picture\'s bytes and alt text', () {
      final parts = [
        for (final handle in ['im1', 'im2', 'im3'])
          document.part(_h(handle))! as EmbeddedImagePart,
      ];
      expect(
        [for (final part in parts) part.altText],
        ['A VML dot', 'A dot in a group', 'A dot on a canvas'],
      );
      for (final part in parts) {
        expect(part.mediaType.toJson(), 'image/png');
        expect(part.bytes, parts.first.bytes);
      }
      expect(parts.first.bytes.take(4), [0x89, 0x50, 0x4e, 0x47]);
    });
  });

  test('a chart, as its part\'s XML', () {
    const chartXml = '<c:chartSpace xmlns:c="$_c"><c:chart/></c:chartSpace>';
    final document = WordDocument.read(
      docx(
        p(
          '<w:r><w:drawing><wp:inline xmlns:wp="$_wp"><wp:docPr id="1" name="x"/>'
          '<a:graphic xmlns:a="$_a"><a:graphicData uri="$_c">'
          '<c:chart xmlns:c="$_c" xmlns:r="$_rel" r:id="ch"/>'
          '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>',
        ),
        relationships: _rels('ch', '$_rel/chart', 'charts/chart1.xml'),
        files: {'word/charts/chart1.xml': utf8.encode(chartXml)},
      ),
    );
    expect((document.part(_h('ch1'))! as ChartPart).chartXml, chartXml);
  });

  test('a handle the text never gave reads back nothing', () {
    final document = WordDocument.read(docx(p(r('No parts here.'))));
    expect(document.part(_h('c1')), isNull);
  });

  for (final name in [
    'case_report.docx',
    'probe.docx',
    'comment_threads.docx',
    'older_and_grouped_pictures.docx',
  ]) {
    test('in $name, every handle the text gives reads back a part of its '
        'kind, and the next one reads back nothing', () {
      final document = WordDocument.read(
        File('test/fixtures/$name').readAsBytesSync(),
      );
      final handles = {
        for (final match in RegExp(
          r'\[(?:comment|deleted|inserted|equation|image|chart) ([a-z]+[0-9]+)',
        ).allMatches(document.text))
          _h(match[1]!),
      };
      expect(handles, isNotEmpty);
      for (final handle in handles) {
        expect(document.part(handle)?.handle, handle, reason: '$handle');
        if (!handles.contains(handle.next)) {
          expect(document.part(handle.next), isNull, reason: '${handle.next}');
        }
      }
    });
  }
}
