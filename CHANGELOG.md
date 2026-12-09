# Changelog

## 0.12.0

Breaking: depends on `is_document_part_vocabulary` ^0.5.0, whose
`DocumentPart.fromJson` accepts exactly the fields each case reads and
throws checked_json's `JsonFieldException`, which is still a
`FormatException`. Nothing here decodes a `DocumentPart`, so reading a
Word document is unchanged.

## 0.11.0

Breaking: depends on `is_document_part_vocabulary` ^0.4.0, which is on
`checked_json` ^0.6.0. `WordDocument.part` takes and returns that
vocabulary's types, so a package still on its 0.3 can't use this version.
Nothing else changed.

## 0.10.0

Breaking: the tools that read a folder through Microsoft Graph are gone
from this package; they are in `is_share_point_module`. Removed:
`DriveFolder`, `GraphId`, `FolderListing`, `DocumentName`,
`DocumentPassage`, `listDocuments`, `readDocument` and their specs, and the
`listing_rules` executable. What's left depends only on `archive`, `path`,
`xml` and `is_document_part_vocabulary`, so it no longer moves with the
airlock, is_tool or is_flight_rules.

- A `]` or `\` in a tracked insertion's text is escaped as `\]` or `\\`, so
  `[inserted i1 by Bell: see [1\] here]` ends at its own `]`. A marker
  inside an insertion, such as `[deleted d1 by Bell]`, keeps its own `]`.

## 0.9.1

- A `]` or `\` in an image's alt text or an author's name is escaped as
  `\]` or `\\`, so `[image im1: Fig [a\] growth]` ends at its own `]`. The
  author name is also put on one line, as the alt text already was.

## 0.9.0

Breaking: moves to `is_airlock_api` ^0.31.0, `is_flight_rules` ^0.21.0,
`is_web_request_vocabulary` ^0.5.0, `is_outcome_vocabulary` ^0.2.0 and
`is_tool_definition_vocabulary` ^0.10.0, the web_address 0.2 line.

- A fetch's answer is read by its kind. A 2xx gives its body. A redirect
  the airlock's rules didn't follow fails as "Graph answered 302, a redirect
  to <site> that was not followed (<why>)", instead of looking like an
  empty body. A refusal is still "Graph answered 404: itemNotFound".
- `read_document`'s grant follows no redirect of its own. Graph's
  `/content` download goes on to the team site or OneDrive through a
  mission's `followRedirect` row in the rules, which the read then
  carries. `list_documents` needs no redirect, so `listing_rules` prints
  the same row as before.

## 0.8.2

- An image's alt text written over several lines no longer splits its
  `[image im1: …]` marker: each run of line breaks, tabs and spaces in it
  becomes one space. `part` still gives the alt text with its lines as
  written.

## 0.8.1

- Pictures Word stores in two other ways now show in the text as
  `[image im1]` and read back with `part`. Before this they were dropped
  without a mark:
  - a picture in VML (`w:pict`), Word's older drawing format, which it still
    writes, and an embedded object's preview picture (`w:object`), usually
    EMF or WMF. Its alt text is the VML shape's `alt`, and it has no title.
  - a picture inside a drawing canvas or group, with its own alt text and
    title from `pic:cNvPr`.

## 0.8.0

- **Breaking only in what it resolves with:** depends on is_airlock_api
  ^0.30.0 (was ^0.29.0) and is_tool ^0.19.0 (was ^0.18.0). No type here
  changed, and `listing_rules` prints the same output.

## 0.7.1

- A tracked change's time is right in documents saved by newer Word. Word
  writes `w:date` as the author's local clock time ending in a `Z` it doesn't
  mean, so an insertion saved at 20:22 in Sydney read as 20:22 UTC, 11 hours
  off. A tracked change now takes its time from `w16du:dateUtc` when Word
  gives one, as a comment already did from `w16cex:dateUtc`. Otherwise
  `w:date`'s trailing `Z` is dropped and the time is a
  `RecordedTimeWithoutZone`, for comments and changes alike.

## 0.7.0

- **Breaking:** moves to checked_json 0.5: depends on is_airlock_api
  ^0.29.0, is_tool ^0.18.0, is_flight_rules ^0.17.0, is_shapes ^0.7.1,
  is_document_part_vocabulary ^0.3.0 and is_tool_definition_vocabulary
  ^0.8.1. `DriveFolder`'s grants and tools and `WordDocument` are unchanged,
  and `listing_rules` prints the same output.

## 0.6.0

- **Breaking:** depends on is_flight_rules ^0.16.0. `DriveFolder`'s grants
  are unchanged, now in 0.16's types, and `listing_rules` prints the same
  output.

## 0.5.0

- **Breaking:** depends on is_airlock_api ^0.28.0 and is_tool ^0.17.0.
  `DriveFolder`'s grants and tools are unchanged, now in those versions'
  types, and `listing_rules` prints the same output.

## 0.4.0

- **Breaking:** depends on is_flight_rules ^0.15.0. `DriveFolder`'s grants
  are unchanged, now in 0.15's types, and `listing_rules` prints the same
  output.

## 0.3.0

- **Breaking:** depends on is_flight_rules ^0.14.1, is_airlock_api ^0.27.0
  and is_tool ^0.16.0, which are on is_conversation_vocabulary ^0.3.0.
  `DriveFolder`'s grants and tools are unchanged, now in those versions'
  types, and `listing_rules` prints the same output.

## 0.2.0

- **Breaking:** depends on is_flight_rules ^0.13.0, whose rules are a live
  table. `DriveFolder.grantToFetch` and `listingGrant` are the same grants,
  now 0.13's `GrantToFetch`.
- **Breaking:** `listing_rules` takes a fourth argument, the row's name, and
  prints `givenTools` for a trajectory's makeup beside `rules`: one
  `MayFetch` row for the live rules table, covering any trajectory, in
  place of `fetchesMayReach`.
- Depends on is_shapes ^0.6.1, for the row's name.

## 0.1.0

- `HasText`: a document whose words can be read as one string.
- `WordDocument.read(bytes)`: a `.docx`'s text as a person reading it sees
  it, in light Markdown: headings, list labels as Word numbers them, tables,
  text boxes and notes, numbered in the order the body first refers to
  them. Comments, unaccepted tracked changes, equations, images and charts
  each leave a hole that names the part and its handle (`[comment c1 by
  …]`, `[equation eq1]`), an is_document_part_vocabulary
  `DocumentPartHandle`, and a line at the top lists them with any headers
  and footers. Hidden text, field instructions and a table of contents are
  left out.
- `WordDocument.part(handle)`: the part the text names by that handle, as
  an is_document_part_vocabulary `DocumentPart`, read from the same reading
  so a handle names the same part in both: a comment with its anchored
  text, thread and time, a tracked change's text, an equation's Office
  Math, an image's bytes and media type (or where a linked one is), a
  chart's XML.
- `DriveFolder`, `GraphId`: one SharePoint or OneDrive folder and the
  sign-in that reads it; `grantToFetch` is the is_flight_rules grant its
  two tools need, built from the paths they fetch.
- `listDocuments` and `readDocument`: is_tool handlers for `list_documents`
  (a `FolderListing`) and `read_document` (a `DocumentPassage`, its text in
  a `TextWindow`).
- `word_text`: prints the text of the `.docx` files named.
- `listing_rules`: prints the tool and grant one folder's listing needs.
