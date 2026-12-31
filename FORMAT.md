# The export format, version 1

This describes the files that `Export-SharePointWiki.ps1` writes, exactly enough to read them with another program.

Text files are UTF-8 without a byte order mark, and lines end with a line feed (LF).

**Lengths** are counted in UTF-16 code units, as `length` counts in JavaScript and `Length` in .NET.

## The folder

| Path | What |
|---|---|
| `{path}.md` | One page. |
| `{path}/` | The pages below that page. |
| `_files/{page ID}/{name}` | The images and files of a page. |
| `_files/_other/{name}` | Files in the wiki's file library that belong to no page of the export, but that a page links to. |
| `_comments/{path}.md` | The comments of the page `{path}.md`. Only for pages that have comments. |
| `_long/{page ID}.md` | A page whose path would be too long, with the pages below it in `_long/{page ID}/`. |
| `_export.json` | The list of everything in the export. |
| `_export.partial` | Only while the script runs: the file it is writing. |

Every wiki page the signed-in person can read is exported, templates and expired pages included. Other pages of the site are not wiki pages and are left out.

### The page ID

A page's ID is its `WikiPageId`: 12 characters from `0-9 a-h j k m n p-t v-z`. If that column holds anything else, the ID used everywhere in the export is `item-{item ID}`, for example `item-42`.

### The page tree

A page is in the folder of its parent. Two cases put a page at the top level instead:

- **Its parent is not there**: the parent was deleted, is not a wiki page, or the signed-in person cannot see it. `_export.json` has a note `parent-missing`.
- **Its parents form a loop.** Each loop is cut at the page with the lowest SharePoint item ID, which goes to the top level. The rest of the loop, and the pages below it, stay under it. `_export.json` has a note `parent-loop`.

A page that is listed but cannot be read keeps its place: its file is missing, and the pages below it are still in its folder.

### Names

The name of a page is its title, changed in this order:

1. Half of a surrogate pair on its own becomes `-`.
2. Unicode normalisation form C.
3. Each run of these characters becomes one `-`: `\ / : * ? " < > |`, control characters (Unicode category Cc), U+2028, U+2029, U+202A to U+202E and U+2066 to U+2069.
4. White space and dots at the start are removed.
5. While the name is longer than 80, or longer than 200 bytes in UTF-8, its last character is removed. A surrogate pair counts as one character and is removed whole.
6. White space and dots at the end are removed.
7. An empty name becomes `page`.
8. If the part before the first dot, without white space at its end, is one of `CON PRN AUX NUL CONIN$ CONOUT$ COM0` to `COM9`, `LPT0` to `LPT9`, or `COM` or `LPT` with `¹ ² ³`, in any case, `_` is put in front of the name. Windows does not allow these names.

**Clashes.** Two names are the same if they are equal in normalisation form C and lower case (invariant culture). A page takes two names in its folder: `{name}.md` for itself and `{name}` for the pages below it, whether it has any or not. The pages of one folder get their names in order of item ID. If either name is taken, ` ({page ID})` is added to the name, and again until both are free. At the top level `_files`, `_comments`, `_long`, `_export.json` and `_export.partial` are taken from the start.

**Long paths.** If the path of a page from the top of the export, with `.md`, is longer than 180, the page becomes `_long/{page ID}.md`, and `_export.json` has a note `long-path`. The pages below it start again from there.

### Names of files

The files of a page are those in its own folder of the wiki's file library. All of them are copied, also those that the page does not link to. A page that could not be read keeps its files. If the page has subfolders there, the file's name is its path below the page's folder. For a file in `_files/_other` it is its path below the library, but if the file is in the folder of a page that is not in the export, it is its path below that folder.

1. The extension is the end of the name if it is a dot and 1 to 10 letters or digits (A-Z, a-z, 0-9), with a character other than `/` before the dot. It is kept as it is.
2. The rest gets the eight steps above. A `/` becomes `-`. An empty name becomes `file`.
3. If the name is taken in that folder, ` ({item ID})` is added before the extension. Files get their names in order of item ID.

Files that belong to no page of the wiki and that no page links to, such as those of deleted pages, are not copied. They are listed under `notExported` with the kind `unused-file`.

## A page

```
---
Title: Org chart
WikiPageId: "1a2b3c4d5e6f"
ParentId: a1b2c3d4e5f6
Order: 20
Template: false
Version: "2.0"
Status: Published
Owner: Ada Example
Tags:
  - company
  - people
Review by: 2027-02-28
Last reviewed: 2026-11-02T09:00:00Z
Parent: Company
Created: 2026-11-02T09:00:00Z
Author: Ada Example
Modified: 2026-11-03T10:30:00Z
Editor: Ben Example
---

The body.
```

The file is the front matter (YAML between two `---` lines), an empty line, and the body.

### The keys, in this order

| Key | Value |
|---|---|
| `Title` | Text. |
| `WikiPageId` | The page ID. |
| `ParentId` | The page ID of the parent. Empty at the top level of the wiki, and when the parent is missing. |
| `Order` | Number. Pages with the same parent are sorted by this, then by title. |
| `Template` | `true` for a page that new pages can be made from. |
| `Version` | Text, SharePoint's version number. `3.0` is published, `3.1` is a draft. |
| the properties | One key for each property column, in the order SharePoint lists the columns. |
| `Created` | Date and time. |
| `Author` | The name of the person who made the page. |
| `Modified` | Date and time. |
| `Editor` | The name of the person who last changed the page. |

**The property columns** are the wiki's own `Status`, `Owner`, `Tags`, `ReviewDate`, `LastReviewed`, `Parent` and `ExpiresOn`, and the columns an administrator added to Site Pages: those that can be deleted and are not read-only. Hidden columns are left out. The key is the column's display name. If the keys in the table or an earlier column already have that name (in any case), it is `{display name} ({internal name})`.

### The values

| Column type | Value |
|---|---|
| Text, Choice, Note | Text. Rich text becomes plain text. |
| Number, Currency | Number. |
| Yes/No | `true` or `false`. |
| Person, Lookup | The name or the text that the column shows. |
| Managed metadata | The name of the term. |
| Hyperlink | The address. |
| Date without time | `2027-02-28`: the day in the site's time zone. |
| Date and time | `2026-11-02T09:00:00Z`: UTC, with milliseconds only if they are not zero. |
| Any column with several values | A YAML list of text, two spaces in. `[]` when it is empty. |
| Anything empty | The key with nothing after the colon. |

A text column with the internal name `Tags` is a list, split at commas.

Keys and text are written plain if they match `^\p{L}[\p{L}\p{N}_ .,()/+'-]*$`, do not end in white space, and are not one of `true false yes no on off y n null` in any case. Otherwise they are in double quotes, escaped as JSON escapes them.

Rich text: `<br>`, `</p>`, `</div>` and `</li>` become line feeds, other tags are removed, the entities `&amp; &lt; &gt; &quot; &#39; &nbsp;` are decoded, and white space at both ends is removed.

### The body

The body is the page's markdown as it is stored, with three changes: line ends are LF, the file ends with exactly one line feed, and links are rewritten as below. Everything else stays, also the wiki's own additions to markdown: callouts (`> [!NOTE]`), formulas (`$x$`, `$$`), diagrams (code blocks named `mermaid`), highlights (`==text==`) and mentions of people (`@[Name]{sign-in name}`).

Links in code, in code blocks, in `<https://...>` and in display formulas (`$$` on lines of their own, or a line that is `$$...$$`) are not changed, and they are not listed under `linksToSharePoint`. Neither is `$f[x](y)$`: a link in a formula with an address that is not a full address and does not start with `/` or `#`. The wiki shows HTML in a body as text, so links between HTML tags count as links.

#### Wikilinks

A wikilink is `[[Title]]`, `[[Title#Heading]]`, `[[Title|label]]` or `[[Title#Heading|label]]`, on one line, with an optional `{#page ID}` straight after it. A backslash before it (an odd number of them) makes it text. In a table `|` is written `\|`.

- **With a page ID** it leads to the page with that ID, whatever its title says.
- **Without one** it leads to the page with that title. Titles are compared without white space at the ends, with each run of white space as one space, and in lower case. If several pages have the title, it is the one with the lowest item ID.

It becomes `[text](path)` or `[text](path#anchor)`:

- **text** is the label. Without a label it is the title the page has now, followed by ` > Heading` if there is a heading. Each run of white space becomes one space. A backslash goes before each of `` \ ` * [ ] < > | ~ $ ``, before `_` unless a letter or digit is on both sides, and before `&` when it starts an entity (`&name;`, `&#1;`).
- **path** is the relative path from the folder of this file, with `/` between the parts. Each part is percent-encoded: every UTF-8 byte except `A-Z a-z 0-9 - . _ ~`.
- **anchor** is the heading in lower case, without anything but letters, marks, digits, `_`, `-` and spaces, with each space as `-`, and percent-encoded in the same way. This is the anchor GitHub and VS Code give a heading.

Special cases:

- `![[Title]]` becomes `\![text](path)`, so that it does not turn into an image.
- Inside the text of another link or image, a wikilink becomes its text only.
- If the page is not in the export, the wikilink stays, without `{#page ID}`, and is listed in `_export.json` under `unresolvedLinks` with the ID. The page may be deleted, not readable, not written yet, or in another wiki.

#### Other links and images

This is about `[text](address)`, `![text](address)`, and `[name]: address` lines.

| The address leads to | It becomes |
|---|---|
| A file in the export: by its path, or by `viewer.aspx` or `Doc.aspx` with the file's ID in `sourcedoc` | The relative path. The query is dropped, the part from `#` stays. |
| A page in the export, by the address of its `.aspx` file | The relative path. The query is dropped. `#h-name` becomes `#name`. |
| `#h-name` on the same page | `#name`. The wiki puts `h-` before the anchors of headings. |
| Another place on the same SharePoint host, in another library or elsewhere on the site, with or without the host in the address | The full address, with `https://` and the host. Listed under `linksToSharePoint`. |
| A file in the wiki's file library that is not in the export | The full address. Listed under `unresolvedLinks`. |
| Anything else | It stays as it is. |

Paths are compared after percent-decoding, in lower case. An address that starts with `/` gets the host in front and is otherwise kept as it was written. An address relative to the page is resolved against the address of the page in SharePoint.

Files in other SharePoint libraries are not copied, so they stay in SharePoint, and the link keeps the full address. `linksToSharePoint` lists each such link. Links to other websites keep their address and are not listed.

## Comments

```
---
Title: Org chart
WikiPageId: "1a2b3c4d5e6f"
Comments: 2
---

# Comments on [Org chart](../../Company/Org%20chart.md)

## 1. Ada Example, 2026-11-26T23:23:46.600Z

Resolved by Ben Example, 2026-11-27T08:00:00Z

> The words on the page that the comment is about.

The comment.

### 1.1. Ben Example, 2026-11-26T23:30:00Z

The reply.
```

- `Comments` counts the comments and the replies.
- Threads and replies are in order of comment ID, which is the order they were written in.
- There is an empty line between the parts. The `Resolved by` line is only there if the thread is resolved now. It names the person who wrote the reply that resolved the thread, or the comment's author if the comment itself is marked as resolved. The quote is only there if the comment is about a passage. In the quote, each run of white space is one space.
- Names, titles and quotes are escaped as the text of a wikilink is.
- Replies that only resolve or reopen a thread are not shown and not counted.
- The text of a comment is decoded from HTML entities, `@mention{0}` becomes `@Name` (it stays as it is if the comment does not say who it is), and empty lines at both ends are removed. Then each line is escaped as the text of a wikilink is, white space at its end is removed, and each white space character at its start becomes `&nbsp;`. A backslash also goes before `#`, `+`, `-` or `=` at the start of a line, and between a number at the start and the `.` or `)` after it.
- A line that is followed by another line of the same paragraph ends in a backslash, which is a line break in markdown.

## `_export.json`

| Key | Value |
|---|---|
| `format` | `"sharepoint-wiki-export"` |
| `formatVersion` | `1`. A change that breaks a reader of the format gets a new number. |
| `status` | `"complete"`, or `"incomplete"` while the script runs and after it stopped early. |
| `tool` | The program that made the export, and its version. |
| `startedAt`, `finishedAt` | Date and time. `finishedAt` is `null` while incomplete. |
| `site` | `id` (of the site collection), `url`, `title` |
| `wiki` | `listId` (of the Site Pages library), `title` |
| `exportedBy` | The name of the person who signed in. The export holds what this person can read. |
| `counts` | `pages`, `comments`, `files`, `notExported`, `unresolvedLinks`, `linksToSharePoint`, and `otherSitePages`: the items in Site Pages that are not wiki pages. |
| `pages` | One entry for each page, in order of item ID. |
| `files` | One entry for each file. |
| `notExported` | What could not be exported, or was left out. |
| `unresolvedLinks` | Links to a wiki page or file that is not in the export. |
| `linksToSharePoint` | Links to files and other places on the SharePoint host outside the wiki's file library. They are not copied. |
| `notes` | Choices about where a page went. |
| `leftover` | `path` and `modified` of files that an earlier run wrote and that no longer belong to the export. |

All keys are always there when `status` is `complete`. Lists may be empty. Paths are relative to the export, with `/`. The spacing and the escapes of the JSON are not part of the format.

**`pages`**: `id`, `itemId` (the SharePoint item ID, a number), `title`, `path`, `parentId` (or `null`), `order`, `template`, `version`, `modified`, `address` (the server-relative address in SharePoint), `comments` (a number), `commentsPath` (or `null`).

**`files`**: `id` (SharePoint's unique ID of the file, in lower case, without braces), `path`, `pageId` (`null` in `_files/_other`), `size` in bytes, `modified`, `address`.

**`notExported`**: `kind`, `id`, `name`, `reason`. The kinds:

| `kind` | `id` | `name` |
|---|---|---|
| `page` | page ID | title |
| `comments` | page ID | title. The page itself is in the export. |
| `file` | unique ID | server-relative address |
| `unused-file` | unique ID | server-relative address. It belongs to no page and no page links to it. |
| `column` | internal name | display name. SharePoint could not return the column, so no page has it. |

**`unresolvedLinks`**: `page` (the ID of the page with the link), `link` (as it is stored), `reason` (`page-not-in-export` or `file-not-in-export`).

**`linksToSharePoint`**: `page` (the ID of the page with the link), `link` (the full address, as it is written in the exported page), `shown` (`true` if the page shows the file as a picture or video, that is with image syntax or a `[name]` reference that an image uses; `false` for an ordinary link). One entry for each link, so a file that a page links to twice is listed twice. A link listed under `unresolvedLinks` is not listed here.

**`notes`**: `kind` (`parent-missing`, `parent-loop`, `long-path` or `same-title`), `page` (page ID), `detail` (a sentence).

While `status` is `incomplete`, everything from `counts` down is missing, and `written` lists the `path` and `modified` of every file the script may have written so far. The script uses it to finish the export when it is run again.

Every file that the script writes, except `_export.json`, has the `modified` date of its page or file as its own date. A file with that date is one that nobody has changed since.

A zip of an export holds the files that `_export.json` names, and `_export.json` itself, at the top of the zip.
