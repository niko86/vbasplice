# Fingerprint scheme fp1

A **fingerprint** is a hash of a module that does not change with whichever Office last saved the package. A **project fingerprint** is the same for a whole VBA project. This document defines scheme `fp1` closely enough to reimplement it without reading vbasplice.

**This document is frozen.** A change to what is hashed, or to how, is a new scheme, `fp2`, with its own document. It is never an edit to `fp1`. Corrections to wording that leave every fingerprint unchanged are allowed.

Section numbers refer to [MS-OVBA], the Office VBA File Format Structure.

## What a fingerprint covers

A module fingerprint covers three things, and nothing else:

- the module's **name**;
- its **type**: procedural, class, document or designer;
- its **source**, with its `Attribute` lines.

The `Attribute` lines are kept because some of them change behaviour. `VB_PredeclaredId` decides whether a class has a default instance, for example. [MS-OVBA]'s own Contents Hash (2.4.2.1) drops them, and this scheme does not.

A project fingerprint covers its modules' fingerprints and its references' GUIDs and versions.

These play no part in either fingerprint, because they vary between saves of the same macros or between machines:

- p-code, `_VBA_PROJECT`, the `__SRP_*` streams and every other cache;
- the compressed bytes of any stream (compression is not canonical);
- the `PROJECT` stream, including its window positions and its `CMG=`, `DPB=` and `GC=` lines;
- the project's name, and the cookies and version numbers in `dir`;
- the order the modules and references appear in `dir`;
- a reference's name, its path and its description;
- the code page number. The decoded text counts, not the code page it was decoded from;
- line endings, and the NUL padding a raw last chunk leaves after a source;
- anything outside the VBA project, such as the package's `docProps` or its signatures.

## Fields and counts

Every input is a sequence of **fields** and **counts**:

- A **count** is an unsigned 64-bit integer, little-endian: 8 bytes.
- A **field** is the count of its bytes, followed by those bytes.

The hash is SHA-256 (FIPS 180-4) over the concatenated input. A fingerprint is the 32 bytes of that hash, printed as `fp1:` followed by 64 lower-case hexadecimal digits.

The first field of every input is an ASCII tag naming what kind of input it is, so a module input can never be read as a project input, or the other way round.

## Module fingerprint

```
SHA-256( field("fp1 module") || field(name) || field(type) || field(source) )
```

**name** is the module's name as UTF-8. It is `MODULENAMEUNICODE` decoded from UTF-16LE where `dir` has that record. Where it does not, it is `MODULENAME` decoded from the project's code page. The name keeps its case and is not otherwise normalised.

**type** is one of four ASCII words, `procedural`, `class`, `document` or `designer`. `dir`'s `MODULETYPE` says whether a module is procedural. For one that is not, the `PROJECT` stream's line for it (2.3.1.3) says which of the others it is: `Class=` is `class`, `Document=` is `document` and `BaseClass=` is `designer`.

**source** is built in four steps:

1. Read the module stream from `MODULEOFFSET` to its end, and decompress it (2.4.1).
2. Remove every trailing `0x00` byte.
3. Decode the bytes to Unicode from the project's code page, `PROJECTCODEPAGE`. Use the encoding [the table below](#code-pages) gives for that code page, decoded as the [WHATWG Encoding Standard](https://encoding.spec.whatwg.org/) decodes it, with no byte-order-mark handling. If any byte sequence does not decode, the module has no fingerprint (see [Refusals](#refusals)).
4. Replace every CR LF pair with LF, then every CR that is left with LF. Encode the result as UTF-8.

Nothing else is normalised. Trailing spaces, blank lines, letter case, Unicode normalisation form and `Attribute` lines are all kept.

## Project fingerprint

```
SHA-256( field("fp1 project")
         || count(M) || field(hash_1) || ... || field(hash_M)
         || count(R) || field(guid_1) || field(version_1) || ... || field(guid_R) || field(version_R) )
```

**Modules.** `M` is the number of modules `dir` lists. `hash_i` is the 32 bytes of the `i`th module's fingerprint, not its printed form. The modules are sorted by the UTF-8 bytes of their names, compared as unsigned bytes. Where two names are byte-for-byte equal, which a well-formed project never has, their fingerprints' 32 bytes break the tie, compared the same way.

**References.** `R` is the number of references `dir` (2.3.4.2) lists, each `REFERENCENAME` record starting one. For each reference:

- A registered reference (`REFERENCEREGISTERED`) has the libid in that record. A control reference has the libid in `REFERENCEORIGINAL`, or, where there is no `REFERENCEORIGINAL`, the `LibidTwiddled` of `REFERENCECONTROL`. The libid is `*\G{GUID}#major.minor#lcid#path#description` (`*\H` on a Mac), as 2.1.1.8 gives it. The libid is read as bytes and is not decoded from the code page. **guid** is the bytes after the `*\G` or `*\H`, up to the first `#` or the end of the libid. **version** is the bytes after that `#`, up to the next `#` or the end. A libid that does not begin `*\G` or `*\H` gives neither. Both must be ASCII (see [Refusals](#refusals)). The rest of the libid, its path and description included, plays no part, and nothing in it can refuse a fingerprint.
- A project reference (`REFERENCEPROJECT`) has no GUID, so **guid** is empty. **version** is its `MajorVersion` and `MinorVersion` written as lower-case hexadecimal without leading zeros, joined by `.`. Major 26 and minor 2 give `1a.2`. Its path plays no part.
- A reference with none of these records gives neither.

Either value, where the reference does not give it, is the empty string. **guid** is converted to ASCII upper case and **version** to ASCII lower case, because both are hexadecimal digits that a writer may spell in either case. Neither is otherwise normalised.

The references are sorted by the bytes of **guid**, then by the bytes of **version**, after that case conversion. A reference that appears twice is hashed twice.

A VBA project with no modules still has a project fingerprint. A package with no VBA project has none.

## Refusals

A module whose source contains a byte sequence that does not decode from the project's code page has no fingerprint. Hashing U+REPLACEMENT CHARACTER in its place could make two different sources give one fingerprint. The same goes for a module with no `MODULENAMEUNICODE` whose `MODULENAME` does not decode. A project with such a module has no project fingerprint, and vbasplice answers `refused`. A reference whose **guid** or **version** holds a byte outside ASCII is refused in the same way. A code page the [table](#code-pages) does not list is refused too. That includes 1200 and 1201, UTF-16, in which a VBA project cannot store its text. A reference's name, which plays no part, cannot cause a refusal.

## Code page 0

A project that records code page 0 leaves its code page to whichever machine saved it. vbasplice chooses one, as its README describes, and warns that it did. The fingerprint is over the text as decoded in the chosen code page, so a different choice gives a different fingerprint.

## Code pages

A source is decoded from its code page as the encoding this table gives. The table is the `codepage` crate's, version 0.1.3, with UTF-16 left out. `tests/fingerprint.rs` checks that it is still the one vbasplice decodes through.

| Code page | Encoding |
|-----------|----------|
| 866 | `IBM866` |
| 874 | `windows-874` |
| 932 | `Shift_JIS` |
| 936 | `GBK` |
| 949 | `EUC-KR` |
| 950 | `Big5` |
| 951 | `Big5` |
| 1250 | `windows-1250` |
| 1251 | `windows-1251` |
| 1252 | `windows-1252` |
| 1253 | `windows-1253` |
| 1254 | `windows-1254` |
| 1255 | `windows-1255` |
| 1256 | `windows-1256` |
| 1257 | `windows-1257` |
| 1258 | `windows-1258` |
| 10000 | `macintosh` |
| 10007 | `x-mac-cyrillic` |
| 10017 | `x-mac-cyrillic` |
| 20866 | `KOI8-R` |
| 20932 | `EUC-JP` |
| 20936 | `GBK` |
| 20949 | `EUC-KR` |
| 21866 | `KOI8-U` |
| 28591 | `windows-1252` |
| 28592 | `ISO-8859-2` |
| 28593 | `ISO-8859-3` |
| 28594 | `ISO-8859-4` |
| 28595 | `ISO-8859-5` |
| 28596 | `ISO-8859-6` |
| 28597 | `ISO-8859-7` |
| 28598 | `ISO-8859-8` |
| 28599 | `windows-1254` |
| 28600 | `ISO-8859-10` |
| 28601 | `windows-874` |
| 28603 | `ISO-8859-13` |
| 28604 | `ISO-8859-14` |
| 28605 | `ISO-8859-15` |
| 28606 | `ISO-8859-16` |
| 38598 | `ISO-8859-8-I` |
| 50220 | `ISO-2022-JP` |
| 50221 | `ISO-2022-JP` |
| 50222 | `ISO-2022-JP` |
| 51936 | `GBK` |
| 51949 | `EUC-KR` |
| 54936 | `gb18030` |
| 65001 | `UTF-8` |

## Worked example

A procedural module `Module1` whose source is stored as:

```
Option Explicit<CR><LF>Sub A()<CR><LF>End Sub<CR><LF>
```

Its module input is these 91 bytes:

```
0a 00 00 00 00 00 00 00 66 70 31 20 6d 6f 64 75
6c 65 07 00 00 00 00 00 00 00 4d 6f 64 75 6c 65
31 0a 00 00 00 00 00 00 00 70 72 6f 63 65 64 75
72 61 6c 20 00 00 00 00 00 00 00 4f 70 74 69 6f
6e 20 45 78 70 6c 69 63 69 74 0a 53 75 62 20 41
28 29 0a 45 6e 64 20 53 75 62 0a
```

and its fingerprint is:

```
fp1:c1c868f4ccb8165b5fcedad2fa2e8803098dd884b8bbc326ad0f24a160002da2
```

A class module `Class1` whose source is `Attribute VB_PredeclaredId = True<CR><LF>` has the fingerprint:

```
fp1:11ecf58c89b8ec2571c0018550486513b014a72f2bb4c1f2e9b73d21efba4dca
```

A project of those two modules has these references:

- the VBA runtime, `*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#...`;
- another VBA project, with major version 26 and minor version 2, which is hashed as **version** `1a.2` with an empty **guid**.

Its project fingerprint is:

```
fp1:72eff9452e03e62dd458b42c7cd9fea95d22ec847ea772d59b7883ba9efb7b78
```

A project with no modules and no references has the project fingerprint:

```
fp1:7a2fd6672c410e2bfceb5b8d68284323061ac78d77d99796ea7d261da1b284a1
```

`tests/fingerprint.rs` pins every value here.
