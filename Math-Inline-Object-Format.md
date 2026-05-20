> ℹ️ **Disclaimer:** This document is UNOFFICIAL. It is neither related to nor endorsed by Microsoft in any way. Use this document at your own risk.

# Math Inline Object Format

This document specifies the on-disk representation of OneNote inline math objects as
understood by the `onenote.rs` parser and the `one2html` renderer. None of the
property identifiers, discriminant values, or Unicode markers described here appear
in the published Microsoft specifications (`[MS-ONE]`, `[MS-ONESTORE]`); the format
is reverse-engineered. Where a value's meaning derives from the Win32 RichEdit COM
API (`tom.h` and `ITextRange2::GetInlineObject`) or from Microsoft's
[OfficeMath blog series], that origin is noted. Values without external
documentation are documented here as observed behavior.

[OfficeMath blog series]: https://learn.microsoft.com/en-us/archive/blogs/murrays/officemath

## 1. Conventions

- All multi-byte integers are little-endian.
- A *property set* and a *PropertyID* are as defined in `[MS-ONESTORE]` §2.6.6/2.6.7.
- A `PropertyID` numeric value's low 26 bits identify the property and bits 26–30
  identify the type. Values listed below are full 32-bit values.
- "Property `p` is set" means an entry for `p` exists in the surrounding
  property set; "property `p` is absent" means no such entry exists.
- `[tom.h]` refers to the Win32 Text Object Model header `tom.h`. The `OBJECTTYPE`
  enumeration there is the source of all `MathInlineObjectType` values except
  `PlainText`.
- `U+XXXX` denotes a Unicode scalar value. Several private-use, format-control, and
  geometric-shape code points act as in-band markers; they are listed in §4 and §6.

## 2. Where math inline objects live

Math content is *not* stored as a top-level OneNote object. Instead, individual text
runs inside an existing rich-text paragraph (`jcidRichTextNode = 0x0006000E`,
`[MS-ONE]` §2.2.23) are flagged as math by the run's paragraph-style object:

- The text run's paragraph-style object (referenced from
  `RichTextNode.TextRunFormatting`, `[MS-ONE]` §2.2.77) sets
  `MathFormatting = true` (PropertyID `0x08003401`, `[MS-ONE]` §2.3.95).
- The corresponding entry in `RichTextNode.TextRunData` (PropertyID `0x40003499`)
  is a property set whose values describe the math operator that should replace
  the run's text glyphs (see §3).
- The substring of the paragraph's plain text that the run covers is determined
  from `RichTextNode.TextRunIndex` exactly as for any other run (`[MS-ONE]`
  §2.2.76). The substring contains in-band Unicode markers (§4) that nest the
  math operator's body alongside the surrounding text.

A rich-text paragraph MAY contain any mixture of plain runs, math runs, and
embedded-ink runs (described separately in `data/ink.md` §5). The parser walks the
parallel arrays `TextRunIndex` / `TextRunFormatting` / `TextRunData` and emits one
`MathInlineObject` (§3) for every run whose style has `MathFormatting = true`.

## 3. Math text run payload

The `TextRunData` entry for a math run is a property set with the following
properties. The table notes which are required for which `MathInlineObjectType`
values; see §6 for per-type detail.

| Property | PropertyID | Type | Meaning |
|---|---|---|---|
| `MathInlineObjectType` | `0x1400344F` | `u32` | Discriminator — one of the values in §5. If absent, treat as `0` (`SimpleText`). |
| `MathInlineObjectCount` | `0x14003450` | `u32` | Number of arguments (= the `pcObjects` output of `ITextRange2::GetInlineObject`). For fixed-arity types it MUST equal the count from the table in §6. For variable-arity types (`BracketsWithSeps`, `EquationArray`, `Matrix`) it gives the runtime argument count. Defaults to `0` when absent. |
| `MathInlineObjectCol` | `0x0C003451` | `u8` | Column count in `EquationArray` / `Matrix`. Required for those types and meaningless otherwise. |
| `MathInlineObjectAlign` | `0x0C003452` | `u8` | Type-specific packed bitfield or enum. See §6 for per-type decoding. For "no-align" types (§6.2) this property MUST be absent. |
| `MathInlineObjectChar` | `0x10003453` | `u16` | Primary character. The 16-bit value is interpreted as a single UTF-16 code unit and converted to the corresponding `char`. |
| `MathInlineObjectChar1` | `0x10003454` | `u16` | Secondary character, typically a closing bracket for `Brackets` / `BracketsWithSeps`. |
| `MathInlineObjectChar2` | `0x10003455` | `u16` | Tertiary character, typically a separator for `BracketsWithSeps`. |

### 3.1 Character decoding

For each of `MathInlineObjectChar`, `MathInlineObjectChar1`, `MathInlineObjectChar2`:

1. Read the value as a little-endian `u16`.
2. Treat the resulting code unit as a UTF-16 string of length 1.
3. Take the first Unicode scalar of that string as the resulting `char`.

A value that is an unpaired surrogate or otherwise invalid as standalone UTF-16
MUST be reported as a malformed file. Implementations MUST NOT silently substitute a
replacement character.

## 4. In-band token markers

The plain-text substring covered by a math text run is not just the operator's
glyphs: it embeds the operator's *arguments* using three private-use Unicode
scalars as a serial token stream. The operator's `MathInlineObject` (§3) is paired
with each marker by index (the i-th marker shares the i-th run's `MathInlineObject`).

| Token | Code point | Meaning |
|---|---|---|
| `START` | `U+FDD0` | Begin a math operator. The accompanying `MathInlineObject` describes the operator. |
| `SEP` | `U+FDEE` | Argument separator within the most-recently-opened operator. The accompanying `MathInlineObject` MAY be a copy of the operator's start object (its `object_type` is what the lexer needs to match the start). |
| `END` | `U+FDEF` | End the most-recently-opened operator. As with `SEP`, the `object_type` of the accompanying object MUST match the corresponding `START`. |

These code points are taken from a Unicode "non-character" range and have no glyph;
they exist only to delimit operator nesting in-band with surrounding plain text.

The lexer in §7 consumes the run text linearly. Adjacent literal text and a single
marker may share one run substring — i.e. the substring `"...END"` is treated as the
text `"..."` followed by the `END` token, and `"START..."` as a `START` token
followed by the text `"..."`. A given substring contains at most one marker.

### 4.1 Run grammar

Let `R = (text₀, obj₀), (text₁, obj₁), …` be the list of (text, `MathInlineObject`)
pairs for the math runs of one paragraph, in document order. The token stream
produced by the lexer satisfies:

```
math-stream := op*
op          := text                                   ; literal characters
            |  START arg-list END                     ; a math operator
arg-list    := arg (SEP arg)*                         ; operator body
arg         := op*
```

Token types match by their accompanying `MathInlineObject.object_type`:

- A `START` for object type `T` MUST be closed by an `END` for the same `T`.
- All `SEP` tokens within an operator MUST carry the same `T` as its `START`.
- The number of `arg` clauses between `START(T)` and `END(T)` MUST equal
  `obj.arg_count` for variable-arity types and the fixed count from §6 for the rest.

A conformant parser MUST reject a stream that violates any of these constraints.

## 5. MathInlineObjectType values

The discriminant in `MathInlineObjectType` follows the Win32 RichEdit `OBJECTTYPE`
enumeration in `[tom.h]`, plus one OneNote-specific extension.

| Name | Value | Args | Description |
|---|---|---|---|
| `SimpleText` | `0` | 0 | Not an inline operator; the run renders as ordinary text. Never appears at the head of a `START` token — runs of this type carry plain text only. |
| `Accent` | `10` | 1 | Math accent (e.g. hat, bar, dot) over a single argument. `char` selects the accent glyph. |
| `Box` | `11` | 1 | Abstract box wrapper with packed display attributes. See §6.3.1. |
| `BoxedFormula` | `12` | 1 | Encloses the argument in a rectangle, optionally with strike/hide flags (§6.3.2). |
| `Brackets` | `13` | 1 | Encloses the argument with delimiters `char` (open) and `char1` (close). |
| `BracketsWithSeps` | `14` | n | As `Brackets`, with `char2` used as separator between sub-arguments. |
| `EquationArray` | `15` | n | Column of `n` aligned equations. `column` gives the column count; align via §6.3.4. |
| `Fraction` | `16` | 2 | Fraction (numerator / denominator). `char` may be `U+2298` to mark a small/skewed fraction (§6.3.5). |
| `FunctionApply` | `17` | 2 | Function application (e.g. `sin(x)`). |
| `LeftSubSup` | `18` | 3 | Pre-script: `(sub, sup, body)`. Renders subscript and superscript to the *left* of the base. |
| `LowerLimit` | `19` | 2 | Second argument is rendered below the first (e.g. `lim_{x→0}`). |
| `Matrix` | `20` | n | Matrix. `column` is the column count; `char` selects bracket style (§6.3.6); align via §6.3.7. |
| `Nary` | `21` | 3 | General n-ary expression (∑, ∏, ∫…). `char` is the operator glyph. Three arguments: `(sub, sup, body)`. Align is a packed bitfield (§6.3.8). |
| `OpChar` | `22` | 0 | Internal-use no-build operator character. Carries no body; renderers may emit `char` as plain text. |
| `Overbar` | `23` | 1 | Overscores the argument. |
| `Phantom` | `24` | 1 | Special spacing — invisible argument that still occupies space. `char` selects the phantom kind (§6.3.9); align is bitflags (§6.3.10). |
| `Radical` | `25` | 2 | Two arguments: `(degree, body)`. The first is the index (empty for square root). |
| `SlashedFraction` | `26` | 2 | Skewed / built-up linear fraction. `char` may be `U+2215` to mark a linear fraction (§6.3.11). |
| `Stack` | `27` | 2 | Two arguments stacked vertically with no divide bar. |
| `StretchStack` | `28` | 1 | Stretches a character (`char`) horizontally over or under the argument. Position selected by `align` (§6.3.12). |
| `Subscript` | `29` | 2 | `(body, sub)`. |
| `SubSup` | `30` | 3 | `(body, sub, sup)`. |
| `Superscript` | `31` | 2 | `(body, sup)`. |
| `Underbar` | `32` | 1 | Underscores the argument. |
| `UpperLimit` | `33` | 2 | Second argument is rendered above the first. |
| `PlainText` | `0x90000000` | 0 | OneNote-specific extension; not in `[tom.h]`. Marks a math text run that should be rendered as plain text inside a math context. Never appears at the head of a `START` token — like `SimpleText`, runs of this type carry plain text only. |

Values not listed in this table MUST be rejected as malformed.

## 6. Per-type semantics

### 6.1 Argument order

The arguments listed below correspond to the `arg-list` produced by the lexer (§4)
between an operator's `START` and `END`. Arguments are parsed left-to-right; their
names below correspond to the position of each `arg` clause, with separator
indicating boundaries.

| Type | Args | Order |
|---|---|---|
| `Accent` | 1 | `(body)` |
| `Box` | 1 | `(body)` |
| `BoxedFormula` | 1 | `(body)` |
| `Brackets` | 1 | `(body)` |
| `BracketsWithSeps` | n | `(seg₀, seg₁, …, seg_{n-1})` |
| `EquationArray` | n | `(row₀, row₁, …, row_{n-1})` |
| `Fraction` | 2 | `(num, den)` |
| `FunctionApply` | 2 | `(func, body)` |
| `LeftSubSup` | 3 | `(sub, sup, body)` |
| `LowerLimit` | 2 | `(body, limit)` |
| `Matrix` | n | row-major; `n / column` rows of `column` cells each. The last row MAY be padded with empty cells if `n` is not divisible by `column`. |
| `Nary` | 3 | `(sub, sup, body)` |
| `OpChar` | 0 | — |
| `Overbar` | 1 | `(body)` |
| `Phantom` | 1 | `(body)` |
| `Radical` | 2 | `(degree, body)` (degree may be empty for square roots) |
| `SlashedFraction` | 2 | `(num, den)` |
| `Stack` | 2 | `(num, den)` |
| `StretchStack` | 1 | `(body)` |
| `Subscript` | 2 | `(body, sub)` |
| `SubSup` | 3 | `(body, sub, sup)` |
| `Superscript` | 2 | `(body, sup)` |
| `Underbar` | 1 | `(body)` |
| `UpperLimit` | 2 | `(body, limit)` |

### 6.2 Types that MUST NOT carry align data

For the following object types, `MathInlineObjectAlign` MUST be absent. A
conformant parser MUST reject the run if the property is present:

`Accent`, `FunctionApply`, `LeftSubSup`, `LowerLimit`, `Overbar`, `Radical`,
`Stack`, `Subscript`, `Superscript`, `Underbar`, `UpperLimit`, `Fraction`.

For all other types, `MathInlineObjectAlign` is optional unless explicitly required
in §6.3.

### 6.3 Type-specific encoding

The remaining subsections detail the layout of `align` (when used) and the
discriminator role of `char` / `char1` / `char2` for each type.

#### 6.3.1 Box (`align`)

`align` is a packed `u8` containing four non-overlapping fields. Each is decoded by
masking the value with the field's bit pattern; unset bits in a field default to the
field's `0` value.

| Field | Mask / values | Meaning |
|---|---|---|
| `BoxAlignment` | bit 0 (`0` = Baseline, `1` = Center) | Vertical alignment of the body within the box. |
| `BoxSpace` | values `0`, `4`, `8`, `12`, `16`, `20`, `24` | Spacing class: `0` = Default, `4` = Unary, `8` = Binary, `12` = Relational, `16` = Skip, `20` = Ord, `24` = Differential. |
| `BoxSize` | values `0`, `32`, `64` | `0` = Text, `32` = Script, `64` = ScriptScript. |
| `BoxFlags` | bit 7 = `NoBreak` | If set, the box is a no-break group. |

`MathInlineObjectChar` is unused for `Box`.

#### 6.3.2 BoxedFormula (`align`)

`align` is a `u8` bitflag. Multiple bits MAY be set simultaneously:

| Bit value | Name | Meaning |
|---|---|---|
| `0x01` | `BoxHideTop` | Hide the top edge of the box. |
| `0x02` | `BoxHideBottom` | Hide the bottom edge. |
| `0x04` | `BoxHideLeft` | Hide the left edge. |
| `0x08` | `BoxHideRight` | Hide the right edge. |
| `0x10` | `BoxStrikeH` | Horizontal strike-through. |
| `0x20` | `BoxStrikeV` | Vertical strike-through. |
| `0x40` | `BoxStrikeTLBR` | Diagonal strike top-left → bottom-right. |
| `0x80` | `BoxStrikeBLTR` | Diagonal strike bottom-left → top-right. |

#### 6.3.3 Brackets / BracketsWithSeps (`align`, `char`, `char1`, `char2`)

`MathInlineObjectChar` is the opening delimiter glyph (e.g. `(`, `[`, `{`).
`MathInlineObjectChar1` is the closing delimiter glyph. Either MAY be absent — an
absent value means "no delimiter on that side".

For `BracketsWithSeps`, `MathInlineObjectChar2` is the separator glyph and MUST be
present; absence is a malformed run.

`align`, when present, is a `u8` enum:

| Value | Name | Meaning |
|---|---|---|
| `64` | `DontGrow` | Delimiters keep their natural size. |
| `32` | `TeXbig` | Delimiters drawn at TeX `\big` size. |
| `96` | `TeXBig` | TeX `\Big`. |
| `160` | `TeXbigg` | TeX `\bigg`. |
| `224` | `TeXBigg` | TeX `\Bigg`. |

The "natural" sizes correspond to `1.25^k em` for `k ∈ {0..4}` matching the order
above.

#### 6.3.4 EquationArray (`align`, `column`)

`MathInlineObjectCol` MUST be set; it gives the column count (typically `1` —
equation arrays are usually single-column with multiple rows).

`align`, when present, is a `u8` enum:

| Value | Name |
|---|---|
| `0` | `EqArrayLayoutWidth` |
| `4` | `EqArrayAlignTopRow` |
| `12` | `EqArrayAlignBottomRow` |

Inside an `EquationArray` row, an `&` character (`U+0026`) acts as an alignment
mark, equivalent to TeX `\&`. Implementations SHOULD treat it as a column-alignment
indicator rather than a literal ampersand.

#### 6.3.5 Fraction (`char`)

| `char` | Meaning |
|---|---|
| absent | Built-up fraction (numerator over denominator with bar). |
| `U+2298` (⊘) | Small / skewed fraction. |

`align` MUST be absent.

#### 6.3.6 Matrix bracket selector (`char`)

`MathInlineObjectChar` MUST be set on a `Matrix` and acts as the bracket-style
selector. The accepted code points are taken from the Enclosed Alphanumerics and
Geometric Shapes blocks:

| `char` | Brackets |
|---|---|
| `U+25A0` (■) | None (bare matrix). |
| `U+24A8` (Ⓘ) | Parentheses `( )`. |
| `U+24B1` (Ⓡ) | Vertical bars `\| \|`. |
| `U+24A9` (Ⓙ) | Double vertical bars `‖ ‖`. |

Other values MUST be rejected as malformed.

#### 6.3.7 Matrix (`align`, `column`)

`MathInlineObjectCol` MUST be set. `align`, when present, is a `u8` enum:

| Value | Name |
|---|---|
| `0` | `MatrixAlignCenter` |
| `1` | `MatrixAlignTopRow` |
| `3` | `MatrixAlignBottomRow` |
| `8` | `ShowMatPlaceHldr` (render `□` placeholders for empty cells) |

#### 6.3.8 Nary (`align`, `char`)

`MathInlineObjectChar` MUST be set; it is the n-ary operator glyph (∑ U+2211,
∏ U+220F, ∫ U+222B, …).

When present, `align` is a packed `u8` decoded into three sub-fields:

| Sub-field | Mask | Values |
|---|---|---|
| `NAryAlignment` | `align & 0x03` | `0` = LimitsDefault, `1` = LimitsUnderOver, `2` = LimitsSubSup, `3` = UpperLimitAsSuperScript |
| `NAryOptions` (bitflags) | `align & 0x1C` | `0x04` = LimitsOpposite, `0x08` = ShowLLimPlaceHldr, `0x10` = ShowULimPlaceHldr |
| `NAryFlags` | `align & 0xC0` | `0x40` = DontGrowWithContent, `0x80` = GrowWithContent (the two are mutually exclusive) |

`LimitsOpposite` swaps the rendered positions of `sub` and `sup`. `ShowLLimPlaceHldr`
and `ShowULimPlaceHldr` indicate that an empty `sub` / `sup` should still render a
placeholder glyph.

#### 6.3.9 Phantom kind (`char`)

`MathInlineObjectChar` MUST be set on `Phantom` and acts as the kind selector. The
selector code points are drawn from the Miscellaneous Symbols and Arrows block:

| `char` | Kind | Implicit dimensions zeroed |
|---|---|---|
| `U+27E1` (⟡) | `FullOrCustom` | None — see `align`. |
| `U+2B04` (⬄) | `HorizontalPhantom` | ascent and descent |
| `U+21F3` (⇳) | `VerticalPhantom` | width |
| `U+2B06` (⬆) | `AscentSmash` | ascent |
| `U+2B07` (⬇) | `DescentSmash` | descent |
| `U+2B0C` (⬌) | `HorizontalSmash` | width |
| `U+2B0D` (⬍) | `VerticalSmash` | ascent and descent |

Other values MUST be rejected as malformed.

#### 6.3.10 Phantom display (`align`)

When `align` is present on a `Phantom`, it is a `u8` bitflag value combining the
following bits. Multiple bits MAY be set simultaneously.

| Bit | Name | Meaning |
|---|---|---|
| `0x01` | `PhantomShow` | The body is rendered visibly (overrides the default invisibility implied by `kind`). |
| `0x02` | `PhantomZeroWidth` | Force the phantom's width to zero. |
| `0x04` | `PhantomZeroAscent` | Force the phantom's ascent to zero. |
| `0x08` | `PhantomZeroDescent` | Force the phantom's descent to zero. |
| `0x10` | `PhantomTransparent` | Render the body in transparent ink (useful when combined with `PhantomShow`). |

The bits in `align` *augment* the implicit zeroing implied by `kind` (§6.3.9); they
do not replace it. For `PhantomKind::AscentSmash` for example, the implementation
behaves as if `PhantomZeroAscent` is set whether or not the bit appears in `align`.

#### 6.3.11 SlashedFraction (`char`)

| `char` | Meaning |
|---|---|
| absent | Built-up slashed fraction (skewed). |
| `U+2215` (∕) | Linear fraction (`a/b` rendered inline, no superscript/subscript styling). |

`align` MUST be absent.

#### 6.3.12 StretchStack (`align`, `char`)

`MathInlineObjectChar` MUST be set; it is the stretched character.

`align` is a `u8` enum (defaults to `0` if absent):

| Value | Name | Meaning |
|---|---|---|
| `0` | `CharBelow` | The stretched `char` is drawn below the body. |
| `1` | `CharAbove` | The stretched `char` is drawn above the body. |
| `2` | `BaseBelow` | The body is drawn below the `char`. |
| `3` | `BaseAbove` | The body is drawn above the `char`. |

#### 6.3.13 SubSup (`align`)

`align`, when present, is a `u8` enum. Currently only one value is defined:

| Value | Name |
|---|---|
| `1` | `SubSupAlign` |

#### 6.3.14 Accent / Overbar / Underbar / LowerLimit / UpperLimit / Stack / Radical / FunctionApply / LeftSubSup / Subscript / Superscript

These types carry no `align` information (§6.2). Their `char*` fields are unused
*except* `Accent`, which carries the accent glyph in `MathInlineObjectChar`.

## 7. Tokenization (informative)

A reference lexer for the `(text, MathInlineObject)` pair stream:

```
input: queue of (text, object) pairs
output: token stream

repeat until input is empty:
    (text, object) := input.dequeue()

    if text == "":
        continue

    if text == U+FDD0:                        ; bare START
        emit Start(object)
    else if text == U+FDEE:                   ; bare SEP
        emit Sep(object.object_type)
    else if text == U+FDEF:                   ; bare END
        emit End(object.object_type)
    else if text begins with U+FDD0:
        push (text after U+FDD0, object) back to front of input
        emit Start(object)
    else if text ends with U+FDEE:
        push (U+FDEE, object) to front of input
        emit Text(text without trailing U+FDEE)
    else if text ends with U+FDEF:
        push (U+FDEF, object) to front of input
        emit Text(text without trailing U+FDEF)
    else:
        emit Text(text)

at EOF, emit Eof
```

Trailing markers are split off; leading markers consume the leading character only.
Adjacent non-marker text is left intact. The token stream is then parsed by the
recursive grammar in §4.1.

## 8. Pairing math runs with text

The math run array `M` (the sequence of `MathInlineObject`s emitted by the parser)
corresponds 1:1 with the *math-formatted runs* among the rich text paragraph's runs.
Specifically:

1. Walk `RichTextNode.TextRunFormatting` (`[MS-ONE]` §2.2.77) in order; let `T_i` be
   the `i`-th paragraph-style object referenced.
2. Walk `RichTextNode.TextRunData` (`[MS-ONE]` §2.2.78) in order; let `D_i` be the
   `i`-th `TextRunData` entry. The arrays `TextRunFormatting` and `TextRunData`
   MUST have the same length.
3. For every index `i` for which `T_i.MathFormatting == true`:
   - Parse `D_i` as the property set in §3.
   - Emit one `MathInlineObject` into `M` paired with the run text from
     `RichTextNode.TextRunIndex` (`[MS-ONE]` §2.2.76).
4. Feed the `(text_i, M_i)` pair sequence to the lexer in §7 and to the parser in
   §4.1 to recover the operator tree.

A run for which `T_i.MathFormatting == true` and `T_i.text_run_is_embedded_object`
(`TextRunIsEmbeddedObject`, PropertyID `0x08001E22`) are *both* true is malformed.

## 9. Property and JCID quick reference

| Name | Value | Layout |
|---|---|---|
| `MathFormatting` | `0x08003401` | bool (boolean payload in ID) |
| `MathInlineObjectType` | `0x1400344F` | u32 |
| `MathInlineObjectCount` | `0x14003450` | u32 |
| `MathInlineObjectCol` | `0x0C003451` | u8 |
| `MathInlineObjectAlign` | `0x0C003452` | u8 |
| `MathInlineObjectChar` | `0x10003453` | u16 |
| `MathInlineObjectChar1` | `0x10003454` | u16 |
| `MathInlineObjectChar2` | `0x10003455` | u16 |
| `TextRunIsEmbeddedObject` | `0x08001E22` | bool |
| `TextRunData` | `0x40003499` | nested property-value array |
| `TextRunFormatting` | `0x24001E13` | ObjectIDs |
| `TextRunIndex` | `0x1C001E12` | byte vector |

There is no dedicated JCID for math inline objects; the payload lives inside the
parent rich-text node's `TextRunData` property and the parent JCID is
`jcidRichTextNode = 0x0006000E` (`[MS-ONE]` §2.1.13).

### 9.1 Reserved Unicode code points

| Code point | Role |
|---|---|
| `U+FDD0` | Math operator `START` marker (§4). |
| `U+FDEE` | Math operator argument `SEP` marker (§4). |
| `U+FDEF` | Math operator `END` marker (§4). |
| `U+2061` | Function application invisible operator. Treated as an operator character (`<mo>`) when classifying literal math text. |
| `U+2298` | Discriminator for small/skewed `Fraction` (§6.3.5). |
| `U+2215` | Discriminator for linear `SlashedFraction` (§6.3.11). |
| `U+25A0` | `Matrix` bracket selector: none (§6.3.6). |
| `U+24A8` | `Matrix` bracket selector: parentheses (§6.3.6). |
| `U+24B1` | `Matrix` bracket selector: vertical bars (§6.3.6). |
| `U+24A9` | `Matrix` bracket selector: double vertical bars (§6.3.6). |
| `U+27E1` | `Phantom` kind: full or custom (§6.3.9). |
| `U+2B04` | `Phantom` kind: horizontal phantom (§6.3.9). |
| `U+21F3` | `Phantom` kind: vertical phantom (§6.3.9). |
| `U+2B06` | `Phantom` kind: ascent smash (§6.3.9). |
| `U+2B07` | `Phantom` kind: descent smash (§6.3.9). |
| `U+2B0C` | `Phantom` kind: horizontal smash (§6.3.9). |
| `U+2B0D` | `Phantom` kind: vertical smash (§6.3.9). |
| `U+2145`, `U+2146` | "Double-struck operator" letters that some renderers remap to `U+1D437` / `U+1D451`. |
| `U+1D400`–`U+1D7FF` | Mathematical Alphanumeric Symbols block. The classification of letters in this range as bold / italic / script / fraktur / etc. follows Unicode subblocks; this is a renderer concern, not part of the on-disk format. |

## 10. References

- `[MS-ONE]` — Microsoft OneNote File Format. Source of `MathFormatting`,
  `RichTextNode`, and the parallel-array text-run model.
- `[MS-ONESTORE]` — Microsoft OneNote Revision Store File Format. Source of the
  `PropertyID` / `PropertySet` framing.
- `[tom.h]` — Win32 Text Object Model header, defining the `OBJECTTYPE`
  enumeration and the `ITextRange2::GetInlineObject` parameter semantics.
- `ITextRange2::GetInlineObject` —
  https://learn.microsoft.com/en-us/windows/win32/api/tom/nf-tom-itextrange2-getinlineobject
- Murray Sargent, *OfficeMath* blog series —
  https://learn.microsoft.com/en-us/archive/blogs/murrays/officemath . Source of
  the `U+FDD0` / `U+FDEE` / `U+FDEF` token convention.
- Mathematical Alphanumeric Symbols (Unicode block U+1D400–U+1D7FF), Letterlike
  Symbols (U+2100–U+214F), Mathematical Operators (U+2200–U+22FF), Miscellaneous
  Symbols and Arrows (U+2B00–U+2BFF). Used by literal-character classification in
  math text.
