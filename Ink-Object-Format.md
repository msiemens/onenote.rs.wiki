> ℹ️ **Disclaimer:** This document is UNOFFICIAL. It is neither related to nor endorsed by Microsoft in any way. Use this document at your own risk.

# Ink Object Format

This document specifies the on-disk representation of OneNote ink (handwriting and
drawing) objects as understood by the `onenote.rs` parser. It is a reverse-engineered
companion to `[MS-ONE]` and `[MS-ONESTORE]`: none of the property identifiers, JCID
values, or substructures described here appear in the published Microsoft
specifications. All field names follow the names used in the source code; numeric
values are taken from the parser implementation and corroborated by sample files.

Where a field's semantics are uncertain, the text says so explicitly.

## 1. Conventions

- All multi-byte integers are little-endian unless stated otherwise.
- `[MS-ONE]` and `[MS-ONESTORE]` refer to the published Microsoft specifications.
- A *property set* is the structure defined in `[MS-ONESTORE]` §2.6.7. Each property
  set is identified by its JCID (`[MS-ONE]` §2.1.5) and contains a list of
  `(PropertyID, value)` pairs (`[MS-ONESTORE]` §2.6.6).
- A `PropertyID` value is a 32-bit integer whose layout is specified by
  `[MS-ONESTORE]` §2.6.6: the low 26 bits identify the property, bits 26-30 are the
  type, and bit 31 is a Boolean payload. Values listed below are full 32-bit values.
- An `ExGuid` is the 20-byte structure defined in `[MS-ONESTORE]` §2.2.1.
- `ObjectID(p)`, `Object(p)`, `f32(p)`, `u8(p)`, `u32(p)`, `bool(p)` denote the value
  of property `p` decoded as the corresponding `PropertyType` (`[MS-ONESTORE]`
  §2.6.6). For brevity, "property `p` is set" means an entry for `p` exists in the
  surrounding property set.

## 2. Object hierarchy

A complete ink object is built from four nested property sets and one auxiliary
binary blob:

```
InkContainer (jcid 0x00060014)
└── InkData (ObjectID) → InkDataNode (jcid 0x0002003B)
    ├── InkStrokes (ObjectIDs) → InkStrokeNode (jcid 0x00020047)
    │                            ├── InkPath: signed multi-byte integer stream
    │                            └── InkStrokeProperties (ObjectID)
    │                                → StrokePropertiesNode (jcid 0x00120048)
    │                                  └── InkDimensions: 32-byte-per-entry array
    └── InkBoundingBox: 4 × u32 (optional)
```

Section 3 specifies each property set. Section 4 specifies the binary stream formats
that appear inside individual properties.

## 3. Property sets

### 3.1 InkContainer (jcid `0x00060014`)

Top-level object that anchors an ink object to its parent (a page outline element,
table cell, or rich-text paragraph). The container carries layout information and a
single reference to the actual ink data.

| Property | PropertyID | Type | Optional | Meaning |
|---|---|---|---|---|
| `LastModifiedTime` | `0x14001D7A` | `Time` (4-byte timestamp, `[MS-ONE]` §2.3.1) | yes | Last modification timestamp. |
| `OffsetFromParentHoriz` | `0x14001C14` | `f32` | yes | Horizontal offset from the parent in half-inch increments (matches `[MS-ONE]` §2.3.18). |
| `OffsetFromParentVert` | `0x14001C15` | `f32` | yes | Vertical offset from the parent in half-inch increments (matches `[MS-ONE]` §2.3.19). |
| `InkData` | `0x20003415` | `ObjectID` | yes | Reference to an `InkDataNode`. If absent, the container has no strokes and the parser SHOULD return an empty ink object. |
| `InkScalingX` | `0x14001C46` | `f32` | yes | X-axis scaling factor applied to the integer X coordinates of every contained stroke and to the bounding box. Defaults to `1.0`. |
| `InkScalingY` | `0x14001C47` | `f32` | yes | Y-axis scaling factor. Defaults to `1.0`. |

### 3.2 InkDataNode (jcid `0x0002003B`)

Holds the list of strokes belonging to one ink container plus an optional bounding
box in raw (pre-scaling) units.

| Property | PropertyID | Type | Optional | Meaning |
|---|---|---|---|---|
| `InkStrokes` | `0x24003416` | `ObjectIDs` (vector) | **no** | Ordered list of `InkStrokeNode` references. MUST be present and SHOULD be non-empty. |
| `InkBoundingBox` | `0x1C003418` | byte vector | yes | If present, MUST be exactly 16 bytes encoding four little-endian `u32` values: `x_min`, `y_min`, `x_max`, `y_max` in raw stroke-coordinate units. Other lengths MUST be ignored. |

The displayable bounding box is computed as:

```
bb.x      = x_min  · ink_scaling_x
bb.y      = y_min  · ink_scaling_y
bb.width  = (x_max - x_min) · ink_scaling_x
bb.height = (y_max - y_min) · ink_scaling_y
```

### 3.3 InkStrokeNode (jcid `0x00020047`)

A single stroke as a stream of integer coordinates per dimension, plus a reference to
the per-stroke style.

| Property | PropertyID | Type | Optional | Meaning |
|---|---|---|---|---|
| `InkPath` | `0x1C00340B` | byte vector | **no** | Multi-byte-encoded signed integer stream (see §4.1). Decoded length MUST be a multiple of `len(StrokePropertiesNode.InkDimensions)`. |
| `InkBias` | `0x0C00341C` | `u8` | yes | Stroke classification: `0` = handwriting, `1` = drawing, `2` = both. Other values MUST be rejected. If absent the parser SHOULD default to `2` (both). |
| `LanguageID` | `0x14001C3B` | `u32` | yes | Locale identifier (`[MS-ONE]` §2.3.6) that applies when `InkBias = Handwriting`. Implementations SHOULD ignore it for non-handwriting strokes. |
| `InkStrokeProperties` | `0x20003409` | `ObjectID` | **no** | Reference to a `StrokePropertiesNode`. |

#### 3.3.1 Stroke coordinate decoding

Let `D = StrokePropertiesNode.InkDimensions` be the dimension array (§3.4.1) and let
`P` be the decoded `InkPath` integer sequence. Then:

- `len(P)` MUST be divisible by `len(D)`.
- `S = len(P) / len(D)` is the number of samples in the stroke.
- Sample `i` of dimension `j` is `P[j · S + i]` — i.e. the stream is laid out
  dimension-first (all of dimension 0, then all of dimension 1, …).
- The X coordinate of point `i` is `P[idx_x · S + i] · ink_scaling_x` where `idx_x` is
  the position in `D` of the entry whose `id` equals
  `{598a6a8f-52c0-4ba0-93af-af357411a561}` (the Tablet PC `STROKE_GUID_X`).
- Y coordinates are decoded from the entry whose `id` equals
  `{b53f9f75-04e0-4498-a7ee-c30dbb5a9011}` (`STROKE_GUID_Y`), using `ink_scaling_y`.
- Implementations MAY also decode pressure, tilt, time, etc. from the remaining
  dimensions when present; the parser currently exposes only X/Y.

### 3.4 StrokePropertiesNode (jcid `0x00120048`)

Per-stroke pen and rendering attributes.

| Property | PropertyID | Type | Optional | Meaning |
|---|---|---|---|---|
| `InkAntialised` | `0x8000340E` | `bool` | yes | Whether the stroke is rendered with anti-aliasing. Default `false`. (Spelling matches the on-disk property name.) |
| `InkFitToCurve` | `0x80003410` | `bool` | yes | Whether the stroke is smoothed to a Bézier curve. Default `false`. |
| `InkIgnorePressure` | `0x08003411` | `bool` | yes | If `true`, pen-pressure samples MUST NOT modulate stroke width. Default `false`. |
| `InkPenTip` | `0x0C003412` | `u8` | yes | Pen tip shape. Empirically: `0` = round, `1` = rectangle. Other values are reserved. |
| `InkRasterOperation` | `0x0C003413` | `u8` | yes | Win32 raster operation used during ink composition. Values match the Tablet PC `INKMETRIC_RASTER_OPERATION` enum. |
| `InkTransparency` | `0x0C003414` | `u8` | yes | Alpha; `0` is fully translucent and `255` is fully opaque (inverse of HTML/CSS). |
| `InkHeight` | `0x1400340C` | `f32` | **no** | Pen-tip height in HIMETRIC units (1 unit = 0.01 mm). |
| `InkWidth` | `0x1400340D` | `f32` | **no** | Pen-tip width in HIMETRIC units. |
| `InkColor` | `0x1400340F` | `u32` | yes | 32-bit packed RGBA color in the form `0xAARRGGBB` (alpha in the high byte). When absent the parser MUST treat the stroke as black, fully opaque. |
| `InkDimensions` | `0x1C00340A` | byte vector | yes | Dimension descriptor array (§3.4.1). MUST be present whenever `InkPath` decodes to more than zero values. |

#### 3.4.1 InkDimensions

`InkDimensions` is a packed array of fixed-size 32-byte entries. The total length
MUST be a multiple of 32; trailing partial entries MUST be ignored.

```
+0   GUID                id           (16 bytes; mixed-endian per [MS-DTYP] GUID)
+16  u32                 limit_lower  (signed; lower clamp on this dimension's samples)
+20  u32                 limit_upper  (signed; upper clamp)
+24  u8[8]               reserved     (consumed but not interpreted)
```

The `id` field is a Tablet PC `PACKET_PROPERTY` GUID. Known values used by OneNote:

| GUID | Meaning |
|---|---|
| `{598a6a8f-52c0-4ba0-93af-af357411a561}` | X coordinate (`STROKE_GUID_X`). |
| `{b53f9f75-04e0-4498-a7ee-c30dbb5a9011}` | Y coordinate (`STROKE_GUID_Y`). |
| `{1d6cb91e-2fd9-4e7f-9dca-bb8d29e91e74}` | Pen-pressure sample (`STROKE_GUID_NORMAL_PRESSURE`). Optional. |

Other Tablet PC packet GUIDs (button state, tilt, time, twist, etc.) MAY appear and
MUST be skipped silently if unsupported; their corresponding slice in `InkPath` MUST
still be accounted for when computing `S = len(P) / len(D)`.

## 4. Binary stream formats

### 4.1 `InkPath` multi-byte signed integer encoding

The decoded `InkPath` byte vector is a multi-byte-encoded signed integer stream as
described in `[MS-ISF]` (sections *Multi-byte Encoding of Signed Numbers* and *Sizes
of Tags and Numbers*).

Decoding an unsigned 64-bit value:

```
value := 0
shift := 0
loop over consecutive input bytes b:
  value := value | ((b & 0x7F) << shift)
  shift := shift + 7
  break if (b & 0x80) == 0
  abort if more than 10 bytes have been consumed (would exceed 64-bit width)
```

Decoding the entire stream:

1. Decode one unsigned varint `raw_length`.
2. Set `length := raw_length >> 1` (the low bit is unused for this stream).
3. Decode `length` further varints into a vector `U`.
4. Convert each `u` in `U` to signed:
   - `magnitude := u >> 1`
   - `result   := -magnitude` if `(u & 1) == 1` else `+magnitude`

The resulting `i64` vector is the input `P` referenced by §3.3.1.

### 4.2 `InkBoundingBox`

16 bytes, four little-endian `u32` values: `x_min`, `y_min`, `x_max`, `y_max` in the
raw (pre-scaling) coordinate space defined by the `InkDimensions` `STROKE_GUID_X` /
`STROKE_GUID_Y` entries.

## 5. Embedded inline-ink runs in rich text

Ink can also appear *inside* a rich-text paragraph as an inline run rather than as a
free-floating outline child. The container in that case is referenced from the
paragraph's `TextRunDataObject` array (`[MS-ONE]` §2.2.77) instead of the outline,
and its discriminator is the surrounding text run's `EmbeddedObjectType` (`PropertyID
0x14003457`):

| `EmbeddedObjectType` value | Meaning |
|---|---|
| absent (property not set) | Full embedded-ink object — the entry in `TextRunDataObject` references an `InkDataNode` (§3.2). The accompanying `EmbeddedInk*` properties on the run carry the display rectangle. |
| `0x00020026` | Inline space ("ink space"). No object reference; the run carries only `EmbeddedInkSpaceWidth` / `EmbeddedInkSpaceHeight` to size the gap. |
| `0x00020027` | Inline line break ("ink end-of-line"). No payload other than the marker. |

### 5.1 Inline-ink layout properties (carried on the text run)

| Property | PropertyID | Type | Used by |
|---|---|---|---|
| `EmbeddedInkStartX` | `0x1400349E` | `f32` | full ink |
| `EmbeddedInkStartY` | `0x1400349F` | `f32` | full ink |
| `EmbeddedInkWidth` | `0x140034A0` | `f32` | full ink |
| `EmbeddedInkHeight` | `0x140034A1` | `f32` | full ink |
| `EmbeddedInkOffsetHoriz` | `0x140034A2` | `f32` | full ink |
| `EmbeddedInkOffsetVert` | `0x140034A3` | `f32` | full ink |
| `EmbeddedInkSpaceWidth` | `0x14001C27` | `f32` | ink space |
| `EmbeddedInkSpaceHeight` | `0x14001C28` | `f32` | ink space |

For a full embedded-ink run, all six of `EmbeddedInkStartX/Y`, `EmbeddedInkWidth`,
`EmbeddedInkHeight`, `EmbeddedInkOffsetHoriz`, `EmbeddedInkOffsetVert` SHOULD be set
together; missing values mean the parser should fall back to the bounding box
computed from `InkDataNode.InkBoundingBox`.

For an ink-space run, both `EmbeddedInkSpaceWidth` and `EmbeddedInkSpaceHeight` MUST
be present.

For an ink-line-break run, all of the above MAY be omitted.

### 5.2 Pairing rule

The text-run-level properties (`TextRunIndex`, `TextRunFormatting`, `TextRunData`,
`TextRunDataObject`) describe parallel arrays. Let `i` be the index of an embedded
run within `TextRunFormatting`. Then:

- The corresponding entry in `TextRunData` carries the run's
  `EmbeddedInk*` / `EmbeddedObjectType` properties.
- The corresponding entry in `TextRunDataObject` (if any) references the
  `InkDataNode` for full ink runs only. Ink-space and ink-line-break runs do
  not consume entries in `TextRunDataObject`; an implementation MUST therefore
  track a separate "objects-without-reference" counter and offset into
  `TextRunDataObject` accordingly.

## 6. Known parser deviations

The following parser-implementation oddities are documented for reference; a
spec-conforming implementation should not reproduce them:

- `crates/parser/src/one/property_set/ink_container.rs:28` reads `InkScalingY` from
  `PropertyType::InkScalingX` (typo). Correct behavior is to read property
  `0x14001C47`.
- `crates/parser/src/one/property_set/stroke_properties_node.rs:32-37` swaps
  `InkHeight` and `InkWidth` when assigning to its output struct (`ink_width` is
  populated from `InkHeight` and vice versa).

These are bugs in the parser, not in the format.

## 7. Property ID quick reference

| Name | Value | Layout |
|---|---|---|
| `LastModifiedTime` | `0x14001D7A` | u32 timestamp |
| `OffsetFromParentHoriz` | `0x14001C14` | f32 |
| `OffsetFromParentVert` | `0x14001C15` | f32 |
| `LanguageID` | `0x14001C3B` | u32 |
| `InkBias` | `0x0C00341C` | u8 |
| `InkData` | `0x20003415` | ObjectID |
| `InkDimensions` | `0x1C00340A` | byte vector (32-byte entries) |
| `InkPath` | `0x1C00340B` | byte vector (multi-byte signed) |
| `InkStrokeProperties` | `0x20003409` | ObjectID |
| `InkStrokes` | `0x24003416` | ObjectIDs |
| `InkAntialised` | `0x8000340E` | bool (boolean payload in ID) |
| `InkFitToCurve` | `0x80003410` | bool (boolean payload in ID) |
| `InkIgnorePressure` | `0x08003411` | bool |
| `InkPenTip` | `0x0C003412` | u8 |
| `InkRasterOperation` | `0x0C003413` | u8 |
| `InkTransparency` | `0x0C003414` | u8 |
| `InkHeight` | `0x1400340C` | f32 |
| `InkWidth` | `0x1400340D` | f32 |
| `InkColor` | `0x1400340F` | u32 (`0xAARRGGBB`) |
| `InkScalingX` | `0x14001C46` | f32 |
| `InkScalingY` | `0x14001C47` | f32 |
| `InkBoundingBox` | `0x1C003418` | byte vector (16 bytes) |
| `EmbeddedObjectType` | `0x14003457` | u32 (discriminator) |
| `EmbeddedInkStartX` | `0x1400349E` | f32 |
| `EmbeddedInkStartY` | `0x1400349F` | f32 |
| `EmbeddedInkWidth` | `0x140034A0` | f32 |
| `EmbeddedInkHeight` | `0x140034A1` | f32 |
| `EmbeddedInkOffsetHoriz` | `0x140034A2` | f32 |
| `EmbeddedInkOffsetVert` | `0x140034A3` | f32 |
| `EmbeddedInkSpaceWidth` | `0x14001C27` | f32 |
| `EmbeddedInkSpaceHeight` | `0x14001C28` | f32 |

| JCID name | Value |
|---|---|
| `InkContainer` | `0x00060014` |
| `InkDataNode` | `0x0002003B` |
| `InkStrokeNode` | `0x00020047` |
| `StrokePropertiesNode` | `0x00120048` |

## 8. References

- `[MS-ONE]` — Microsoft OneNote File Format. Used for `LastModifiedTime`,
  `OffsetFromParent*`, `LanguageID`, and the property-set framing.
- `[MS-ONESTORE]` — Microsoft OneNote Revision Store File Format. Used for the
  `PropertyID`, `PropertySet`, and `ObjectID` definitions.
- `[MS-ISF]` — Ink Serialized Format. Source of the multi-byte signed integer
  encoding in §4.1.
- Microsoft Tablet PC `STROKE_GUID_*` packet-property identifiers, defined in the
  Tablet PC API headers (no public Open Specification document).
