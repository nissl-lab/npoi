[![NuGet](https://img.shields.io/nuget/dt/npoi)](https://www.nuget.org/packages/NPOI)
[![Nuget Ranking!](https://img.shields.io/badge/Nuget%20Ranking-282-red.svg)](https://github.com/nissl-lab/npoi/issues/1532)
[![Discord](https://img.shields.io/badge/Chat-Discord-d82679.svg?logo=discord&logoColor=white)](https://discord.gg/rABUseUHme)
[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg?style=flat-square&logo=Apache)](LICENSE)
[![EULA](https://img.shields.io/badge/EULA-OSMF-blue?labelColor=black&color=C9FF30)](https://github.com/nissl-lab/npoi/blob/master/OSMFEULA.txt)
[![traffic](https://api.segment.io/v1/pixel/track?data=ewogICJ3cml0ZUtleSI6ICJBV2NjaWd1UkhKODBuNkJ4WlI4cHRaRzBINzY0RmJObCIsCiAgInVzZXJJZCI6ICJ0b255cXVzIiwKICAiZXZlbnQiOiAiTlBPSSBIb21lcGFnZSIKfQ==
)](#)
[![Github contributors](https://img.shields.io/github/contributors/nissl-lab/npoi?logo=github&label=contributors)](https://github.com/nissl-lab/npoi/graphs/contributors)
<br />

> [!IMPORTANT]
> To ensure the long-term sustainability of this project, a monthly maintenance fee has been introduced.  This fee is required to be paid by all organizations or users of any library from this project who generate revenue. You can pay the fee via [GitHub Sponsors](https://github.com/sponsors/tonyqus).
>
> To enact this, an EULA on binary releases is added to the repo and nuget packages since 2.8.0 that requires payment of the maintenance fee.
>
> For more information on who must pay the fee and other frequently asked questions, please see the [Open Source Maintenance Fee](https://opensourcemaintenancefee.org/consumers/) organisation page.


What's NPOI
===================
This project is the .NET version of Apache POI project. With NPOI, you can read/write Office 2003/2007 files very easily.<br />

<a href="https://trendshift.io/repositories/2110?utm_source=repository-badge&amp;utm_medium=badge&amp;utm_campaign=badge-repository-2110" target="_blank" rel="noopener noreferrer">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://trendshift.io/api/badge/repositories/2110?theme=dark"/>
    <img src="https://trendshift.io/api/badge/repositories/2110" alt="nissl-lab/npoi | Trendshift" width="250" height="55"/>
  </picture>
</a>

Documentation
============

AI agents can start with [llms.txt](llms.txt) for the documentation index,
then read [llms-full.txt](llms-full.txt) for the detailed usage guide and C# examples.
For repository contributions, see [AGENTS.md](AGENTS.md).

[NPOI Official Tutorials](https://www.youtube.com/@codingwithtonyqus)

[Getting Started with NPOI](https://github.com/nissl-lab/npoi/wiki/Getting-Started-with-NPOI)

[How NPOI library succeeds](https://tonyqus.medium.com/how-npoi-succeeds-67ceb7333eb)

[Useful Packages based on NPOI](https://github.com/nissl-lab/npoi/wiki/ORM-on-NPOI)

### Automatic column widths without loading SkiaSharp

If IIS Web Deploy cannot replace `libSkiaSharp.dll` after `AutoSizeColumn` runs,
enable estimated column widths at application startup, before creating any workbooks:

```csharp
AppContext.SetSwitch("NPOI.UseEstimatedColumnWidths", true);
```

The switch applies to automatic column sizing for XLS, XLSX, and streaming XLSX.
The estimate uses font size and text length, so check fit for wide glyphs and
proportional fonts. Other drawing and measurement APIs can still load SkiaSharp.
Restart the application to release any copy of the DLL already loaded.

Sponsors
=================
Thank you for all the sponsors. [Here is the sponsors list](Sponsors.md) 

Advantage of NPOI
=================
a. It's totally free to startups, freelancers, and hobbyists (whose annual revenue is less than $10,000 USD)

b. Cover most features of Excel (cell style, data format, formula and so on)

c. Supported formats: xls, xlsx, docx.

d. Designed to be interface-oriented (take a look at NPOI.SS namespace)

e. Support not only export but also import

f. Real successful cases all over the world

g. Works on both Windows and Linux 

PPTX foundation (XSLF)
======================
The initial `NPOI.XSLF.UserModel` API supports creating an empty transitional
`.pptx` presentation, adding blank slides, and saving and reopening the package:

```csharp
using NPOI.XSLF.UserModel;
using System.IO;

using var presentation = new XMLSlideShow();
presentation.CreateSlide();
presentation.CreateSlide();
using var output = File.Create("blank-slides.pptx");
presentation.Write(output);
```

Use `new XMLSlideShow(inputStream)` or `new XMLSlideShow(opcPackage)` to open an
existing presentation, and `GetSlides()` to access slides in presentation order.
Closing the presentation closes its underlying OPC package. As with the other
OOXML APIs, save to a different file when opening a package from a file path.

The foundation follows the existing OOXML layering: partial PresentationML data
models live in `OpenXmlFormats/Presentation`, while `XMLSlideShow`, `XSLFSlide`,
`XSLFRelation`, and `XSLFFactory` live in `ooxml/XSLF/UserModel`. Packaging uses the
existing OPC implementation. Slides, masters, and layouts share `XSLFSheet`.
`GetSlideMasters()` and `GetSlideLayouts()` follow their XML reference-list order.
`XSLFTheme` exposes read-only theme metadata using the existing DrawingML model.
Unchanged master, layout, and theme parts retain their original bytes; unmodeled
content remains intact when supported sheet models are saved.
Opaque extension children retain their order relative to modeled sheet content,
including extensions preceding common slide data in masters and layouts.

Use a layout from the same presentation to create a slide explicitly:

```csharp
var master = presentation.GetSlideMasters()[0];
var layout = master.GetLayout("Blank");
if (layout == null)
    throw new InvalidOperationException("This master has no layout named Blank.");
var slide = presentation.CreateSlide(layout);
var theme = slide.GetTheme(); // May be null when the master has no theme.
```

Layouts expose `Name` and the PresentationML `Type` string. Slides expose
`GetSlideLayout()`, `GetSlideMaster()`, and `GetTheme()`. The layout must be listed
by a referenced master in the same presentation. Attaching a layout does not
yet copy placeholder shapes or resolve inherited text formatting. Theme editing
is not supported.

Slide lifecycle and page size
----------------------------
`SetSlideOrder(slide, newIndex)` moves a slide to a zero-based position.
`RemoveSlide(index)` removes it from the presentation and returns its wrapper.
Both operations reject opaque children inside the slide-reference list, including
compatibility branches, before mutation; unsupported references are not rewritten.
Remaining slide IDs and relationship IDs are preserved; the extended-properties
slide count is refreshed when saving. Direct low-level slide-list edits must not
leave the user model out of sync before calling these operations.

Removal does not recursively delete layouts, masters, themes, notes, charts,
media, or other dependencies. The removed slide part is also retained if another
package relationship still references it, including a notes back-reference or
an internal link. Changes made through the removed wrapper are not saved.
This conservative behavior can leave orphan parts and does not reclaim space.

Removal is rejected if a custom show or section references the target slide.
Reordering sectioned presentations is not supported yet. Opaque presentation
extensions or alternate content can also block ordering/removal rather than
risking invalid references. Custom-show order is independent of normal slide
order and is not changed by `SetSlideOrder`.

`GetPageSize()` and `SetPageSize(SkiaSharp.SKSize)` use points (1/72 inch), not
pixels. Each dimension must be finite and between 72 and 4032 points inclusive
(914400 through 51206400 EMUs). Setting dimensions selects the `custom` size
type, without scaling shapes or changing notes dimensions:

```csharp
presentation.SetPageSize(new SkiaSharp.SKSize(960, 540));
presentation.SetSlideOrder(presentation.GetSlides()[1], 0);
presentation.RemoveSlide(1);
```

Shape containers
----------------
Slides, layouts, and masters implement `IXSLFShapeContainer`. `GetShapes()`
returns a read-only snapshot of immediate children in XML drawing order.
`XSLFSimpleShape` wraps existing `p:sp` elements, including text-bearing shapes;
`XSLFGroupShape` exposes nested children through the same container API.
Existing identifiers remain unchanged. New IDs reserve the sheet's existing
PresentationML nonvisual identifiers, including nested and alternate content.
Repeated IDs already present in unsupported alternatives are not rewritten.

```csharp
var slide = presentation.CreateSlide();
var shape = slide.CreateAutoShape(NPOI.OpenXmlFormats.Dml.ST_ShapeType.rect);
shape.Name = "Rectangle";
shape.SetAnchor(SkiaSharp.SKRect.Create(36, 36, 180, 90));

var group = slide.CreateGroup();
group.SetAnchor(SkiaSharp.SKRect.Create(300, 36, 240, 180));
group.SetInteriorAnchor(SkiaSharp.SKRect.Create(0, 0, 120, 90));
var child = group.CreateAutoShape(NPOI.OpenXmlFormats.Dml.ST_ShapeType.ellipse);
child.SetAnchor(SkiaSharp.SKRect.Create(12, 12, 60, 45));
```

`GetAnchor()` / `SetAnchor(SKRect)` and the group's `GetInteriorAnchor()` /
`SetInteriorAnchor(SKRect)` use points (1/72 inch), not pixels. A group's child
anchors are in its local coordinate system, not absolute slide coordinates.
Exterior and interior anchors are independent: neither setter changes child
coordinates, scales shapes, nor normalizes rotation/flips. New shapes/groups
start with empty anchors; set both group rectangles explicitly for scaling.
Positions may be negative, but extents must be nonnegative and every component
must be finite and fit the DrawingML coordinate range. Conversion rounds to the
nearest EMU using 64-bit values; `SKRect` itself has single-precision coordinates.
Positions must fit -27273042329600 through 27273042316900 EMUs; each extent
must fit 0 through 2147483647 EMUs. Position and extent ranges are not identical.
Only explicit numeric EMU transforms are read. Missing/inherited transforms
and universal-measure strings are not resolved and fail explicitly rather
than returning guessed coordinates. An explicit anchor can be set when absent.
`ShapeType` returns null for a simple shape without preset geometry; custom
geometry is retained, not interpreted. The existing enum's non-schema `none`
and `lineInv` values are not accepted for preset creation.

Unsupported pictures/graphic frames, connectors, alternate content, and unfamiliar drawing
elements are exposed as `XSLFUnsupportedShape` and preserved without mutation.
Their common ID/name can be read only when directly identifiable; anchor and
name edits are not supported. Supported edits retain existing text, styles,
unknown drawing XML, and relationship parts. Live XML is available through
`GetXmlObject()`, but low-level callers remain responsible for consistency.
Read-only/disposed presentations, detached wrappers, and ambiguous supported
XML reject high-level edits. Shape removal, copying, fill/line editing, and rendering are not supported.

Text boxes, paragraphs, and runs
-------------------------------
`CreateTextBox()` is available on sheets and groups and returns `XSLFTextBox`,
a text-box-marked `XSLFSimpleShape`. Simple preset shapes also expose the same
text APIs. New text boxes contain one empty paragraph. `TextParagraphs` and
each paragraph's `TextRuns` are read-only snapshots over live XML:

```csharp
var box = slide.CreateTextBox();
box.SetAnchor(SkiaSharp.SKRect.Create(36, 150, 360, 120));
var paragraph = box.TextParagraphs[0];
paragraph.TextAlign = NPOI.XDDF.UserModel.Text.TextAlignment.Center;
var run = paragraph.AddNewTextRun();
run.Text = "Hello, world!";
run.FontFamily = "Calibri";
run.FontSize = 24;
run.IsBold = true;
paragraph.AddLineBreak();
paragraph.AddNewTextRun().Text = "Second line";
```

`Text` reads actual content, joining paragraphs and explicit breaks with LF;
layout/master prompt text is never substituted for slide text. Displayed field
text is readable but is not recalculated. Unknown inline/body content fails
explicitly when text cannot be interpreted. Unicode, XML escaping, tabs, and
leading/trailing/whitespace-only runs survive saving. Regular run `Text` edits
preserve its formatting and metadata; use `AddLineBreak()` for a line break or
`AddNewTextParagraph()` for a paragraph rather than putting CR/LF inside a run.

`SetText(string)` explicitly replaces **all paragraphs and their local
paragraph/run formatting**. CRLF and CR normalize to LF and split into
paragraphs, including trailing empty paragraphs. Body properties and list styles
are retained. Replacement accepts only supported plain/basic-formatted content;
fields, hyperlinks, bullets, unknown formatting/elements/attributes, and other
potentially lossy cases reject replacement before changing XML. Edit regular
runs instead to retain those structures. Field/opaque mutation is unsupported.
Replacing text detaches old paragraph/run wrappers, which reject later edits.

Supported formatting is Latin `FontFamily`, nullable point-based `FontSize`,
`IsBold`, `IsItalic`, `IsUnderline`, nullable paragraph `TextAlign`, and
`IndentLevel` (zero through eight). Font size is 1 through 4000 points inclusive,
rounded to hundredths. Explicit false overrides inherited true; setting a
nullable property or font family to null removes only its local override.
Unset effective properties return null, not invented fonts, sizes, or alignment.
Underline true writes single underline, false writes none; other existing
underline variants remain untouched unless explicitly overridden.

Each supported property resolves independently: local run properties, paragraph
defaults, the current level then default properties of the shape's list style,
and supported inherited defaults. Slide placeholders match layout placeholders
by their index (default zero); layout/master inheritance matches normalized
placeholder types (title/center-title, body-like types, or specific header/footer
types). Ambiguous matches and opaque placeholder content fail explicitly.
Matched placeholders contribute **list styles**, not prompt paragraphs/runs.
Applicable master title/body/other text styles follow. Non-placeholder text
uses presentation default text styles before master other-style defaults.
Only the requested list level and `defPPr` are inspected, not guessed lower-level
styles. Latin `+mj-lt` / `+mn-lt` tokens resolve through the inherited theme;
missing theme fonts and unsupported automatic/script tokens fail explicitly.
Colors, effects, bullets/numbering editing, complex-script fonts, end-paragraph
formatting interpretation, full inheritance, and placeholder materialization
remain outside this stage. Existing unsupported formatting/relationships remain
intact during supported run/property edits.

Embedded pictures
-----------------
Slides, layouts, masters and groups support `CreatePicture(XSLFPictureData)`.
PNG and JPEG are accepted from bytes or a stream without conversion:

```csharp
using var imageStream = System.IO.File.OpenRead("picture.png");
var image = presentation.AddPicture(imageStream, NPOI.SS.UserModel.PictureType.PNG);
var picture = slide.CreatePicture(image);
picture.SetAnchor(SkiaSharp.SKRect.Create(36, 300, 180, 120));
var pixels = image.GetImageDimensionInPixels();
```

The stream overload reads from the current position and leaves the stream open.
Invalid, incomplete or mismatched PNG/JPEG data is rejected before adding a part.
Images with identical bytes and MIME types reuse one media part, even across
slides, layouts, masters and groups. Each sheet reuses its image relationship;
each picture still has its own sheet-wide unique shape ID. Data from another
presentation, removed parts and detached/readonly containers cannot be inserted.

New pictures have an **empty anchor**: callers explicitly set point-based size
and position. `GetImageDimensionInPixels()` reports encoded PNG/JPEG pixel
dimensions, not a guessed physical size; it does not apply DPI or EXIF rotation.
`XSLFPictureData` implements `IPictureData` with original `Data`, `MimeType`,
`PictureType` and `SuggestFileExtension()`. Each `Data` call returns a new array.
`GetPictureData()` on the presentation returns a read-only snapshot of all
`image/*` parts, including unreferenced images, without downloading anything.

Existing recognizable `p:pic` elements are exposed as `XSLFPictureShape`.
`GetPictureData()` on a picture returns its primary embedded blip, or null for a
validated external-only picture. It does not resolve SVG alternatives/effects.
`GetPictureLink()` returns the external URI, including when an embedded cache
also exists; `IsExternalLinkedPicture` is true whenever a link is declared.
External links are never fetched. Linked pictures and unsupported image formats
are read-only; their XML, relationships and bytes remain intact. Supported
embedded PNG/JPEG anchor/name edits preserve crop, effects, flips, rotation,
group transforms and other existing drawing content. Malformed supported
references fail explicitly. Unrecognized/incomplete picture XML stays opaque.
Replacement, removal, crop/effect editing, conversion, SVG/metafile insertion,
audio/video and rendering remain outside this stage.

Fixed-grid tables
-----------------
Slides, layouts, masters and groups support `CreateTable(rows, columns)` with
positive fixed counts. Recognizable DrawingML table graphic frames are exposed
as `XSLFTable`; other graphic frames remain opaque. New tables contain a complete
grid, one empty paragraph per cell, and **zero frame, column and row dimensions**:

```csharp
var table = slide.CreateTable(2, 3);
table.SetAnchor(SkiaSharp.SKRect.Create(36, 36, 360, 60));
for (var column = 0; column < table.NumberOfColumns; column++)
    table.SetColumnWidth(column, 120);
for (var row = 0; row < table.NumberOfRows; row++)
    table.SetRowHeight(row, 30);
table.GetCell(0, 0).SetText("Header");
var run = table.GetCell(1, 0).TextParagraphs[0].AddNewTextRun();
run.Text = "Value";
run.FontSize = 18;
run.IsBold = true;
```

Frame anchors, column widths and row heights are **independent** point-based
values. Changing the frame does not resize the grid, and changing the grid does
not resize the frame; there is no automatic layout, scaling or text fitting.
Grid widths/heights use DrawingML coordinate limits (0 through 27273042316900
EMUs), not the narrower frame extent limit. They round to the nearest EMU.
`GetRows()` and each row's `GetCells()` return read-only snapshots over live XML.
`GetCell(row, column)` uses zero-based **physical** indexes; merged visual layout
and inherited cell text are not synthesized.

Cells are not independent shapes. They share the existing text, paragraph, run,
whitespace and lossless-replacement behavior. A paragraph's `ParentCell` identifies
its cell and `ParentShape` is null; existing simple-shape paragraphs retain their
original `ParentShape` and have a null `ParentCell`. Cell formatting resolves only
local run/paragraph properties and explicit cell list-style defaults, including
explicit Latin theme-font tokens. Unset cell properties return null within that
bounded scope; presentation/master defaults and table-style inheritance are not
guessed. Existing styles, borders, fills, relationships and unknown formatting
remain intact during supported edits. Whole-text replacement retains body/list
styles and cell properties, but rejects potentially lossy fields/hyperlinks and
unsupported local formatting just as shape text does.

Existing merge spans and continuation flags are readable and preserved, but
**any merged table is read-only**, including its unmerged cells, name, anchor
and grid dimensions. Irregular or opaque grids reject high-level editing;
malformed supported structure fails explicitly instead of inventing dimensions
or missing content. Readonly/disposed presentations, removed sheets and detached
table/row/cell/paragraph/run wrappers cannot be edited. Merge/split editing,
dynamic row/column insertion/removal, border/fill editing, automatic layout,
table-style inheritance and rendering remain outside this stage.

Existing chart foundation
-------------------------
`GetCharts()` returns a read-only snapshot of classic DrawingML chart parts,
including unreferenced parts. Recognizable chart graphic frames are exposed as
`XSLFChartShape`. Slides, layouts, masters and groups can create another frame
referencing an **existing chart in the same presentation**:

```csharp
var chart = presentation.GetCharts()[0];
var frame = slide.CreateChart(chart);
frame.Name = "Reused chart";
frame.SetAnchor(SkiaSharp.SKRect.Create(36, 36, 360, 240));
var originalBytes = chart.Data;
var fullXmlSnapshot = chart.GetXmlSnapshot();
var partialModelSnapshot = chart.GetChartSpaceSnapshot();
```

New frames have an empty anchor; no layout is guessed. Only the frame's name
and point-based anchor are editable. Reuse shares the chart part and its
existing relationships, rather than copying chart contents or workbooks.
Chart bytes, embedded workbooks, styles and unsupported chart extensions are
preserved during supported frame edits and repeated saves.

`Data` returns a fresh byte array. Both snapshot APIs return independent,
detached objects: **snapshot changes are never written back**.
`GetXmlSnapshot()` retains the complete XML and checks the classic chart root
and required chart/plot-area structure, not full chart schema or data semantics.
DTDs and external entity resolution are prohibited. `GetChartSpaceSnapshot()`
uses the existing partial chart schema model, which may omit unsupported XML.
Neither snapshot loads, recalculates or synchronizes related workbooks or
fetches external data.

`XSLFChart` deliberately does not inherit the editable `XDDFChart` APIs in this
preservation-focused stage: serializing the partial model could lose unsupported
chart content. New chart authoring, series/data/title/style editing, workbook
synchronization, cross-presentation import, chartEx interpretation and rendering
are not implemented. Unrecognized graphic frames remain opaque. Invalid,
ambiguous, external or unsupported chart references reject high-level frame
edits explicitly; readonly/disposed presentations, removed sheets and detached
frames cannot be edited.

This is a foundation, not full PowerPoint support. Parameterless slide creation
requires an existing blank layout (included in newly created presentations).
The layout overload can select other layout types. Existing slide
content and unsupported related parts are retained, but chart authoring,
notes, rendering, and animation APIs are not yet
implemented. Strict OOXML and macro-enabled presentation formats are not supported.

System Requirement
===================
.NET 8, .NET 10

.NET Standard 2.1 (.NET Core 3.x, .NET 5, .NET 6)

.NET Standard 2.0 (.NET Core 2.x)

.NET Framework 4.0 and above

Contributors
===================
For detailed contributors list, you are [read here](Contributors.md)

<a href="https://info.flagcounter.com/bndt"><img src="https://s01.flagcounter.com/count/bndt/bg_FFFFFF/txt_000000/border_CCCCCC/columns_3/maxflags_20/viewers_0/labels_1/pageviews_1/flags_0/percent_0/" alt="Flag Counter" border="0"></a>
