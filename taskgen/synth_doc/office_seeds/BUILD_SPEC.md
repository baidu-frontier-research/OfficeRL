# MS Office Seed Files — Build Spec

Build a set of small Office files that each contain one native Office object. Use Microsoft
Office on Windows, driven either through computer use (GUI) or through the Office COM object
model (VBA / `pywin32` / PowerShell). COM is preferred: it is deterministic and the constants
below name exactly what to create.

Every file must pass its self-check in §7 before you report it as done.

---

## 1. Global rules

These apply to every file. They are not stylistic preferences; a file that breaks them is
unusable.

1. **One object per file.** Add the named object plus only what it needs (a source data range
   for a PivotTable). Do not build a realistic-looking document around it. Target under 200 KB.

2. **Leave the object at its insertion defaults.** After inserting, do **not** change the
   SmartArt style or color scheme, do not change the PivotTable style, do not change chart
   colors, titles, or data labels, do not add hyperlinks, animations, or effects. These files
   are *starting states* that will later be modified; if a file already carries the final
   styling it is worthless.
   The only thing you set beyond the default is what each section explicitly lists.

3. **Default theme.** Do not apply a company template or a theme other than the default
   Office theme.

4. **Non-macro formats only**: `.docx`, `.xlsx`, `.pptx`. Never `.docm` / `.xlsm` / `.pptm`.

5. **All visible text in English.** Use exactly the strings given in each section — the
   self-checks match on them.

6. **No embedded fonts.** Turn off "Embed fonts in the file" before saving.

7. **Strip document information** on every file as the last step before saving:
   - Word: `Document.RemoveDocumentInformation wdRDIAll`
   - Excel: `Workbook.RemoveDocumentInformation xlRDIAll`
   - PowerPoint: `Presentation.RemoveDocumentInformation ppRDIAll`

   Then confirm Author / Last saved by / Company are empty.

8. **No comments, no tracked changes, no hidden rows, columns, or slides.**

9. Save with **Save As** to a fresh path. Do not hand over a file that is still open in the
   application.

---

## 2. Output layout

```
taskgen/synth_doc/office_seeds/
  manifest.json
  smartart/
    SA-01_process_4step.pptx
    SA-01_process_4step.docx
    SA-02_orgchart_assistant.pptx
    SA-02_orgchart_assistant.docx
    SA-03_cycle_5step.pptx
    SA-04_picture_accent_process.pptx
    SA-05_vertical_block_list.pptx
    SA-06_horizontal_hierarchy.pptx
    SA-06_horizontal_hierarchy.docx
    SA-07_process_3step.xlsx
  pivot/
    PV-01_basic.xlsx
    PV-02_matrix.xlsx
    PV-03_totals.xlsx
  slicer/
    SL-01_table_pivot_slicer.xlsx
  chart/
    CH-01_pie_of_pie.docx
    CH-02_bar_of_pie.docx
```

File names are fixed. All lowercase except the ID prefix; no spaces.

---

## 3. SmartArt seeds

### 3.1 Resolving a layout

Layout names differ between Office builds, so resolve them by enumeration rather than by index.
Run this once and keep the output:

```vb
Dim L
For Each L In Application.SmartArtLayouts
    Debug.Print L.Name & " || " & L.Id
Next
```

`SmartArtLayout.Id` is a stable URN such as
`urn:microsoft.com/office/officeart/2005/8/layout/process1`. Match on `L.Name` for the layout
named in the table below, then **record the `L.Id` you actually used in `manifest.json`**. If a
name in the table does not appear in your build, pick the closest layout in the same SmartArt
category, and say in the manifest which one you substituted.

Insert with:

```vb
' PowerPoint
Set shp = pres.Slides(1).Shapes.AddSmartArt(lay, 60, 120, 600, 300)
' Word
Set shp = doc.Shapes.AddSmartArt(lay, 60, 120, 400, 220)
' Excel
Set shp = ws.Shapes.AddSmartArt(lay)
```

Set node text through `shp.SmartArt.AllNodes(i).TextFrame2.TextRange.Text`. Add or remove nodes
with `SmartArt.AllNodes.Add` / `SmartArtNode.Delete` until the node count matches the table.

**Verify it is real SmartArt, not a shape group.** Never use "Convert to Shapes". After
inserting, `shp.HasSmartArt` must be `True`.

### 3.2 What to build

| ID | Layout name | Node texts (in order) | Extra requirement |
|---|---|---|---|
| SA-01 | Basic Process | `Collect`, `Review`, `Approve`, `Publish` | 4 nodes, text only |
| SA-02 | Organization Chart | `Director`; assistant `Coordinator`; subordinates `Field Team`, `Lab Team`, `Records` | Must contain **one assistant node** — add it with `parentNode.AddNode(msoSmartArtNodeBelow, msoSmartArtNodeTypeAssistant)`. The other three hang off `Director` as normal nodes. |
| SA-03 | Basic Cycle | `Plan`, `Do`, `Check`, `Act`, `Review` | 5 nodes |
| SA-04 | Picture Accent Process | `Site`, `Sample`, `Result` | 3 nodes, and **fill each node's picture placeholder** with a solid-color 200×200 PNG (three different colors). Use the node's picture placeholder, not a separate floating picture. |
| SA-05 | Vertical Block List | `Scope`, `Method`, `Output` | 3 nodes |
| SA-06 | Horizontal Hierarchy | `Director`, `Field Team`, `Lab Team`, `Records` | Same content as SA-02 but as a plain hierarchy, no assistant |
| SA-07 | Basic Process | `Intake`, `Assess`, `Close` | 3 nodes. **Excel only** — this file exists to test whether Excel writes `xl/diagrams/*` at all. Put it on a worksheet renamed to `Workflow`. |

### 3.3 Which formats

- `.pptx` for SA-01 … SA-06. One slide, the SmartArt plus a single title line
  (`Diagram Seed` is fine). SmartArt on slide 1.
- `.docx` additionally for SA-01, SA-02, SA-06. One page, the SmartArt plus one line of text.
- `.xlsx` only for SA-07.

---

## 4. PivotTable seeds

### 4.1 Shared source data

All three PivotTable files use the same source, on a worksheet named `Source`, converted to a
real Excel Table (ListObject) named `SalesLog`:

```vb
Set lo = wsSource.ListObjects.Add(xlSrcRange, wsSource.Range("A1:F31"), , xlYes)
lo.Name = "SalesLog"
```

Header row in A1:F1, exactly these names:

`Region` | `Channel` | `Product` | `Quarter` | `Units` | `Revenue`

30 data rows (A2:F31), with repeated values so grouping is meaningful:

- `Region`: cycle through `North`, `South`, `East`, `West`, `Central`
- `Channel`: cycle through `Retail`, `Online`, `Partner`
- `Product`: cycle through `Anchor`, `Beacon`, `Compass`, `Dial`, `Ember`
- `Quarter`: cycle through `Q1`, `Q2`, `Q3`, `Q4`
- `Units`: integers 20–400
- `Revenue`: numbers 1000.00–90000.00, two decimals

### 4.2 What to build

Create the PivotTable from the table name, not a range:

```vb
Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="SalesLog")
Set pt = pc.CreatePivotTable(TableDestination:=wsTarget.Range("A3"), TableName:="PivotSeed")
```

| ID | Target sheet | Fields | Notes |
|---|---|---|---|
| PV-01 | `Summary`, destination `A3` | Row: `Region`. Data: `Revenue`, `xlSum` | Everything else default |
| PV-02 | `Matrix`, destination `A3` | Rows: `Region` then `Channel` (two levels). Column: `Quarter`. Data: `Units`, `xlSum`. Page/filter: `Product` | Leave the page field showing All |
| PV-03 | `Totals`, destination `A3` | Row: `Region`. Data: `Revenue`, `xlSum` | Set `pt.RowGrand = True` and `pt.ColumnGrand = True`. Nothing else. |

### 4.3 Requirements

- **Refresh once** after building (`pt.RefreshTable`) so `pivotCacheRecords1.xml` holds cached
  data. A pivot with an empty cache is unusable.
- Keep the automatic PivotTable style. Do not assign a style.
- Do **not** change the grand-total caption, the "empty cell" text, or the number format.
- Before saving, select `Source!A1` on the active sheet so no odd view state is stored.

---

## 5. Slicer seed

| ID | Build |
|---|---|
| SL-01 | Same `Source` / `SalesLog` table as §4.1. Add a PivotTable on sheet `Dashboard` at `A3` with Row: `Channel`, Data: `Revenue` (`xlSum`). Then add a slicer on the `Region` field, which yields 5 buttons. |

```vb
Set sc = wb.SlicerCaches.Add2(pt, "Region")
sc.Slicers.Add SlicerDestination:=wsDashboard, Name:="RegionSlicer", _
               Caption:="Region", Top:=20, Left:=400, Width:=140, Height:=180
```

Keep the default slicer style, default column count, and the default caption.

---

## 6. Pie-of-pie chart seeds (Word)

Both files are Word documents containing one inline chart. Categories and values:

| Category | Value |
|---|---|
| `Housing` | 3200 |
| `Food` | 1400 |
| `Transit` | 620 |
| `Health` | 480 |
| `Leisure` | 350 |
| `Other` | 210 |

```vb
' Style:=-1 keeps the default chart style
Set ils = doc.InlineShapes.AddChart2(-1, xlPieOfPie)   ' CH-01;  xlBarOfPie for CH-02
Set ch = ils.Chart
ch.ChartData.Activate
' write the six categories into column A and the six values into column B of the
' embedded workbook, and shrink its data range to exactly 6 rows
ch.FullSeriesCollection(1).SplitType = xlSplitByPosition
ch.FullSeriesCollection(1).SplitValue = 2
ch.ChartData.Workbook.Close
```

| ID | Chart type |
|---|---|
| CH-01 | Pie of Pie (`xlPieOfPie`) |
| CH-02 | Bar of Pie (`xlBarOfPie`) |

Use the named constants if the host exposes them. Numeric fallbacks: `xlPieOfPie = 68`,
`xlBarOfPie = 71`, `xlSplitByPosition = 1` — verify against the object browser before relying
on them, and verify the result with the §7 self-check either way.

Do not change the chart title, colors, or data labels. Both must end up with **split by
position, value 2**.

---

## 7. Self-checks (run on every file)

An `.xlsx` / `.docx` / `.pptx` is a ZIP. These checks read the saved file directly and need no
Office installation. Run them after saving and report the result per file.

```python
import re, zipfile


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode("utf8", "ignore") for n in z.namelist()}


def check(path, *, needs_parts=(), needs_text=(), forbid_text=()):
    p = parts(path)
    problems = []
    for pattern in needs_parts:
        if not any(re.fullmatch(pattern, name) for name in p):
            problems.append(f"missing part matching {pattern}")
    joined = "\n".join(p.values())
    for text in needs_text:
        if text not in joined:
            problems.append(f"missing markup/text {text!r}")
    for text in forbid_text:
        if text in joined:
            problems.append(f"unexpected markup/text {text!r}")
    print(("FAIL " if problems else "PASS ") + str(path))
    for problem in problems:
        print("   -", problem)
    return not problems
```

Per-file expectations:

| File | `needs_parts` | `needs_text` |
|---|---|---|
| SA-01 `.pptx` | `ppt/diagrams/data1\.xml`, `ppt/diagrams/layout1\.xml` | `Collect`, `Review`, `Approve`, `Publish` |
| SA-01 `.docx` | `word/diagrams/data1\.xml`, `word/diagrams/layout1\.xml` | same four texts |
| SA-02 (both) | `.*/diagrams/data1\.xml` | `Coordinator`, `type="asst"` |
| SA-03 | `ppt/diagrams/data1\.xml` | `Plan`, `Do`, `Check`, `Act`, `Review` |
| SA-04 | `ppt/diagrams/data1\.xml`, `ppt/media/image1\..*` | `Site`, `Sample`, `Result`, `blipFill` |
| SA-05 | `ppt/diagrams/data1\.xml` | `Scope`, `Method`, `Output` |
| SA-06 (both) | `.*/diagrams/data1\.xml` | `Director`, `Field Team` |
| SA-07 `.xlsx` | `xl/diagrams/data1\.xml` | `Intake`, `Assess`, `Close` |
| PV-01/02/03 | `xl/pivotTables/pivotTable1\.xml`, `xl/pivotCache/pivotCacheDefinition1\.xml`, `xl/pivotCache/pivotCacheRecords1\.xml`, `xl/tables/table1\.xml` | `SalesLog`, `PivotSeed` |
| PV-02 additionally | — | `Quarter`, `Product` |
| SL-01 | `xl/slicers/slicer1\.xml`, `xl/slicerCaches/slicerCache1\.xml`, `xl/pivotTables/pivotTable1\.xml` | `Region` |
| CH-01 | `word/charts/chart1\.xml` | `<c:ofPieChart`, `<c:ofPieType val="pie"`, `<c:splitPos val="2"` |
| CH-02 | `word/charts/chart1\.xml` | `<c:ofPieChart`, `<c:ofPieType val="bar"`, `<c:splitPos val="2"` |

Two checks that matter more than the rest:

- **CH-01 / CH-02**: `c:ofPieChart` and `c:splitPos` must be in
  `word/charts/chart1.xml` itself — the part reached by a relationship from
  `word/document.xml`. It is not enough for them to appear only inside the chart's embedded
  workbook (`word/embeddings/*.xlsx`). If the check finds `c:pieChart` but no `c:ofPieChart` in
  `chart1.xml`, the file is wrong even though it looks right on screen.
- **PV-\***: `pivotCacheRecords1.xml` must be more than an empty shell. It should contain
  roughly 30 record rows.

If a self-check fails, do not hand the file over. If it fails for a reason you cannot fix
(SA-07 for instance may simply produce no `xl/diagrams/*` on your Office build), hand over the
file anyway and record the failure verbatim in the manifest.

---

## 8. `manifest.json`

One record per delivered file.

```json
{
  "office_version": "Microsoft 365 Apps for enterprise, Version 2409 (Build 18025.20160)",
  "os": "Windows 11 23H2",
  "automation": "pywin32 COM",
  "seeds": [
    {
      "id": "SA-01-pptx",
      "file": "smartart/SA-01_process_4step.pptx",
      "app": "PowerPoint",
      "object": "SmartArt",
      "location": { "slide": 1, "shape_name": "Diagram 1" },
      "smartart_layout_name": "Basic Process",
      "smartart_layout_id": "urn:microsoft.com/office/officeart/2005/8/layout/process1",
      "node_texts": ["Collect", "Review", "Approve", "Publish"],
      "left_at_default": ["smartart style", "color scheme", "fonts"],
      "self_check": "PASS",
      "notes": ""
    }
  ]
}
```

- `location` tells the consumer where the object lives: `slide` for PowerPoint, `sheet` for
  Excel, `page`/`shape_name` for Word.
- `smartart_layout_id` is the `SmartArtLayout.Id` you actually used. Required for SmartArt
  files.
- `self_check` is `PASS` or `FAIL`; on `FAIL`, put the exact failure lines in `notes`.
- If you substituted a layout, name both the requested and the substituted layout in `notes`.

---

## 9. Content variants

After the 16 files above pass their self-checks, produce **5 variants of each**, changing only
the visible strings and numbers — node texts, sheet names, category names, cell values. Keep
the structure, the layout ID, the field arrangement, and the split value identical. Name them
with a `_v2` … `_v6` suffix (`SA-01_process_4step_v2.pptx`) and give each its own manifest
record.

Do not vary the structure. Structural variety is not wanted here; text variety is.

---

## 10. Deliverable

`taskgen/synth_doc/office_seeds/` as a single ZIP, containing every file that passed its self-check, every file
that failed with its failure recorded, and `manifest.json`.
