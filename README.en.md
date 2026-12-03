# Compare IFC model versions

Version 1.5 · **[Deutsche Fassung](README.md)**

Compares two IFC model versions (e.g. of a facade) by their properties and shows what was added and what was removed, including the quantity difference. Elements are matched by their properties, not by GlobalId.

![3D view of the changes](docs/screenshots/en/03_3d_row.png)

**Aid without warranty.** The results depend on the quality of the IFC data and must be checked before billing, claims or other decisions (see LICENSE).

## Start

1. Install Python 3.10 or newer (https://www.python.org).
2. **Windows:** double-click `starte_windows.bat`. **macOS:** double-click `starte_mac.command` (the first time possibly right-click, Open).
3. On first start the required packages are installed (internet needed, a few minutes). The browser opens afterwards.

The 3D view (three.js) is embedded in `vergleich_app.py`, so `vergleich_app.py` and `vergleiche_staende.py` are all you need. If the folder `web` sits next to them, its files are used instead (for editing; afterwards run `python vergleich_app.py --einbetten`).

Manually: `python -m pip install -r requirements.txt` and `python vergleich_app.py`.
Command line without user interface: `python vergleiche_staende.py --en A.ifc B.ifc` (without `--en` the output is German).

## Language

The language can be switched at the top right of the app (DE/EN). The browser remembers the choice; on first start the browser language decides. The choice also applies to the Excel and BCF files. After a comparison, switching the language rewrites both files in the new language without reading the IFC files again. Names from the model (types, storeys) stay as they are.

## Try it with the test models

The folder `testmodelle` contains two synthetic stick-system facades (IFC4): model A with 2 storeys and 6 bays of 1.50 m, model B with 3 storeys and 7 bays of 1.20 m. Expected result with the default settings: 62 → 108 elements, 14 unchanged, 94 added, 48 removed, facade area 65.16 → 91.26 m².

## Tested with

Python 3.13, IfcOpenShell 0.9.0, pandas 3.0, openpyxl 3.1 on Linux. The start scripts for Windows and macOS have not yet been checked on real machines.

## Folders

- `vergleich_app.py` browser user interface, `vergleiche_staende.py` computation and command line
- `web/` source files of the 3D view (three.js, local), embedded in `vergleich_app.py`
- `testmodelle/` test data
- `docs/screenshots/` images of the user interface (`en/` in English)

## Privacy

The files are only transferred to the program on this computer (address 127.0.0.1) and deleted from the temporary folder when it quits. Nothing is sent to the internet.

## How to use

![Choosing files, components and properties](docs/screenshots/en/01_choose_files.png)

1. Choose model A and model B, click “Read files”.
2. Choose components (IFC classes). Default: IfcPlate, IfcMember, IfcWindow, IfcDoor.
3. Choose the properties to compare. Default: class, type, storey, area, length, dimensions. Optional: position, PredefinedType, ObjectType, material, parent element and any property from property and quantity sets.
   Set the precision: lengths, dimensions and position 1, 2, 5, 10, 20 or 50 mm (default 1 mm), areas 0.001, 0.01, 0.1 or 1 m² (default 0.001 m²). Values are rounded to these steps before comparing; with coarser steps, small deviations count as equal.
4. Click “Compare”. The result can be downloaded as an Excel file. The sheet “Notes” lists data quality issues, the sheet “Settings” the options and versions used.
5. The 3D view below the result shows the changes in the model (see below).
6. In addition, a BCF file can be downloaded (see below) to see the elements of a row in a BIM application.

![Result](docs/screenshots/en/02_result.png)

## 3D view in the app

After “Compare” the program computes the geometry of both models (IfcOpenShell) and shows it in the browser (three.js, included, nothing is loaded from the internet).

- Without a selected row, all changes are coloured: removed in red (in model A), added in green (in model B). The rest is semi-transparent.
- Clicking a row of the changes colours only its elements and zooms to them. Clicking again or “All changes” clears the selection.
- Switch between “Model A”, “Model B” or “A and B overlaid”. Overlaid shows model B as background and only the marked elements of model A. If the selected row has no elements in the model shown (only added or only removed), a note with a button to the matching model appears.
- Clicking an element shows GlobalId, tag, class, type, storey and the row(s) it belongs to.
- Mouse: left rotates, right pans, wheel zooms. “Zoom to selection” and “Show all” adjust the camera.

All building elements are shown (not only the selected classes) as context, without openings. Colours are simplified by class; material colours from the model are not used. As in the BCF file, all elements with the fingerprint of the row are marked.

## Showing changes in the model (BCF)

The BCF file (BCF 2.1, open standard by buildingSMART) contains one topic per row of the changes, with the same number. It can be opened in BCF-capable viewers and BIM applications, e.g. Bonsai, Revit (with a BCF add-in), Archicad, Solibri or BIMcollab Zoom.

1. Load the model named in the topic: model B for added, model A for removed elements.
2. Open the BCF file and choose a topic. The elements of the row are selected, coloured (A red, B green) and zoomed to.
3. A topic has up to two views: first the model with more elements, then the other one. Each view only fits its own model.

The camera looks diagonally at the bounding box of the marked elements. How exactly it is applied depends on the application. Without geometry fields (dimensions, position) in the comparison it only aims at the origins of the elements.
On the command line the BCF file is written next to the Excel file.

## Curtain walls

An IfcCurtainWall usually consists of parts (IfcPlate, IfcMember). Then compare these parts and deselect IfcCurtainWall, otherwise areas and lengths are counted twice. Parts without their own storey inherit the storey of the curtain wall.

## Limitations

- Individual elements are not matched to each other; only counts per fingerprint are compared.
- Dimensions come from a bounding box aligned to the element (principal axes of the geometry). A profile slightly rotated in the IFC is therefore not measured too wide. With irregular shapes the axes may still deviate.
- If quantities are missing in the IFC, area (plates) and length (members) are derived from this bounding box. This is only exact for simple shapes.
- For members (IfcMember, mullions and transoms) the area is always the elevation area: narrower cross-section side × length.
- The facade area in the result is the sum of the areas of all compared parts (plates, windows, doors, mullions and transoms). A selected IfcCurtainWall is not counted twice.
- Status per row of the changes: New, Removed or Quantity changed (same properties, different count).
- Values are rounded to the chosen precision (default 1 mm or 0.001 m²). If a value lies right at a rounding boundary, a tiny deviation may still show up as a change. The three dimensions are compared sorted by size.
- The command line always uses the default precision.
- The .ifczip format is not supported.
- 3D view: large models (many thousands of elements) take a few seconds and browser memory when first shown. From 15,000 elements per model no edges are drawn. The browser must support WebGL (all current browsers do).
- In the BCF file all elements with the fingerprint of the row are marked, not only the ones actually added or removed (no one-to-one matching). With 8 instead of 7 identical mullions, all 8 are marked.

## Reporting problems

In case of errors a message appears in the browser. The button “Copy error report” contains versions and error text, no model content. A log is written to `ifc_vergleich_protokoll.log` in the user folder.

## Third-party components

The 3D view uses three.js 0.170.0 (MIT licence, © three.js authors), licence text in `web/three_LICENSE.txt` and at the end of `vergleich_app.py`.
