# Urban Design Setup (QGIS plugin)

Urban design project tools in one QGIS plugin, under the **Urban Design Setup** menu and toolbar.

| Tool | What it does |
|---|---|
| **Project Setup** | Builds the standard layer tree, adds basemaps, live Indonesian datasets (ArcGIS REST), OSM local roads and QML styles |
| **Project Arrange** | Sorts the loaded layers into the setup tree and styles them |
| **Data Manager** | Finds layers sharing a file, service URL or source folder. Select the layers and a replacement to relink them together. Also lists temporary and missing layers to review before removing them. |
| **Mirror Data** | Copies the ticked layers into a group of another project and their data files into that project's folder, keeping the folder path relative to the project. A dataset used by several layers is copied once. Optionally brings each layer's symbology. Push to another project, or pull into the open one. |
| **Directory Sync** | Scans a folder and adds every dataset not yet in the project to its R1 layer group. |
| **Data Inventory Audit** | Lists every dataset the project uses in Excel: file type, location, data source and whether it is official / open data or a study result. |
| **Create Layers from Fields** | Creates one map layer per checked field, each with its own colour ramp, in a new group beside the source |
| **Join Attributes by Cross Reference** | Append joined fields to the target by default, then save the layer edits. Choose a temporary layer for one-to-many matches or to drop unmatched features. |
| **Generate Field for Area or Length** | Add or refresh `Area_sqm` and `Area_Ha` on polygons, or `Length_m` and `Length_km` on lines. Updates all features and respects open edits |
| **Layout Automation** | Spatial bookmark × map theme → print layout pages and 300 dpi images |
| **Theme Builder** | Pick a saved basemap theme and tick content layers such as Land Use, FAR and BCR. Creates one named QGIS map theme per layer for use in the Layers panel and Layout Automation. |
| **Export Land Use** | Land use plan → Excel database with pivots + PowerPoint tables and charts ([details](lup/README.md)) |
| **Export Pivot to Excel** | Any vector layer → Excel pivot coloured by its symbology |
| **Land Use Population** | Resident / visitor / worker population per parcel from SNI 03-1733-2004 and Permen PU 26/2008 standards, with Excel and PowerPoint output |

Export Land Use and Export Pivot are also available in the Processing Toolbox. Excel pivot tables need Microsoft Excel on Windows; without it, formula sheets are written instead. Everything else works on any platform.

## Install

- From QGIS: **Plugins → Manage and Install Plugins**, search for *Urban Design Setup*.
- Or download the zip from the releases and use **Install from ZIP**.

Requires QGIS 3.22 or newer.

## Data Manager

Data Manager is available from the Urban Design Setup menu and toolbar.

**Relink:** file and folder matching covers local OGR vector and GDAL raster sources. Folder changes retain filenames. URL matching covers layers with the same decoded WMS, WFS or ArcGIS service URL. Replacement datasets must support the existing sublayers, geometry and fields. Save the project to keep the new links.

**Clean up:** lists temporary layers (scratch layers and files in the system temp folder) and missing layers (sources QGIS cannot open or files no longer on disk). Nothing starts ticked. Tick the layers to drop and click **Remove selected**, then confirm. Only ticked layers visible under the current filter are removed. Files on disk are never deleted and the project is not saved for you. A missing layer may only be on a disconnected drive or an offline service, so check before removing it. Features in a scratch layer cannot be recovered; save the layer to a file first to keep them. Layers being edited cannot be ticked.

## Mirror Data

Open **Mirror Data** from the Urban Design Setup menu or toolbar. Layers selected in the Layers panel start ticked. Choose the target project and pick a group or type a new one (`Base/Roads` for a subgroup). Local OGR and GDAL files are copied with their sidecar files (`.dbf`, `.prj`, `.aux.xml` and so on). In an R1 target project, data goes under `02 Datasets`: to the same place it had under the source `02 Datasets`, else to the R1 folder named in its path, else to the folder of the chosen layer group (Network → `03 Network`), else to `02 Datasets` itself. In other projects, data in the source project folder keeps its relative path, and data from outside goes straight into the target project folder. Files already in the target are kept and never overwritten. Service and database layers are linked to their original source. Temporary layers must be saved to a file first. The target project is saved, and its previous version is kept as `<project>.bak`. Close the target project in any other QGIS window first.

When the target project is open, run Mirror Data in that window and choose **Pull**. Pick the source project and tick its layers. The data is copied into the open project's folder and the layers appear at once. Nothing is written to the project file, so save it to keep them. The open project must be saved once, so it has a folder.

## Directory Sync

Open **Directory Sync** from the Urban Design Setup menu or toolbar. The directory starts at the R1 project root saved by Project Setup, or the project folder. Click **Scan**. In an R1 root it scans `02 Datasets`. Only datasets no layer uses yet are listed. Files inside an R1 dataset folder, such as `03 Network`, start ticked with their group. Pick a group for the rest. **Add layers** puts the ticked datasets in their groups and creates any missing R1 group. Save the project to keep them.

## Data Inventory Audit

Open **Data Inventory Audit** from the Urban Design Setup menu or toolbar and click **Run audit**. The Excel file goes to `05 Exports` in an R1 project, or next to the project file. There is one row per dataset, and layers sharing a file are listed together.

- **Online services:** ArcGIS REST services give their copyright text or document author. WMS and WFS give the organization in GetCapabilities. Each server is asked once, with a 15 second limit. A server that does not answer gets a note.
- **Local files:** the data source comes from the layer metadata, then a `.xml` metadata file beside the dataset, then the most common value of a field named like `SUMBER`, `SOURCE`, `INSTANSI` or `PROVIDER`. Otherwise the cell is blank with the note *Fill data source*.
- **Category:** files in `05 Exports`, `09 Analysis`, `10 Design` or `11 Survey` are study or analysis results. A source naming a public provider, such as a ministry, BIG, BPS, OpenStreetMap or Esri, is official or open data. Anything else is marked *Review*. The *Category basis* column says which rule applied.

Blank sources and *Review* categories are highlighted yellow. Service logins are never written to the sheet.

## Create layers from fields

Right-click a point, line or polygon layer and choose **Create Layers from Fields**. Tick the fields, pick a colour ramp for each and enter the group name. Every output uses QGIS **Categorized** symbology with one category per distinct field value, including numeric values. The new group sits directly above the source. Its first layer is visible. Switch on the other layers in the Layers panel to view them.

## Repository layout

| Path | Contents |
|---|---|
| `automation_pack/` | Plugin shell: `metadata.txt`, `plugin.py`, tool windows, icons, `LICENSE` |
| `scripts/` | Project Setup / Arrange / Layout and Join by Cross Reference scripts (also runnable from the QGIS Python Console) |
| `scripts/styles/` | QML layer styles used by Project Setup and Project Arrange |
| `lup/` | Export Land Use: `lup_*.py`, slide template, RDTR colour library, colour settings, standalone launchers ([details](lup/README.md)) |
| `vector_pivot_plugin/` | Export Pivot to Excel |
| `land_use_population_plugin/` | Land Use Population |
| `lup_tables_plugin/` | Standalone Export Land Use plugin (older packaging) |
| `_tools/` | Build scripts: `build_pack_zip.py` builds the pack; the others build the standalone plugins |
| `docs/` | GORUT Field Atlas, a showcase page of the tools |
| `_archive/` | Superseded scripts, kept for reference |

## Build the plugin zip

```
py _tools/build_pack_zip.py
```

The zip is written to `dist/qgis_automation_pack.zip`. The build downloads python-pptx, XlsxWriter, typing_extensions and comtypes once with pip and bundles them in `vendor/` (their licences are kept in `vendor/LICENSES/`).

## License

GPL-2.0-or-later. See [automation_pack/LICENSE](automation_pack/LICENSE).

## Issues

Report bugs and requests in the [issue tracker](../../issues).
