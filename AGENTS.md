# AGENTS.md: routing for the Urban Design Setup repo

Source of **Urban Design Setup**, one QGIS plugin that bundles every tool here, plus three standalone plugins.
Tool list and install steps for users are in [README.md](README.md). This file routes only.

## Where things live

| Path | What it is |
|---|---|
| `automation_pack/` | Plugin shell: menu, toolbar, tool windows, icons, `metadata.txt` (version, changelog) |
| `scripts/` | Project Setup / Arrange / Layout and Join by Cross Reference scripts; the tool windows import them |
| `scripts/styles/` | QML styles, looked up next to the scripts |
| `lup/` | Export Land Use: `lup_*.py`, template, colour library, local sample data and `.bat` launchers ([lup/README.md](lup/README.md)) |
| `vector_pivot_plugin/` | Export Pivot to Excel |
| `land_use_population_plugin/` | Land Use Population |
| `lup_tables_plugin/` | Standalone Export Land Use shell (older packaging) |
| `_tools/` | Build scripts, run from the repo root |
| `dist/` | Built zips (generated, not tracked) |
| `docs/` | Field Atlas showcase page (`Field_Atlas.html`) |
| `anti-slop/` | Audit reports written by the antislop skill |
| `_archive/` | Superseded scripts; nothing imports them |

## Where to go for a task

| Task | Go to |
|---|---|
| Change or add a pack tool | `automation_pack/`, then [CONTEXT.md](CONTEXT.md) to rebuild |
| Change Project Setup / Arrange / Layout logic | `scripts/` |
| Change Export Land Use | `lup/` (shared by the pack and `lup_tables_plugin/`) |
| Release or test a build | [CONTEXT.md](CONTEXT.md) |

## Rules

- The pack zip is assembled from these folders by `_tools/build_pack_zip.py`; a new file a tool needs must be listed there.
- `automation_pack/icons/` is the master copy of the standalone plugins' `icon.svg`; the build overwrites those.
- Client data (`lup/Shapefile/`, `lup/Output/`, `*.xlsx` samples) stays out of git, see `.gitignore`.
