# CONTEXT.md: build and release the plugin zips

## Inputs

- Working: `automation_pack/`, `scripts/`, `scripts/styles/`, `lup/`, `vector_pivot_plugin/`, `land_use_population_plugin/`
- Reference: `automation_pack/metadata.txt` (version, changelog), `automation_pack/LICENSE`

## Process

1. For a release, bump `version=` and `changelog=` in `automation_pack/metadata.txt`.
2. Run `py _tools/build_pack_zip.py` from the repo root (`--draft` allows `REPLACE_ME` placeholders, for local tests only).
3. Standalone plugins, only when they changed: `py _tools/build_plugin_zip.py` (Export Land Use), `py _tools/build_vpe_zip.py` (Export Pivot), `py _tools/build_population_zip.py` (Land Use Population).

The first build downloads python-pptx, XlsxWriter, typing_extensions and comtypes with pip; later builds use pip's cache.

## Outputs

- `dist/qgis_automation_pack.zip` and, when built, `dist/lup_tables.zip`, `dist/vector_pivot_export.zip`, `dist/land_use_population.zip`

## Check

- The build prints `Built ... (version X)` with the new version, and no `DRAFT` for a release.
- Person: install the zip in QGIS (Plugins → Install from ZIP) and open the changed tool.
