# Dicomizer templates

Excel templates read by the Dicomizer. Each column of the `DICOM` sheet is one
series; `M` rows are needed to pass `dciodvfy`, `HR` rows are highly recommended.

The Dicomizer reads `templates.json` (set `TEMPLATES_MANIFEST_URL` in its
`config.ini` to the raw URL of that file). When a user opens a template older
than the version listed there, the Dicomizer offers to copy their values into
the new layout, saved as a new file next to theirs.

## Layout

| Path | Content |
|---|---|
| `<TemplateId>.xlsx` | Current version of each template |
| `archive/<TemplateId>_<version>.xlsx` | Previous versions (used to tell the user's values from old defaults) |
| `templates.json` | Generated: versions and download URLs |
| `tools/templates.py` | Maintainer tool (needs `pip install openpyxl`) |

Each template has a `Template` sheet with its `TemplateId`, its `Version` and
optional `Aliases`. File names use `_` instead of spaces, and each file is
named after its `TemplateId`.

The `TemplateId` is how users' copies are matched to the published template.
The Dicomizer compares ids ignoring case, spaces, `_` and `-`, so
`DICOM 3D CT_microCT` matches `DICOM_3D_CT_microCT`. To rename a template
anyway, put the former id in `Aliases` (comma separated), e.g.
`python tools/templates.py stamp DICOM_3D_Structured_Light.xlsx DICOM_3D_Structured_Light 1.0.0 "DICOM 3D Structured Ligth"`.

## Changing a template

1. Edit `<TemplateId>.xlsx` in Excel (keep it as `.xlsx`, don't convert it to a Google Sheet).
2. Run `python tools/templates.py release "<TemplateId>" <new version>`.
   It archives the previous version, writes the new version in the file and updates `templates.json`.
   If you changed several templates, run `release` for each: `templates.json`
   is only written once every changed template has a new version.
3. Commit everything (including `archive/`) and push.

Versions: bump the last number for small changes (new optional row, new
description), the middle one for new or changed `M`/`HR` rows, the first one
for a reorganisation.

## Adding a template

1. Put the file at the root of the repo.
2. `python tools/templates.py stamp <TemplateId>.xlsx <TemplateId> 1.0.0`
3. `python tools/templates.py manifest`, then commit and push.

## Checks

`python tools/templates.py check` (also run by GitHub Actions on every push)
fails if a template has no `Template` sheet, if an id is used twice, if an
archived version isn't older than the current one, or if `templates.json`
wasn't regenerated after a change, or if a template's content
changed without a new version (`templates.json` keeps a fingerprint of each
`DICOM` sheet).
