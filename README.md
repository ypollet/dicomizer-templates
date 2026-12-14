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
| `templates/<TemplateId>.xlsx` | Current version of each template |
| `archive/<TemplateId>/<TemplateId>_<version>.xlsx` | Previous versions (used to tell the user's values from old defaults) |
| `templates.json` | Generated: versions and download URLs |
| `tools/templates.py` | Maintainer tool (needs `pip install openpyxl`) |

Each template has a `Template` sheet with its `TemplateId`, its `Version` and
optional `Aliases`. File names use `_` instead of spaces, and each file is
named after its `TemplateId`.

The `TemplateId` is how users' copies are matched to the published template.
The Dicomizer compares ids ignoring case, spaces, `_` and `-`, so
`DICOM 3D CT_microCT` matches `DICOM_3D_CT_microCT`. To rename a template
anyway, put the former id in `Aliases` (comma separated), e.g.
`python tools/templates.py stamp templates/DICOM_3D_Structured_Light.xlsx DICOM_3D_Structured_Light 1.0.0 "DICOM 3D Structured Ligth"`.

## Changing a template

Always from a local clone (the GitHub web editor can't run `release`, so the
check would fail):

1. `git pull`
2. Edit `templates/<TemplateId>.xlsx` in place in Excel (same file name, keep it as
   `.xlsx`, don't convert it to a Google Sheet).
3. **Before committing**, run
   `python tools/templates.py release --changed`.
   For every template whose DICOM sheet changed, it archives the previous
   version (taken from the last commit) in `archive/<TemplateId>/`, bumps the
   version in the file (last number: 1.0.2 → 1.0.3) and updates `templates.json`.
   Add `minor` or `major` to bump another number instead
   (`release --changed minor`: 1.0.2 → 1.1.0).
   To release a single template, or to choose its version yourself:
   `python tools/templates.py release <TemplateId> <new version | major | minor | patch>`.
   `templates.json` is only written once every changed template has a new version.
4. `python tools/templates.py check`, then commit everything (including
   `archive/`) and push. GitHub runs the same check.

Users get the upgrade offer the next time they open an older copy (raw GitHub
files can take a few minutes to update after a push).

Versions: bump the last number for small fixes (description, typo), the
middle one for new or changed rows or defaults, the first one for a
reorganisation (tags moved, categories restructured). The Dicomizer upgrades
all of them the same way: values follow their tag (even to another category),
and values whose tag no longer exists are listed to the user.

## Adding a template

1. Put the file in `templates/`.
2. `python tools/templates.py stamp templates/<TemplateId>.xlsx <TemplateId> 1.0.0`
3. `python tools/templates.py manifest`, then commit and push.

## Checks

`python tools/templates.py check` (also run by GitHub Actions on every push)
fails if a template has no `Template` sheet, if an id is used twice, if an
archived version isn't older than the current one, or if `templates.json`
wasn't regenerated after a change, or if a template's content
changed without a new version (`templates.json` keeps a fingerprint of each
`DICOM` sheet).
