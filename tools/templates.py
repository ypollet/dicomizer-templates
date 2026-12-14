"""Maintainer tool for the Dicomizer templates repo (needs only openpyxl).

    python tools/templates.py release "<TemplateId>" <new version | major | minor | patch>
        After editing a template: archives the previous version (from the last
        commit), writes the new version in the file and updates templates.json.
        major/minor/patch bumps the published version (e.g. patch: 1.0.2 -> 1.0.3).
    python tools/templates.py release --changed [major | minor | patch]
        Same, for every template whose DICOM sheet changed since templates.json
        (default: patch).
    python tools/templates.py stamp "<file.xlsx>" "<TemplateId>" <version> ["<alias>" ...]
        Writes the Template sheet (TemplateId / Version / Aliases) of a file.
        Aliases: former ids, so copies made before a rename are still matched.
    python tools/templates.py manifest [--base-url <raw URL of the repo>]
        Regenerates templates.json from the files (base URL kept from the
        current templates.json if not given).
    python tools/templates.py check
        Fails if templates.json doesn't match the files, or if a template's
        content changed without a new version (run by GitHub Actions).

Layout of the repo:
    templates/<TemplateId>.xlsx             current version of each template
    archive/<TemplateId>/<TemplateId>_<version>.xlsx   previous versions
    templates.json                          what the Dicomizer reads
"""
import hashlib
import io
import json
import os
import re
import subprocess
import sys
from urllib.parse import quote

from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES = "templates"
ARCHIVE = "archive"
MANIFEST = "templates.json"
TEMPLATE_SHEET = "Template"
TAGS_SHEET = "DICOM"
EXTENSIONS = (".xlsx", ".xlsm")


def parse_version(version: str) -> tuple[int, ...]:
    return tuple(int(p) if p.isdigit() else 0 for p in str(version).strip().lstrip("vV").split("."))


BUMPS = ("major", "minor", "patch")


def bump_version(version: str, part: str) -> str:
    major, minor, patch = (list(parse_version(version)) + [0, 0, 0])[:3]
    if part == "major":
        return f"{major + 1}.0.0"
    if part == "minor":
        return f"{major}.{minor + 1}.0"
    return f"{major}.{minor}.{patch + 1}"


def normalize_id(template_id: str) -> str:
    """Ids are compared ignoring case and spaces/underscores/hyphens
    (the Dicomizer does the same)."""
    return re.sub(r"[\s_\-]+", "_", template_id.strip()).lower()


def _split_aliases(text: str) -> list[str]:
    return [alias.strip() for alias in text.split(",") if alias.strip()]


def read_identity(source) -> tuple[str, str, list[str]] | None:
    """(TemplateId, Version, Aliases) from the Template sheet; source is a path or bytes."""
    if isinstance(source, bytes):
        source = io.BytesIO(source)
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        if TEMPLATE_SHEET not in book.sheetnames:
            return None
        values = {}
        for row in book[TEMPLATE_SHEET].iter_rows(max_col=2, values_only=True):
            if len(row) == 2 and row[0] is not None:
                values[str(row[0]).strip()] = "" if row[1] is None else str(row[1]).strip()
    finally:
        book.close()
    if values.get("TemplateId") and values.get("Version"):
        return values["TemplateId"], values["Version"], _split_aliases(values.get("Aliases", ""))
    return None


def layout_hash(path: str) -> str:
    """Fingerprint of the DICOM sheet's content (formatting is ignored)."""
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = [
            ["" if v is None else str(v) for v in row]
            for row in book[TAGS_SHEET].iter_rows(values_only=True)
        ]
    finally:
        book.close()
    for row in rows:
        while row and row[-1] == "":
            row.pop()
    while rows and not rows[-1]:
        rows.pop()
    return hashlib.sha256(json.dumps(rows).encode("utf-8")).hexdigest()[:16]


def stamp(path: str, template_id: str, version: str, aliases: list[str] | None = None):
    """aliases None keeps the current ones. Note: openpyxl turns Excel's
    threaded comments into notes (same text)."""
    book = load_workbook(path)
    sheet = book[TEMPLATE_SHEET] if TEMPLATE_SHEET in book.sheetnames else book.create_sheet(TEMPLATE_SHEET)
    sheet["A1"], sheet["B1"] = "TemplateId", template_id
    sheet["A2"], sheet["B2"] = "Version", version
    if aliases is not None:
        sheet["A3"], sheet["B3"] = "Aliases", ", ".join(aliases) or None
    sheet["A5"] = (
        "Used by the Dicomizer to check for template updates. Change Version when the layout changes. "
        "Aliases: former TemplateIds (comma separated)."
    )
    sheet["A4"] = None
    sheet.column_dimensions["A"].width = 14
    sheet.column_dimensions["B"].width = 40
    book.save(path)


def _files(folder: str) -> list[str]:
    path = os.path.join(ROOT, folder)
    if not os.path.isdir(path):
        return []
    return sorted(
        name for name in os.listdir(path)
        if name.lower().endswith(EXTENSIONS) and not name.startswith("~$")  # ~$: Excel lock files
    )


def _archive_files() -> list[str]:
    """Archived templates, as paths relative to the repo ("archive/<id>/<file>"),
    in any subfolder of archive/."""
    found = []
    for folder, _, names in os.walk(os.path.join(ROOT, ARCHIVE)):
        for name in names:
            if name.lower().endswith(EXTENSIONS) and not name.startswith("~$"):
                found.append(os.path.relpath(os.path.join(folder, name), ROOT).replace(os.sep, "/"))
    return sorted(found)


def _load_manifest() -> dict:
    try:
        with open(os.path.join(ROOT, MANIFEST), encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return {}


def build_manifest(base_url: str, previous: dict | None = None) -> tuple[dict, list[str]]:
    """Returns (manifest, problems). With the previous manifest, a template
    whose content changed without a new version is a problem."""
    previous_templates = (previous or {}).get("templates", {})
    # Previous entries by normalized id, so a renamed template (old id kept as an alias) is still compared
    previous_by_id = {normalize_id(k): v for k, v in previous_templates.items()}
    base_url = base_url.rstrip("/")
    problems = []
    templates: dict[str, dict] = {}
    known: dict[str, str] = {}  # normalized id or alias -> TemplateId
    for name in _files(TEMPLATES):
        identity = read_identity(os.path.join(ROOT, TEMPLATES, name))
        if identity is None:
            problems.append(f"{name}: no Template sheet with TemplateId and Version")
            continue
        template_id, version, aliases = identity
        clashes = [n for n in [template_id, *aliases] if normalize_id(n) in known]
        if clashes:
            problems.append(f"{name}: '{clashes[0]}' is already used by '{known[normalize_id(clashes[0])]}'")
            continue
        for n in [template_id, *aliases]:
            known[normalize_id(n)] = template_id
        content = layout_hash(os.path.join(ROOT, TEMPLATES, name))
        before = next(
            (previous_by_id[normalize_id(n)] for n in [template_id, *aliases] if normalize_id(n) in previous_by_id),
            {},
        )
        if before.get("version") == version and before.get("layout_hash") not in (None, content):
            problems.append(
                f"{name}: the DICOM sheet changed but its version is still {version}: "
                f'run `python tools/templates.py release "{template_id}" <new version>`'
            )
        templates[template_id] = {
            "version": version,
            "url": f"{base_url}/{quote(f'{TEMPLATES}/{name}')}",
            "versions": {},
            "layout_hash": content,
        }
        if aliases:
            templates[template_id]["aliases"] = aliases

    for name in _archive_files():
        identity = read_identity(os.path.join(ROOT, name))
        if identity is None:
            problems.append(f"{name}: no Template sheet with TemplateId and Version")
            continue
        template_id, version, _ = identity
        entry = templates.get(known.get(normalize_id(template_id), ""))
        if entry is None:
            problems.append(f"{name}: no current template with TemplateId '{template_id}'")
            continue
        if parse_version(version) >= parse_version(entry["version"]):
            problems.append(
                f"{name}: version {version} is not older than the current {entry['version']}"
            )
        if version in entry["versions"]:
            problems.append(f"{name}: version {version} is archived twice")
            continue
        entry["versions"][version] = f"{base_url}/{quote(name)}"

    for entry in templates.values():
        entry["versions"] = dict(sorted(entry["versions"].items(), key=lambda kv: parse_version(kv[0])))
    return {"base_url": base_url, "templates": templates}, problems


def write_manifest(base_url: str | None) -> list[str]:
    previous = _load_manifest()
    base_url = base_url or previous.get("base_url")
    if not base_url:
        return ["no base URL: run `manifest --base-url <raw URL of the repo>` once"]
    manifest, problems = build_manifest(base_url, previous)
    if problems:
        return problems + [f"{MANIFEST} not written"]
    with open(os.path.join(ROOT, MANIFEST), "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2, ensure_ascii=False)
        f.write("\n")
    return problems


def check() -> list[str]:
    current = _load_manifest()
    if not current.get("base_url"):
        return [f"{MANIFEST} is missing or has no base_url"]
    expected, problems = build_manifest(current["base_url"], current)
    if current != expected and not problems:
        problems.append(
            f"{MANIFEST} doesn't match the files: run `python tools/templates.py manifest` "
            f"(or use `release`) and commit the result"
        )
    return problems


def changed_templates() -> list[str]:
    """TemplateIds whose DICOM sheet differs from templates.json while the version is the same."""
    previous = {normalize_id(k): v for k, v in _load_manifest().get("templates", {}).items()}
    changed = []
    for name in _files(TEMPLATES):
        identity = read_identity(os.path.join(ROOT, TEMPLATES, name))
        if identity is None:
            continue
        template_id, version, aliases = identity
        before = next((previous[normalize_id(n)] for n in [template_id, *aliases] if normalize_id(n) in previous), {})
        if before.get("version") == version and before.get("layout_hash") not in (None, layout_hash(os.path.join(ROOT, TEMPLATES, name))):
            changed.append(template_id)
    return changed


def release_changed(part: str) -> list[str]:
    template_ids = changed_templates()
    if not template_ids:
        return ["no template changed since templates.json"]
    for template_id in template_ids:
        problems = _release_one(template_id, part)
        if problems:
            return problems
    return write_manifest(None)


def release(template_id: str, new_version: str) -> list[str]:
    return _release_one(template_id, new_version) or write_manifest(None)


def _release_one(template_id: str, new_version: str) -> list[str]:
    matches = [
        n for n in _files(TEMPLATES)
        if normalize_id((read_identity(os.path.join(ROOT, TEMPLATES, n)) or ("",))[0]) == normalize_id(template_id)
    ]
    if len(matches) != 1:
        return [f"expected one file with TemplateId '{template_id}', found {matches or 'none'}"]
    name = matches[0]
    template_id = read_identity(os.path.join(ROOT, TEMPLATES, name))[0]

    # The version users have: the file as it is in the last commit
    # (at the repo root in commits made before the templates/ folder)
    committed = None
    for committed_path in (f"{TEMPLATES}/{name}", name):
        try:
            committed = subprocess.run(
                ["git", "show", f"HEAD:{committed_path}"], cwd=ROOT, capture_output=True, check=True
            ).stdout
            break
        except subprocess.CalledProcessError:
            pass
    if not committed and new_version in BUMPS:
        new_version = bump_version(read_identity(os.path.join(ROOT, TEMPLATES, name))[1], new_version)
    if committed:
        identity = read_identity(committed)
        if identity is None:
            return [f"the committed {name} has no Template sheet"]
        old_version = identity[1]
        if new_version in BUMPS:
            new_version = bump_version(old_version, new_version)
        if parse_version(new_version) <= parse_version(old_version):
            return [f"new version {new_version} must be higher than the published {old_version}"]
        folder = os.path.join(ROOT, ARCHIVE, template_id)
        os.makedirs(folder, exist_ok=True)
        archived = os.path.join(folder, f"{template_id}_{old_version}.xlsx")
        if not os.path.exists(archived):
            with open(archived, "wb") as f:
                f.write(committed)
            print(f"Archived {old_version} as {os.path.relpath(archived, ROOT)}")

    stamp(os.path.join(ROOT, TEMPLATES, name), template_id, new_version)
    print(f"{name} ({template_id}) is now version {new_version}")
    return []


def main(args: list[str]) -> int:
    if args[:2] == ["release", "--changed"] and (len(args) == 2 or (len(args) == 3 and args[2] in BUMPS)):
        problems = release_changed(args[2] if len(args) == 3 else "patch")
    elif len(args) == 3 and args[0] == "release":
        problems = release(args[1], args[2])
    elif len(args) >= 4 and args[0] == "stamp":
        stamp(args[1], args[2], args[3], args[4:])
        problems = []
    elif args[:1] == ["manifest"] and len(args) in (1, 3) and (len(args) == 1 or args[1] == "--base-url"):
        problems = write_manifest(args[2] if len(args) == 3 else None)
    elif args == ["check"]:
        problems = check()
    else:
        print(__doc__)
        return 2
    for problem in problems:
        print(f"❌ {problem}")
    if not problems and args[0] != "stamp":
        print("✅ OK")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
