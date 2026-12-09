"""Read-only discovery for a JoaoAi from_python validation job (stdlib only)."""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

WORKBOOK_SUFFIXES = {'.xlsx', '.xlsm', '.xls', '.xlsb', '.ods'}
GUIDE_SUFFIXES = {'.txt', '.md', '.rst', '.pdf', '.docx'}
VERSION = re.compile(r'v([0-9]+)', re.IGNORECASE)
REVIEW = re.compile(r'_newversion(?:_[0-9]+)?$', re.IGNORECASE)
GUIDE_NAME = re.compile(r'guide|readme|instruction|processing.?rules', re.IGNORECASE)


class JobError(ValueError):
    pass


def confined(path: Path, parent: Path) -> Path:
    resolved = path.resolve()
    if not resolved.is_relative_to(parent.resolve()):
        raise JobError(f'Path leaves the selected scope: {path}')
    return resolved


def files_below(directory: Path, scope: Path) -> list[Path]:
    if not directory.is_dir():
        return []
    # Do not follow directory junctions/symlinks outside the selected index.
    result = []
    pending = [confined(directory, scope)]
    visited = set()
    while pending:
        current = pending.pop()
        if current in visited:
            continue
        visited.add(current)
        for path in current.iterdir():
            if path.name.startswith('~$'):
                continue
            safe = confined(path, scope)
            if safe.is_dir():
                pending.append(safe)
            elif safe.is_file():
                result.append(safe)
    return sorted(set(result), key=lambda p: str(p).casefold())


def reviewed_path(export: Path) -> Path:
    if export.suffix.lower() != '.xlsx' or export.name.startswith('~$') or REVIEW.search(export.stem):
        raise JobError(f'Expected an original .xlsx export: {export.name}')
    return export.with_name(export.stem + '_newversion.xlsx')


def resolve_job(project_root: str | Path, index_code: str, export_names: list[str] | None = None) -> dict:
    if not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9_-]*', index_code):
        raise JobError('Index code must be a single alphanumeric name with optional hyphens/underscores.')
    project = Path(project_root).resolve()
    python_root = confined(project / 'from_python', project)
    if not python_root.is_dir():
        raise JobError(f'Python export directory does not exist: {python_root}')
    matches = [p for p in python_root.iterdir() if p.is_dir() and p.name.casefold() == index_code.casefold()]
    if len(matches) != 1:
        raise JobError(f'Expected one index directory for {index_code}; found {len(matches)}.')
    index = confined(matches[0], python_root)
    inputs = confined(index / 'input', index)
    source_dir = confined(inputs / 'source', index)
    base_dir = confined(inputs / 'base', index)
    output_dir = confined(index / 'output', index)
    for directory in (source_dir, base_dir, output_dir):
        if not directory.is_dir():
            raise JobError(f'Required directory does not exist: {directory}')
    source_files = files_below(source_dir, index)
    base_files = files_below(base_dir, index)
    source_data = [p for p in source_files if p.suffix.lower() in WORKBOOK_SUFFIXES | {'.csv', '.tsv'}]
    bases = [p for p in base_files if p.suffix.lower() in WORKBOOK_SUFFIXES]
    if not source_data:
        raise JobError('No source spreadsheets/data files were found in input/source.')
    if not bases:
        raise JobError('No base workbooks were found in input/base.')
    versions: dict[int, Path] = {}
    for path in output_dir.iterdir():
        match = VERSION.fullmatch(path.name)
        if not path.is_dir() or not match:
            continue
        number = int(match.group(1))
        if number in versions:
            raise JobError(f'Ambiguous numeric version {number}: {versions[number].name}, {path.name}.')
        versions[number] = confined(path, index)
    if not versions:
        raise JobError('No numbered output version directories (v1, v2, ...) were found.')
    number = max(versions)
    version_dir = versions[number]
    exports = sorted([confined(p, index) for p in version_dir.iterdir()
                      if p.is_file() and p.suffix.lower() == '.xlsx'
                      and not p.name.startswith('~$') and not REVIEW.search(p.stem)],
                     key=lambda p: p.name.casefold())
    if not exports:
        raise JobError(f'Newest version {version_dir.name} contains no original .xlsx exports; no fallback was used.')
    selected = exports
    if export_names:
        by_name = {p.name.casefold(): p for p in exports}
        selected = []
        for name in export_names:
            if Path(name).name != name or '/' in name or '\\' in name:
                raise JobError('--export accepts filenames in the selected version, not paths.')
            if name.casefold() not in by_name:
                raise JobError(f'Original export {name} was not found in newest version {version_dir.name}.')
            path = by_name[name.casefold()]
            if path not in selected:
                selected.append(path)
    guide_candidates = [confined(p, index) for p in index.iterdir() if p.is_file()]
    guide_candidates += files_below(inputs, index)
    guides = sorted({p for p in guide_candidates if p.suffix.lower() in GUIDE_SUFFIXES and GUIDE_NAME.search(p.stem)},
                    key=lambda p: str(p).casefold())
    stringify = lambda paths: [str(p) for p in paths]
    return {
        'project_root': str(project), 'index_code': index.name, 'index_directory': str(index),
        'source_directory': str(source_dir), 'base_directory': str(base_dir),
        'source_files': stringify(source_files), 'source_data_files': stringify(source_data),
        'base_files': stringify(base_files), 'base_workbooks': stringify(bases),
        'guide_files': stringify(guides), 'version_number': number,
        'version_directory': str(version_dir), 'all_original_exports': stringify(exports),
        'selected_exports': stringify(selected),
        'review_pairs': [{'original': str(p), 'reviewed': str(reviewed_path(p)),
                          'reviewed_exists': reviewed_path(p).exists()} for p in selected],
        'scope': 'Read-only discovery; workbook pairing and independent audit are still required.',
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('index_code')
    parser.add_argument('--project-root', default='.')
    parser.add_argument('--export', action='append', dest='exports', help='Original filename in the latest version; repeat for a subset.')
    args = parser.parse_args(argv)
    try:
        result = resolve_job(args.project_root, args.index_code, args.exports)
    except (JobError, OSError) as exc:
        print(json.dumps({'status': 'blocked', 'error': str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2
    print(json.dumps(result, indent=2, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    raise SystemExit(main())
