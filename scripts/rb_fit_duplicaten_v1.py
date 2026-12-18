from pathlib import Path
import hashlib
import shutil


def digest(path):
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def archive(path, directory):
    directory.mkdir(parents=True, exist_ok=True)
    target = directory / path.name
    i = 1
    while target.exists():
        target = directory / f'{path.stem}_{i}{path.suffix}'
        i += 1
    shutil.move(str(path), str(target))
    return target


def skip_duplicates(input_dir, selected_dir):
    incoming = sorted(p for p in input_dir.rglob('*') if p.is_file() and p.suffix.lower() == '.fit')
    if not incoming:
        print('FIT-duplicaten: 0 (geen input).')
        return
    sizes = {p.stat().st_size for p in incoming}
    seen = {}
    for p in sorted(selected_dir.rglob('*')):
        if p.is_file() and p.suffix.lower() == '.fit' and p.stat().st_size in sizes:
            seen.setdefault(digest(p), p)
    count = 0
    for p in incoming:
        key = digest(p)
        if key in seen:
            target = archive(p, selected_dir.parent / 'duplicate_data')
            print(f'[DUPLICAAT] {p.name} == {seen[key].name}; archief: {target.name}')
            count += 1
        else:
            seen[key] = p
    print(f'FIT-duplicaten overgeslagen: {count}')
