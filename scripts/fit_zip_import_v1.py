"""Prepare Garmin FIT archives before the ordinary FIT pipeline."""
import filecmp
import os
from pathlib import Path, PureWindowsPath
import shutil
import tempfile
import zipfile


def _linked(path):
    return path.is_symlink() or getattr(path, "is_junction", lambda: False)()


def _walk(root):
    for directory, dirs, files in os.walk(root, followlinks=False):
        base = Path(directory)
        dirs[:] = sorted(d for d in dirs if not _linked(base / d))
        yield base, dirs, sorted(files)


def _fit_name(member):
    parts = member.filename.replace("\\", "/").split("/")
    name = parts[-1]
    if member.is_dir() or not name.lower().endswith(".fit"):
        return None
    if "__MACOSX" in parts or name.startswith("._"):
        return None
    if (member.filename.startswith(("/", "\\")) or ".." in parts
            or PureWindowsPath(member.filename).drive
            or any(c in name for c in '<>:"/\\|?*')
            or any(ord(c) < 32 for c in name)
            or PureWindowsPath(name).is_reserved()):
        raise ValueError(f"Ongeldige FIT-bestandsnaam: {member.filename!r}")
    return name[:-4] + ".fit"


def _same(a, b):
    return filecmp.cmp(a, b, shallow=False)


def _copy_new(source, destination):
    # Exclusive creation: never overwrite an existing file.
    with source.open("rb") as src:
        out = destination.open("xb")
        try:
            with out:
                shutil.copyfileobj(src, out)
        except BaseException:
            destination.unlink(missing_ok=True)
            raise


def _archive(source, directory):
    directory.mkdir(parents=True, exist_ok=True)
    if _linked(directory):
        raise ValueError(f"Archiefmap is een koppeling: {directory}")
    dest = directory / source.name
    counter = 1
    while True:
        try:
            _copy_new(source, dest)
            break
        except FileExistsError:
            dest = directory / f"{source.stem}_{counter}{source.suffix}"
            counter += 1
    if not _same(source, dest):
        raise OSError(f"Archiefkopie kon niet worden geverifieerd: {dest}")
    source.unlink()
    return dest


def prepare_fit_input(input_dir):
    root = Path(input_dir)
    if not root.is_dir() or _linked(root):
        raise ValueError(f"Ongeldige FIT-inputmap: {root}")
    archive_dir = root.parent / "zip_archief"
    zips, existing, directories = [], {}, []
    for base, dirs, files in _walk(root):
        directories.append(base)
        for name in files:
            path = base / name
            if _linked(path) or not path.is_file():
                continue
            if path.suffix.lower() == ".zip":
                zips.append(path)
            elif path.suffix.lower() == ".fit":
                existing.setdefault(name.casefold(), []).append(path)
    extracted = duplicates = archived = removed = 0
    problems = []
    for source in zips:
        try:
            # Read and CRC-check all relevant members before writing any FIT.
            with tempfile.TemporaryDirectory(prefix="fit_zip_", dir=root.parent) as tmp:
                staged = {}
                with zipfile.ZipFile(source) as z:
                    for i, member in enumerate(z.infolist()):
                        name = _fit_name(member)
                        if name is None:
                            continue
                        candidate = Path(tmp) / str(i)
                        with z.open(member) as src, candidate.open("wb") as dst:
                            shutil.copyfileobj(src, dst)
                        if candidate.stat().st_size == 0:
                            raise ValueError(f"Leeg FIT-bestand: {name}")
                        key = name.casefold()
                        if key in staged:
                            if not _same(candidate, staged[key][1]):
                                raise ValueError(f"Verschillende FIT-bestanden met dezelfde naam: {name}")
                            duplicates += 1
                            continue
                        staged[key] = (name, candidate)
                if not staged:
                    raise ValueError("Geen directe FIT-bestanden in ZIP gevonden")
                # Reject conflicting names without changing input for this archive.
                for key, (name, candidate) in staged.items():
                    for old in existing.get(key, []):
                        if not _same(candidate, old):
                            raise ValueError(f"Naamconflict met bestaand FIT-bestand: {old}")
                    destination = root / name
                    if _linked(destination) or (destination.exists() and not destination.is_file()):
                        raise ValueError(f"Ongeldige bestemming: {destination}")
                for key, (name, candidate) in staged.items():
                    if key in existing:
                        duplicates += 1
                        continue
                    dest = root / name
                    _copy_new(candidate, dest)
                    existing[key] = [dest]
                    extracted += 1
                dest = _archive(source, archive_dir)
                archived += 1
                print(f"[ZIP OK] {source.name}: {len(staged)} unieke FIT(s); archief: {dest.name}", flush=True)
        except Exception as exc:
            problems.append(f"{source}: {exc}")
            print(f"[ZIP WAARSCHUWING] {source.name}: {exc}. ZIP blijft in input.", flush=True)
    for directory in reversed(directories):
        if directory == root or _linked(directory):
            continue
        try:
            directory.rmdir()  # Only truly empty directories can be removed.
            removed += 1
        except OSError:
            pass
    print(f"ZIP-import: {archived}/{len(zips)} ZIP(s) gearchiveerd, {extracted} FIT(s) uitgepakt, "
          f"{duplicates} identieke naam/inhoud-combinaties overgeslagen, "
          f"{removed} lege map(pen) verwijderd.", flush=True)
    if problems:
        # Stop rather than silently presenting an incomplete refresh as successful.
        raise RuntimeError("ZIP-import onvolledig:\n" + "\n".join(problems))
