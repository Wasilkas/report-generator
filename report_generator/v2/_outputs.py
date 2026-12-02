"""Stage related report files beside their destinations before publishing them."""

import hashlib
import os
import re
import stat
from collections.abc import Iterator, Sequence
from contextlib import ExitStack, contextmanager
from pathlib import Path
from shutil import copymode, rmtree


def _aliases(left: Path, right: Path) -> bool:
    return left == right or (left.exists() and right.exists() and left.samefile(right))


@contextmanager
def _directory_lock(directory: Path) -> Iterator[None]:
    """The OS releases the lock when the process closes the handle or terminates."""
    directory.mkdir(parents=True, exist_ok=True)
    if os.name == 'nt':
        import msvcrt

        # Windows locks byte ranges, including ranges past EOF. Keep this empty
        # shared file in place: deleting it would split concurrent lock owners.
        with (directory / '.report-generator.lock').open('a+b') as handle:
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_LOCK, 1)
            try:
                yield
            finally:
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
    else:
        import fcntl

        fd = os.open(directory, os.O_RDONLY)
        try:
            fcntl.flock(fd, fcntl.LOCK_EX)
            yield
        finally:
            os.close(fd)


def _digest(path: Path) -> str:
    sha = hashlib.sha256()
    with path.open('rb') as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            sha.update(chunk)
    return sha.hexdigest()


def _make_private_file_removable(path: Path) -> None:
    # Windows refuses to unlink read-only files, including a copy2() result.
    # Never change attributes shared with an input, destination or other hard link.
    if os.name == 'nt' and path.is_file() and not path.is_symlink():
        info = path.stat()
        if info.st_nlink == 1 and info.st_file_attributes & stat.FILE_ATTRIBUTE_READONLY:
            path.chmod(stat.S_IWRITE)


def _discard_stage(source: Path) -> None:
    _make_private_file_removable(source)
    rmtree(source.parent)


def _clean_stage(source: Path) -> None:
    for name in _stage_files(source):
        path = source.parent / name
        _make_private_file_removable(path)
        path.unlink(missing_ok=True)
    if source.parent.exists():
        source.parent.rmdir()


def _stage_files(source: Path) -> set[str]:
    names = {source.name, 'previous', 'exclusive.sha256'}
    if os.name == 'nt':
        # A writer working on this staged output locks its private directory.
        names.add('.report-generator.lock')
    return names


def _recover_partial_creation(targets: list[Path], staged: list[Path]) -> None:
    """Remove only unchanged files linked from this exact interrupted no-overwrite set."""
    existing = [
        (target, source) for target, source in zip(targets, staged, strict=True) if target.exists()
    ]
    if not existing:
        return
    if len(existing) < len(targets):
        for target, source in existing:
            checksum = source.with_name('exclusive.sha256')
            if not (
                source.exists()
                and source.samefile(target)
                and checksum.is_file()
                and checksum.read_text() == _digest(target)
            ):
                break
        else:
            for target, _ in existing:
                target.unlink()
            return
    raise FileExistsError(f'Output already exists: {existing[0][0]}; use overwrite=True')


@contextmanager
def staged_outputs(
    paths: Sequence[str | Path], *, inputs: Sequence[str | Path] = (), overwrite: bool = False
) -> Iterator[tuple[Path, ...]]:
    """Yield staging paths in destination order and publish after a successful exit.

    Existing outputs require explicit overwrite. Inputs and outputs must be distinct.
    Publication is atomic per file, so a reader can observe an incomplete set.
    """
    destinations = [Path(path) for path in paths]
    targets = [path.resolve() for path in destinations]
    sources = [Path(path).resolve() for path in inputs]
    for index, target in enumerate(targets):
        if any(
            re.fullmatch(r'\.report-generator-[0-9a-f]{64}-[0-9]+', part)
            for part in target.parts[:-1]
        ):
            raise ValueError('Run workbook writers in separate scratch space before staging')
        if any(_aliases(target, source) for source in sources):
            raise ValueError(f'Output must not alias an input workbook: {target}')
        if any(_aliases(target, other) for other in targets[:index]):
            raise ValueError(f'Output paths must not alias each other: {target}')
    # A stable stage path lets a new process verify partial publication even if
    # the previous process died between linking two initially absent outputs.
    group = hashlib.sha256(b'\x00'.join(os.fsencode(target) for target in targets)).hexdigest()
    staged = [
        target.parent / f'.report-generator-{group}-{i}' / ('new' + target.suffix)
        for i, target in enumerate(targets)
    ]
    with ExitStack() as stack:
        for directory in sorted({target.parent for target in targets}):
            stack.enter_context(_directory_lock(directory))
        if not overwrite:
            for path in destinations:
                if path.is_symlink() and not path.exists():
                    raise FileExistsError(f'Output already exists: {path}; use overwrite=True')
        for target in targets:
            if target.exists() and not target.is_file():
                raise IsADirectoryError(target)
            if os.name == 'nt' and overwrite and target.exists():
                if target.stat().st_file_attributes & stat.FILE_ATTRIBUTE_READONLY:
                    raise PermissionError(f'Cannot replace read-only destination: {target}')
        for source in staged:
            if source.parent.is_symlink():
                raise ValueError(f'Staging path must not be a symlink: {source.parent}')
            if source.parent.exists() and any(
                entry.is_symlink() or not entry.is_file() or entry.name not in _stage_files(source)
                for entry in source.parent.iterdir()
            ):
                raise ValueError(f'Unrecognized staging directory contents: {source.parent}')
        if not overwrite:
            _recover_partial_creation(targets, staged)
        for source in staged:
            _clean_stage(source)
            source.parent.mkdir(mode=0o700)
            # This invocation created the private directory under the publication lock.
            # Remove its temporary contents even if the caller accidentally adds sidecars.
            stack.callback(_discard_stage, source)

        yield tuple(staged)
        occupied = set()
        for path in [*sources, *targets]:
            if path.exists():
                identity = path.stat()
                occupied.add((identity.st_dev, identity.st_ino))
        for source in staged:
            if source.is_symlink() or not source.is_file():
                raise ValueError(f'Staged output must be a regular file: {source}')
            if any(entry != source for entry in source.parent.iterdir()):
                raise ValueError(f'Staging directory contains additional outputs: {source.parent}')
            identity = source.stat()
            if os.name == 'nt' and identity.st_file_attributes & stat.FILE_ATTRIBUTE_READONLY:
                raise PermissionError(f'Staged output must be writable: {source}')
            key = (identity.st_dev, identity.st_ino)
            if key in occupied:
                raise ValueError(
                    f'Staged output must not alias an input or another output: {source}'
                )
            occupied.add(key)
        published: list[tuple[Path, Path | None]] = []
        try:
            for source, target in zip(staged, targets, strict=True):
                backup = None
                if overwrite:
                    if target.exists():
                        backup = source.with_name('previous')
                        os.link(target, backup)
                        copymode(target, source)
                    source.replace(target)
                else:
                    if len(targets) > 1:
                        source.with_name('exclusive.sha256').write_text(_digest(source))
                    os.link(source, target)
                published.append((target, backup))
        except BaseException:
            # Restore every committed path, including on a normal process interruption.
            for target, backup in reversed(published):
                if backup is None:
                    target.unlink()
                else:
                    backup.replace(target)
            raise
