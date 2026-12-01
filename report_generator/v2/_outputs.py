"""Stage related report files beside their destinations before publishing them."""

import hashlib
import os
from collections.abc import Iterator, Sequence
from contextlib import ExitStack, contextmanager
from pathlib import Path
from shutil import copymode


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


def _clean_stage(source: Path) -> None:
    for name in (source.name, 'previous', 'exclusive.sha256'):
        (source.parent / name).unlink(missing_ok=True)
    if source.parent.exists():
        source.parent.rmdir()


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
    paths: Sequence[Path], *, inputs: Sequence[Path] = (), overwrite: bool = True
) -> Iterator[list[Path]]:
    """Render a complete set, then publish with per-file atomic replacement."""
    targets = [Path(path).resolve() for path in paths]
    sources = [path.resolve() for path in inputs]
    for index, target in enumerate(targets):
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
        for target in targets:
            if target.exists() and not target.is_file():
                raise IsADirectoryError(target)
        for source in staged:
            if source.parent.is_symlink():
                raise ValueError(f'Staging path must not be a symlink: {source.parent}')
            if source.parent.exists() and any(
                entry.is_symlink()
                or not entry.is_file()
                or entry.name not in {source.name, 'previous', 'exclusive.sha256'}
                for entry in source.parent.iterdir()
            ):
                raise ValueError(f'Unrecognized staging directory contents: {source.parent}')
        if not overwrite:
            _recover_partial_creation(targets, staged)
        for source in staged:
            _clean_stage(source)
            source.parent.mkdir(mode=0o700)
            stack.callback(_clean_stage, source)

        yield staged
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
