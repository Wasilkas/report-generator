"""Stage related report files beside their destinations before publishing them."""

import os
from collections.abc import Iterator, Sequence
from contextlib import ExitStack, contextmanager
from pathlib import Path
from shutil import copymode
from tempfile import TemporaryDirectory


def _aliases(left: Path, right: Path) -> bool:
    return left == right or (left.exists() and right.exists() and left.samefile(right))


@contextmanager
def staged_outputs(
    paths: Sequence[Path], *, inputs: Sequence[Path] = (), overwrite: bool = True
) -> Iterator[list[Path]]:
    """Preflight aliases, render every artifact, then publish with per-file atomic replacement."""
    targets = [Path(path).resolve() for path in paths]
    sources = [path.resolve() for path in inputs]
    for index, target in enumerate(targets):
        if any(_aliases(target, source) for source in sources):
            raise ValueError(f'Output must not alias an input workbook: {target}')
        if any(_aliases(target, other) for other in targets[:index]):
            raise ValueError(f'Output paths must not alias each other: {target}')
        if target.exists() and not target.is_file():
            raise IsADirectoryError(target)
    if not overwrite:
        for target in targets:
            if target.exists():
                raise FileExistsError(f'Output already exists: {target}; use overwrite=True')
    with ExitStack() as stack:
        staged = []
        for target in targets:
            target.parent.mkdir(parents=True, exist_ok=True)
            directory = stack.enter_context(TemporaryDirectory(dir=target.parent))
            staged.append(Path(directory) / ('new' + target.suffix))
        yield staged
        # A writer sharing any destination may retry once publication finishes.
        # Acquire all markers before the first replacement, with no waiting or deadlock.
        for target in targets:
            marker = target.with_name(f'.{target.name}.publishing')
            marker.mkdir()
            stack.callback(marker.rmdir)
        # Keep the prior files until the last publication succeeds. Hard links also
        # allow exclusive creation when two non-overwriting calls race.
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
                    os.link(source, target)
                published.append((target, backup))
        except OSError:
            for target, backup in reversed(published):
                if backup is None:
                    target.unlink()
                else:
                    backup.replace(target)
            raise
