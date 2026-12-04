"""Write the released version into the root package entry of uv.lock.

semantic-release runs this as its build command, after it has updated
``project.version``. Without it the lock would disagree with the manifest after
every release and locked installs would be refused.
"""

import os
import re
import subprocess
import sys
import tomllib
from pathlib import Path

ROOT_VERSION = re.compile(
    r'(?m)(^\[\[package\]\]\nname = "digital-metrics-generator"\nversion = ")[^"]+("$)'
)


def with_root_version(lock: str, version: str) -> str:
    """Return ``lock`` with only the root package version replaced."""
    updated, count = ROOT_VERSION.subn(lambda match: f'{match[1]}{version}{match[2]}', lock)
    if count != 1:
        raise ValueError('cannot locate the root package version in uv.lock')
    return updated


def sync() -> None:
    version = os.environ['NEW_VERSION']
    project = tomllib.loads(Path('pyproject.toml').read_text(encoding='utf-8'))
    if project['project']['version'] != version:
        raise ValueError('semantic-release version must match project.version')
    path = Path('uv.lock')
    path.write_text(with_root_version(path.read_text(encoding='utf-8'), version), encoding='utf-8')
    subprocess.run(['git', 'add', '--', 'uv.lock'], check=True)


if __name__ == '__main__':
    try:
        sync()
    except (KeyError, OSError, ValueError, subprocess.CalledProcessError) as exc:
        sys.exit(f'release lock: {exc}')
