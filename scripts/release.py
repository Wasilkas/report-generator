"""Publish a semantic release from a clean checkout of the merged main branch."""

import re
import subprocess
import sys
import tomllib

from release_lock import with_root_version

MAIN = 'refs/heads/main'
RELEASE_PATHS = {'CHANGELOG.md', 'pyproject.toml', 'uv.lock'}


def output(*args: str) -> str:
    return subprocess.check_output(args, text=True).strip()


def remote_ref(ref: str) -> str:
    for row in output('git', 'ls-remote', '--refs', 'origin', ref).splitlines():
        object_id, name = row.split('\t')
        if name == ref:
            return object_id
    return ''


def require_clean_main() -> None:
    if output('git', 'symbolic-ref', 'HEAD') != MAIN:
        raise ValueError('release requires main checked out')
    if output('git', 'status', '--porcelain', '--untracked-files=all'):
        raise ValueError('release requires a clean checkout')


def require_remote_tip(sha: str) -> None:
    if remote_ref(MAIN) != sha:
        raise ValueError('remote main differs from selected commit; rerun with a fresh checkout')


def tag_identity(tag: str) -> str:
    if output('git', 'cat-file', '-t', tag) != 'tag':
        raise ValueError(f'{tag} must be an annotated tag')
    return output('git', 'rev-parse', tag)


def release() -> None:
    require_clean_main()
    destination = output('git', 'remote', 'get-url', 'origin')
    if output('git', 'remote', 'get-url', '--push', '--all', 'origin').splitlines() != [
        destination
    ]:
        raise ValueError('origin must have one identical fetch and push destination')
    subprocess.run(
        ['git', 'fetch', '--tags', 'origin', f'{MAIN}:refs/remotes/origin/main'], check=True
    )
    base = output('git', 'rev-parse', 'HEAD')
    require_remote_tip(base)
    before = tomllib.loads(output('git', 'show', f'{base}:pyproject.toml'))
    version = output('semantic-release', 'version', '--print')
    if not re.fullmatch(r'[0-9]+\.[0-9]+\.[0-9]+', version):
        raise ValueError(f'invalid stable release version: {version!r}')
    tag = f'refs/tags/v{version}'
    if version == before['project']['version']:
        identity = tag_identity(tag)
        subprocess.run(
            ['git', 'merge-base', '--is-ancestor', f'{tag}^{{commit}}', base], check=True
        )
        if remote_ref(tag) != identity:
            raise ValueError(f'existing release {tag} differs from origin')
        require_remote_tip(base)
        print(f'No new version at {base}')
        return
    if remote_ref(tag):
        raise ValueError(f'{tag} already exists; refusing to replace it')

    subprocess.run(['semantic-release', 'version', '--no-push', '--no-vcs-release'], check=True)
    require_clean_main()
    released = output('git', 'rev-parse', 'HEAD')
    if output('git', 'rev-list', '--parents', '-n', '1', released) != f'{released} {base}':
        raise ValueError('release must create exactly one commit on the selected source')
    if set(output('git', 'diff', '--name-only', base, released).splitlines()) != RELEASE_PATHS:
        raise ValueError('release must change only pyproject.toml, uv.lock and CHANGELOG.md')
    after = tomllib.loads(output('git', 'show', f'{released}:pyproject.toml'))
    before['project']['version'] = version
    if before != after:
        raise ValueError('release must change only project.version in pyproject.toml')
    if output('git', 'show', f'{released}:uv.lock') != with_root_version(
        output('git', 'show', f'{base}:uv.lock'), version
    ):
        raise ValueError('release must change only the root package version in uv.lock')
    identity = tag_identity(tag)
    if output('git', 'rev-parse', f'{tag}^{{commit}}') != released:
        raise ValueError(f'{tag} must target the release commit')
    require_remote_tip(base)
    if remote_ref(tag):
        raise ValueError(f'{tag} already exists; refusing to replace it')
    subprocess.run(
        [
            'git',
            'push',
            '--atomic',
            '--no-follow-tags',
            'origin',
            f'{released}:{MAIN}',
            f'{identity}:{tag}',
        ],
        check=True,
    )
    if remote_ref(MAIN) != released or remote_ref(tag) != identity:
        raise ValueError('publication identity could not be confirmed; inspect remote refs')
    print(f'Published v{version}: commit {released}, annotated tag {identity}')


if __name__ == '__main__':
    try:
        release()
    except (OSError, ValueError, subprocess.CalledProcessError) as exc:
        sys.exit(f'release: {exc}')
