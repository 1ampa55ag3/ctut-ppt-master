"""Install the two versioned POTX assets. Requires only the Python standard library."""
from hashlib import sha256
from http.client import HTTPException
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from urllib.parse import quote
from urllib.request import Request, urlopen

from template_names import ASSETS, BUILTINS, SCRIPTS, TEMPLATES

REPOSITORY = '1ampa55ag3/ctut-ppt-master'
TAG = 'v3.2.0'
MAX_BYTES = 4 * 1024 * 1024


def _download(name, digest):
    path = 'templates/' + quote(name)
    sources = (
        Request(f'https://raw.githubusercontent.com/{REPOSITORY}/{TAG}/{path}'),
        Request(f'https://api.github.com/repos/{REPOSITORY}/contents/{path}?ref={TAG}',
                headers={'Accept': 'application/vnd.github.raw+json'}),
    )
    for request in sources:
        try:
            with urlopen(request, timeout=20) as response:
                data = response.read(MAX_BYTES + 1)
        except (OSError, HTTPException):
            continue
        if len(data) > MAX_BYTES or sha256(data).hexdigest() != digest:
            raise ValueError(f'{name} 下载内容未通过 SHA-256 校验，未写入模板。')
        return data
    raise ValueError(f'无法从 GitHub 下载 {name}。请检查网络，或从 '
                     f'https://github.com/{REPOSITORY}/tree/{TAG}/templates '
                     f'将两份模板原样放入 {TEMPLATES}。')


def _verify(path, digest):
    if path.is_symlink() or not path.is_file() or sha256(path.read_bytes()).hexdigest() != digest:
        raise ValueError(f'{path.name} 未通过 SHA-256 校验。请保留原文件并移到其他位置，'
                         f'再从 {TAG} 恢复对应文件。')


def ensure_templates():
    """Verify existing assets first. Never replace an unrecognized local file."""
    if TEMPLATES.is_symlink():
        raise ValueError('请使用技能目录内的 templates 实际目录。')
    missing = []
    for key, (name, mapping) in BUILTINS.items():
        digest, map_digest = ASSETS[key]
        _verify(SCRIPTS / mapping, map_digest)
        target = TEMPLATES / (name + '.potx')
        if target.exists() or target.is_symlink():
            _verify(target, digest)
        else:
            missing.append((target, digest))
    for target, digest in missing:
        TEMPLATES.mkdir(exist_ok=True)
        with TemporaryDirectory(dir=TEMPLATES) as tmp:
            pending = Path(tmp) / target.name
            pending.write_bytes(_download(target.name, digest))
            if not target.exists() and not target.is_symlink():
                pending.replace(target)
        _verify(target, digest)
    return len(missing)


if __name__ == '__main__':
    try:
        count = ensure_templates()
    except (ValueError, OSError) as error:
        sys.exit(f'模板初始化失败。{error}')
    print(f'A、B 模板及映射校验通过，本次下载 {count} 份。目录 {TEMPLATES}')
