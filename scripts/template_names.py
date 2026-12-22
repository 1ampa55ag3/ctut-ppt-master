"""Resolve the two built-in template names and their legacy paths."""
from pathlib import Path


SCRIPTS = Path(__file__).resolve().parent
TEMPLATES = SCRIPTS.parent / 'templates'
BUILTINS = {
    'CTUT': ('A-左红签版', 'template-map.json'),
    'WRKJ-N': ('B-右上5G版', 'wrkj-n-map.json'),
}
# SHA-256 of each published template and its matching layout map.
ASSETS = {
    'CTUT': ('3ec4b0eb9e6d096e613bb3dab888ced6662257865725ef3f8090325b41299376',
             '4f0ea17e0558365077a2452f56b78ea3c4932fca8114a0519d22d7586bc0c081'),
    'WRKJ-N': ('42ddf237f8bff47754c2e89bc2791659fc4df819d011aeac645a1ada17c51844',
               'd52460d061fed6d9e459f17bfc3245af87b779ff24e0350d9d989de85feeff08'),
}


def template_key(value):
    stem = Path(value).stem.strip().upper().replace(' ', '')
    for key, (name, _) in BUILTINS.items():
        code, label = name.split('-', 1)
        if stem in (key, code, label, name, code + label):
            return key
    return None


def is_short_name(template):
    path = Path(template)
    return path.parent == Path('.') and not path.suffix and template_key(template) is not None


def resolve_template(template, mapping=None):
    path = Path(template)
    key = template_key(template)
    if key:
        name, default_map = BUILTINS[key]
        old_path = (TEMPLATES / (key + '.potx')).resolve()
        if is_short_name(path) or (path.resolve() == old_path and not path.exists()):
            path = TEMPLATES / (name + '.potx')
        if not mapping:
            mapping = SCRIPTS / default_map
    if not path.is_file():
        raise ValueError(f'找不到模板 {template}，请选择 A 左红签版、B 右上5G版或指定模板路径。')
    if not mapping:
        raise ValueError('自定义模板需用 --map 指定相应映射文件。')
    return path, Path(mapping)
