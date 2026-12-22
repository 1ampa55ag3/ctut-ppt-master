"""One immutable first draft, at most one consolidated revision per job."""
import argparse
from contextlib import redirect_stderr
from hashlib import sha256
import json
from pathlib import Path
import re
import sys
import tempfile
import os
import time

import grid
import generate
import inspect_qa as qa
from init_templates import ensure_templates
from layout_guard import protect_output


def _fingerprint(path):
    """An unchanged outline can still refer to a corrected picture."""
    path = path.resolve()
    data = path.read_bytes()
    digest = sha256(data)

    def visit(node):
        if isinstance(node, list):
            for item in node:
                visit(item)
        elif isinstance(node, dict):
            for key, value in node.items():
                if key in ('src', 'image') and isinstance(value, str):
                    asset = path.parent / value
                    if asset.is_file():
                        digest.update(str(asset).encode())
                        with asset.open('rb') as stream:
                            for chunk in iter(lambda: stream.read(1048576), b''):
                                digest.update(chunk)
                else:
                    visit(value)
    try:
        visit(json.loads(data))
    except (ValueError, UnicodeError):
        pass  # Generation records the exact parse error.
    return digest.hexdigest()


def _review(report, preflight):
    issues = list(report['all_issues'])
    for row in preflight['pages']:
        page = row['index']
        if not row['ok']:
            issues.append(dict(page=page, rule='density', level='warn',
                               msg=row['reason'] + ' ' + row['suggestion']))
        for message in row.get('warnings', []):
            issues.append(dict(page=page, rule='editor', level='warn', msg=message))
    for warning in preflight['warnings']:
        issues.append(dict(page=warning['slide'], level='warn', rule=warning['code'], msg=warning['message']))
    return qa.group_actions(issues)


def _save(folder, state):
    pending = folder / 'status.tmp'
    pending.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding='utf-8')
    pending.replace(folder / 'status.json')
    return state


def _read(folder):
    path = folder / 'status.json'
    if not path.is_file():
        raise ValueError(f'{folder} 仍在运行或曾中断，请检查 run.log 和已生成文件。')
    return json.loads(path.read_text(encoding='utf-8'))


def _overview(paths, folder):
    from PIL import Image, ImageDraw
    for offset in range(0, len(paths), 16):
        chunk = paths[offset:offset+16]
        cols = min(4,len(chunk))
        result = Image.new('RGB',(cols*396, ((len(chunk)+cols-1)//cols)*244),'#eeeeee')
        for i, path in enumerate(chunk):
            with Image.open(path) as im:
                im.thumbnail((392,220))
                x, y = i%cols*396, i//cols*244
                result.paste(im,(x,y))
                ImageDraw.Draw(result).text((x+4,y+222),str(i+offset+1),fill='black')
        name = 'overview.jpg' if not offset else f'overview-{offset+1}.jpg'
        result.save(folder/name, quality=88)


def run(template, outline, job):
    outline = Path(outline).resolve()
    job = Path(job).resolve()
    protect_output(job / 'first' / 'result.pptx', outline)
    if job == Path(__file__).resolve().parents[1] or Path(__file__).resolve().parents[1] in job.parents:
        raise ValueError('交付目录请放在 Skill 目录外。')
    fingerprint = _fingerprint(outline)
    ensure_templates()  # Do not claim a draft attempt if initialization fails.
    managed = os.environ.get('CTUT_TASK_DIR')
    marker = outline.parent / ('.ctut-' + outline.name + '-' + template + '.managed')
    if managed:
        # Keep a second association next to the outline when child shells drop the environment.
        location = str(Path(managed).resolve())
        with tempfile.NamedTemporaryFile(dir=outline.parent, mode='w', encoding='utf-8', delete=False) as stream:
            stream.write(location)
        try:
            os.link(stream.name, marker)
        except FileExistsError:
            pass
        finally:
            Path(stream.name).unlink()
        if marker.read_text(encoding='utf-8') != location:
            raise ValueError('大纲已绑定另一任务，请使用该任务原目录。')
    elif marker.exists():
        raise ValueError('此大纲已绑定批处理任务，请恢复原任务环境。')
    task = Path(managed).resolve() / '.ctut-task' if managed else outline.parent / ('.ctut-' + outline.name + '-' + template)
    identity = [str(job), str(outline), template] if managed else str(job)
    if managed:
        task.mkdir(parents=True, exist_ok=True)
        binding = task / 'binding.json'
        if binding.exists() and json.loads(binding.read_text(encoding='utf-8')) != identity:
            raise ValueError('本任务已绑定原大纲、模板与交付目录，请读取原 status.json。')
    protect_output(task / 'binding.json', outline)
    previous = None
    stages = []
    for stage in ('preflight', 'first', 'revision'):
        folder = job / stage
        if not folder.exists():
            if (task / stage).exists():
                raise ValueError('已记录的交付目录缺失或仍在运行，无法重置上限。')
            continue
        previous = _read(folder)
        if previous['template'] != template or previous['outline'] != str(outline):
            raise ValueError('该工作目录已绑定其他模板或大纲。')
        stages.append(stage)
    # Publish the binding atomically. Directory claims serialize concurrent submitters.
    task.mkdir(exist_ok=True)
    binding = task / 'binding.json'
    if not binding.exists():
        with tempfile.NamedTemporaryFile(dir=task, mode='w', encoding='utf-8', delete=False) as stream:
            json.dump(identity, stream)
        try:
            os.link(stream.name, binding)
        except FileExistsError:
            pass
        finally:
            Path(stream.name).unlink()
    if json.loads(binding.read_text(encoding='utf-8')) != identity:
        raise ValueError('大纲已绑定交付目录，沿用原路径。新任务使用独立大纲。')
    for stage in stages:
        (task / stage).mkdir(exist_ok=True)
    if previous:
        if previous['input'] == fingerprint:
            if previous['selected'] and not Path(previous['selected']).is_file():
                raise ValueError('缓存中的交付文件已移动，请核对原任务目录。')
            return previous
        if previous.get('stop') or previous['attempt'] >= 2:
            raise ValueError('已达到修订上限。当前大纲与上次结果不同，本次未生成。')
    attempt = 2 if previous and previous['attempt'] == 1 else 1
    name = 'first' if attempt == 1 else 'revision'
    folder = job / name
    try:
        (task/name).mkdir()
    except FileExistsError:
        raise ValueError('本轮已运行，检查原交付目录与状态。')
    folder.mkdir(parents=True, exist_ok=False)
    start = time.monotonic()
    state = dict(version=generate.VERSION, attempt=attempt, input=fingerprint, template=template,
                 outline=str(outline), selected=None, actions=[], timings={}, status='blocked')
    ppt = folder / 'result.pptx'
    preflight = {}
    with (folder / 'run.log').open('w', encoding='utf-8') as log, redirect_stderr(log):
        try:
            generate.generate(template, None, outline, ppt, draft_review=preflight)
            generated = time.monotonic()
            state['timings']['generate_s'] = round(generated - start, 3)
            report = qa.inspect(ppt, folder / 'qa.json', slide_img_dir=folder / 'preview', template=template)
            state['timings']['inspect_s'] = round(time.monotonic() - generated, 3)
            if report.get('images'):
                try:
                    _overview(report['images'], folder/'preview')
                except (OSError, ImportError) as exc:
                    print(f'全稿缩略图未生成：{exc}', file=log)
            if fingerprint != _fingerprint(outline):
                raise ValueError('运行期间大纲或图片已改变，请核对当前版本。')
            state['verdict'] = report['verdict']
            state['actions'] = _review(report, preflight)
            state['facts'] = preflight['facts']
            state['adjustments'] = preflight.get('adjustments', [])
            if report['verdict'] != 'FAIL':
                state['selected'] = str(ppt)
                if report['verdict'] == 'NOT_VISUALLY_VERIFIED':
                    state['status'] = 'unverified'
                elif any(item['priority'] == 1 for item in state['actions']):
                    state['status'] = 'review'
                else:
                    state['status'] = 'checked'
        except (Exception, SystemExit) as exc:
            # The command boundary must preserve the first file even if rendering fails.
            import traceback
            traceback.print_exc(file=log)
            state['error'] = str(exc)
            problems = []
            for line in re.split(r'\n|; (?=P\d+)', str(exc)):
                number = re.search(r'\bP(\d+)', line)
                problems.append(dict(page=int(number[1]) if number else 0,
                                     rule='generation', level='error', msg=line))
            state['actions'] = qa.group_actions(problems)
    if previous:
        if previous.get('selected') and state.get('selected'):
            old = {a['page'] for a in previous['actions'] if a['priority'] <= 1}
            new = {a['page'] for a in state['actions'] if a['priority'] <= 1}
            state['new_review_pages'] = sorted(new - old)
            state['resolved_pages'] = sorted(old - new)
            if state['status'] == 'unverified' and previous['status'] != 'unverified':
                state['selected'] = None
        if not state['selected'] and previous['selected'] and Path(previous['selected']).is_file():
            state['selected'] = previous['selected']
            state['facts'] = previous.get('facts', [])
            state['selected_input'] = previous['input']
            state['status'] = 'previous_draft'
        old = {row['page']: row['rules'] for row in previous['actions']}
        for row in state['actions']:
            row['repeated'] = sorted(set(row['rules']).intersection(old.get(row['page'], [])))
    state['timings']['total_s'] = round(time.monotonic() - start, 3)
    if state['status'] == 'blocked' and previous is None and not ppt.exists():
        state.update(attempt=0, stop=False)
        folder.rename(job/'preflight')
        (task/name).rename(task/'preflight')
        return _save(job/'preflight', state)
    state['stop'] = attempt == 2 or (previous is not None and not state['selected'])
    return _save(folder, state)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    if sys.argv[1:2] == ['--catalog']:
        try:
            print('\n'.join(grid.catalog(sys.argv[2:])))
        except ValueError as exc:
            parser.error(str(exc))
        return 0
    parser.add_argument('--template', required=True, choices=['A','B'])
    parser.add_argument('--outline', required=True, type=Path)
    parser.add_argument('--job', required=True, type=Path)
    args = parser.parse_args()
    try:
        state = run(args.template, args.outline, args.job)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    if state['attempt'] == 0:
        print('预检未通过。集中修正后沿用本命令，可再提交一次预检。')
    if state['status'] == 'previous_draft':
        print('修订失败，所列文件为首稿。请核对首稿待核项及本轮未生效的修改。')
    if state['status'] == 'unverified':
        print('尚未完成视觉核验，请核对预览环境和 run.log。')
    print(f"第{state['attempt']}版 {state['status']} | {state['timings']['total_s']}s | {state['selected'] or '无合格文件'}")
    for adjustment in state.get('adjustments', []):
        print('自动适配', adjustment)
    if state.get('new_review_pages'):
        print('修订后新增待核页', state['new_review_pages'])
    for item in state['actions']:
        level = ['阻断', '集中复核', '编辑提示'][item['priority']]
        page = 'P' + str(item['page']) if item['page'] else '整稿'
        if item['priority'] <= 1:
            print(f"{level} {page} " + ' '.join(item['messages']))
    if state.get('selected'):
        overview = Path(state['selected']).parent / 'preview' / 'overview.jpg'
        if overview.exists():
            print('全稿预览', overview)
    if state['stop']:
        print('本轮结束，说明待核项。')
    return int(state['status'] in ('blocked', 'previous_draft'))


if __name__ == '__main__':
    sys.exit(main())
