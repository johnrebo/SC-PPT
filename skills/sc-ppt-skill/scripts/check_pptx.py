#!/usr/bin/env python3
"""Read-only PowerPoint inventory and fixed-page revision check. Python >= 3.10."""
import argparse
import hashlib
import json
import posixpath as pp
import re
import sys
from collections import Counter
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


def tag(name):
    return name.rsplit('}', 1)[-1]


def rel_file(part):
    return pp.join(pp.dirname(part), '_rels', pp.basename(part) + '.rels')


def digest(stream):
    result = hashlib.sha256()
    for chunk in iter(lambda: stream.read(256 * 1024), b''):
        result.update(chunk)
    return result.hexdigest()


def load_deck(file):
    with ZipFile(file) as z:
        names = set(z.namelist())
        if len(names) != len(z.infolist()):
            raise ValueError('包内存在重复文件名')
        for required in ('[Content_Types].xml', '_rels/.rels', 'ppt/presentation.xml'):
            if required not in names:
                raise ValueError('缺少 PowerPoint 主文件或关系表')
        errors, relations, hashes = [], {}, {}
        external = 0
        for rp in sorted(n for n in names if n.endswith('.rels')):
            folder, base = pp.split(rp)
            owner = pp.join(pp.dirname(folder), base[:-5])
            links = relations[owner] = {}
            for edge in ET.fromstring(z.read(rp)):
                if tag(edge.tag) != 'Relationship':
                    continue
                rid = edge.attrib['Id']
                kind = edge.attrib['Type'].split('/')[-1]
                if rid in links:
                    errors.append('关系编号重复')
                if edge.get('TargetMode') == 'External':
                    external += 1
                    links[rid] = (kind, None)
                    continue
                target = edge.attrib['Target'].split('#', 1)[0]
                raw = pp.normpath(pp.join(pp.dirname(owner), target)).lstrip('/') if target else owner
                part = raw if raw in names else unquote(raw)
                if part not in names:
                    errors.append(f'缺失内部资源 ({kind})')
                links[rid] = (kind, part)
        main = 'ppt/presentation.xml'
        if ('officeDocument', main) not in relations.get('', {}).values():
            raise ValueError('演示文稿的主关系无效')
        xml = ET.fromstring(z.read(main))
        ids = xml.findall('./{*}sldIdLst/{*}sldId')
        if not ids:
            raise ValueError('未找到幻灯片')
        size = xml.find('./{*}sldSz')
        canvas = [size.get(k) for k in ('cx', 'cy')] if size is not None else []

        def fingerprint(start):
            # Compare exact bytes. Follow slide assets, but not links to other slides
            # or the master's index of sibling layouts. Resolve cycles iteratively.
            seen, todo = set(), [start]
            while todo:
                part = todo.pop()
                if part in seen or part not in names:
                    continue
                seen.add(part)
                if rel_file(part) in names:
                    seen.add(rel_file(part))
                for kind, target in relations.get(part, {}).values():
                    if target is None or kind == 'slide':
                        continue
                    if kind == 'slideLayout' and part != start:
                        continue
                    todo.append(target)
            for name in sorted(seen - hashes.keys()):
                with z.open(name) as stream:
                    hashes[name] = digest(stream)
            return {name: hashes[name] for name in seen}

        def content_key(root, links, page):
            # Extract a subset of visible information independently of part names.
            def paragraphs(node):
                return tuple(''.join(t.text or '' for t in p.iterfind('.//{*}t'))
                             for p in node.iterfind('.//{*}p'))

            parts = []
            for kind, target in links.values():
                if target not in names:
                    continue
                if kind == 'notesSlide':
                    notes = ET.fromstring(z.read(target))
                    bodies = [sp for sp in notes.iterfind('.//{*}sp')
                              if sp.find('.//{*}ph[@type="body"]') is not None]
                    parts.append((kind, tuple(paragraphs(sp) for sp in bodies)))
                elif kind == 'chart':
                    chart = ET.fromstring(z.read(target))
                    parts.append((kind, tuple(t.text or '' for t in chart.iter()
                                              if tag(t.tag) in ('v', 't'))))
                elif kind in ('image', 'audio', 'video', 'media'):
                    parts.append((kind, hashes[target]))
            return page, paragraphs(root), sorted(parts)

        pages, marks = [], []
        for num, ref in enumerate(ids, 1):
            rid = next((v for k, v in ref.items() if k.endswith('}id')), None)
            kind, slide = relations.get(main, {}).get(rid, (None, None))
            if kind != 'slide' or slide not in names:
                raise ValueError(f'第 {num} 页没有可读取的幻灯片')
            root = ET.fromstring(z.read(slide))
            if tag(root.tag) != 'sld':
                raise ValueError(f'第 {num} 页结构无效')
            links = relations.get(slide, {})
            for obj in root.iter():
                for key, value in obj.items():
                    if '/relationships}' in key and value and value not in links:
                        errors.append(f'第 {num} 页存在失效关系')
            counts = Counter(tag(o.tag) for o in root.iter())
            kinds = Counter(k for k, _ in links.values())
            texts = sum(any(t.text and t.text.strip() for t in shape.iterfind('.//{*}t'))
                        for shape in root.iterfind('.//{*}sp'))
            pages.append(dict(page=num, text_shapes=texts, pictures=counts['pic'],
                              charts=counts['chart'] + counts['chartEx'], tables=counts['tbl'],
                              media_refs=sum(kinds[k] for k in ('video', 'audio', 'media')),
                              notes=bool(kinds['notesSlide']), hidden=root.get('show') in ('0', 'false', 'off')))
            raw = fingerprint(slide)
            marks.append((content_key(root, links, pages[-1]), ref.get('id'), canvas, raw))
        report = dict(slides=pages, external_links=external,
                      comment_parts=sum(n.startswith(('ppt/comments/', 'ppt/threadedComments/'))
                                        and n.endswith('.xml') for n in names),
                      embedded_files=sum(n.startswith('ppt/embeddings/') and not n.endswith('/') for n in names),
                      errors=errors)
        return report, marks


def allowed_pages(spec, count):
    result = set()
    if spec is None:
        return result
    for token in spec.split(','):
        if not re.fullmatch(r'[1-9][0-9]*(?:-[1-9][0-9]*)?', token.strip()):
            raise ValueError('页码示例为 2,5-7')
        nums = list(map(int, token.split('-')))
        if not 1 <= nums[0] <= nums[-1] <= count:
            raise ValueError('页码超出原稿范围或区间方向有误')
        result.update(range(nums[0], nums[-1] + 1))
    return result


def check(file, original=None, allow=None):
    if allow is not None and not original:
        raise ValueError('--allow 需要同时指定 --original')
    report, marks = load_deck(file)
    if original:
        old, ref = load_deck(original)
        report['errors'].extend('原稿 ' + e for e in old['errors'])
        permitted = allowed_pages(allow, len(ref))
        if len(ref) != len(marks):
            report['errors'].append(f'页数变化 {len(ref)} → {len(marks)}，请核对页序')
        changed = [i + 1 for i in range(max(len(ref), len(marks)))
                   if i >= min(len(ref), len(marks)) or ref[i] != marks[i]]
        content = [i for i in changed if i > min(len(ref), len(marks))
                   or ref[i-1][0] != marks[i-1][0]]
        report.update(changed_pages=changed, content_changes=content,
                      other_changes=sorted(set(changed) - set(content)),
                      outside_scope=sorted(set(changed) - permitted))
    return report


def show(report):
    print('页码  文字形状  图片  图表  表格  媒体引用  备注页  隐藏')
    for p in report['slides']:
        print(f"{p['page']:4} {p['text_shapes']:8} {p['pictures']:5} {p['charts']:5} "
              f"{p['tables']:5} {p['media_refs']:8} {int(p['notes']):6} {int(p['hidden']):5}")
    print(f"外链 {report['external_links']}  批注文件 {report['comment_parts']}  嵌入文件 {report['embedded_files']}")
    if 'changed_pages' in report:
        print('文件内容或关联资源有变化的页', report['changed_pages'])
        print('提取内容有变化', report['content_changes'])
        print('其他文件差异，需对照画面', report['other_changes'])
        print('范围外变化', report['outside_scope'])
    for error in report['errors']:
        print('异常', error)
    print('请另行检查视觉、敏感信息及实际播放效果。')


def main():
    ap = argparse.ArgumentParser(description='只读检查 PPTX 结构与局部改稿范围')
    ap.add_argument('file', type=Path)
    ap.add_argument('--original', type=Path, help='原稿 PPTX')
    ap.add_argument('--allow', help='允许改动的原稿页码，如 2,5-7')
    ap.add_argument('--json', action='store_true', help='输出 JSON')
    args = ap.parse_args()
    try:
        report = check(args.file, args.original, args.allow)
    except (OSError, BadZipFile, KeyError, ValueError, ET.ParseError, RuntimeError, EOFError) as exc:
        msg = str(exc) if type(exc) is ValueError else f'无法解析文件 ({type(exc).__name__})'
        print(json.dumps({'error': msg}, ensure_ascii=False) if args.json else msg, file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        show(report)
    return int(bool(report['errors'] or report.get('outside_scope')))


if __name__ == '__main__':
    sys.exit(main())
