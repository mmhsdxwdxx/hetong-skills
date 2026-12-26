#!/usr/bin/env python3
"""Read-only DOCX review inventory. No legal, semantic or rendering verdicts."""
import argparse
import hashlib
import json
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, cast
from zipfile import BadZipFile, ZipFile

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)
from review_privacy import privacy_findings

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

# Windows 控制台默认编码可能不是 UTF-8；命令行输出统一为 UTF-8。
for _stream in (sys.stdout, sys.stderr):
    try:
        cast(Any, _stream).reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass
Q = lambda name: '{' + W + '}' + name
REV = {'ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange',
       'tblPrChange', 'trPrChange', 'tcPrChange', 'sectPrChange',
       'tblGridChange', 'numberingChange', 'cellIns', 'cellDel', 'cellMerge'}
STORY = re.compile(r'word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$')
MARKERS = {Q(n) for n in ('commentRangeStart', 'commentRangeEnd', 'commentReference')}
TEXT_REVISIONS = {Q(n) for n in ('ins', 'del', 'moveFrom', 'moveTo')}
TEXT_NODES = {Q('t'), Q('delText')}
HIDDEN_NODES = {Q('del'), Q('moveFrom')}
MAX_ENTRIES = 50_000
MAX_UNCOMPRESSED = 512 * 1024 * 1024


def plain(node, visible=True):
    if visible and node.tag in {Q('del'), Q('moveFrom')}:
        return ''
    if node.tag in {Q('t'), Q('delText')}:
        return node.text or ''
    if node.tag == Q('tab'):
        return '\t'
    if node.tag in {Q('br'), Q('cr')}:
        return '\n'
    return ''.join(plain(c, visible) for c in node)


def canonical(node):
    """Prefix-insensitive representation, ignoring XML indentation."""
    return (node.tag, sorted(node.attrib.items()),
            node.text if node.text and (node.text.strip() or node.tag in {Q('t'), Q('delText')}) else '',
            [canonical(c) for c in node if c.tag not in MARKERS])


def history_signature(node):
    # Run splitting for a new anchor must not be mistaken for a historic edit.
    if node.tag in {Q('comment'), Q('ins'), Q('del'), Q('moveFrom'), Q('moveTo')}:
        atoms = []
        for run in node.iter(Q('r')):
            props = run.find(Q('rPr'))
            fmt = canonical(props) if props is not None else None
            atoms.extend((char, fmt) for char in plain(run, False))
        value = (node.tag, sorted(node.attrib.items()), atoms)
    else:
        value = canonical(node)
    return hashlib.sha256(json.dumps(value, ensure_ascii=False).encode()).hexdigest()


def review_text(node):
    """Include table/content-control text in comments and field codes hidden by Word."""
    if node.tag in {Q('instrText'), Q('delInstrText')}:
        return node.text or ''
    if node.tag in TEXT_NODES or node.tag in {Q('tab'), Q('br'), Q('cr')}:
        return plain(node, False)
    text = ''.join(review_text(child) for child in node)
    return text + ('\n' if node.tag == Q('p') else '')


def review_link(node):
    return any(child.tag == Q('hyperlink') and any(k.endswith('}id') for k in child.attrib)
               or child.tag == Q('fldSimple') and 'HYPERLINK' in child.get(Q('instr'), '').upper()
               for child in node.iter())


def read_package(path):
    with ZipFile(path) as z:
        infos = z.infolist()
        names = [info.filename for info in infos]
        if len(names) != len(set(names)):
            raise ValueError('ZIP 中存在重名部件')
        if len(infos) > MAX_ENTRIES:
            raise ValueError('ZIP 条目过多，拒绝解析')
        data = {}
        total = 0
        for info in infos:
            name = info.filename
            if name.startswith('/') or '\\' in name or '..' in Path(name).parts:
                raise ValueError(f'不安全的 ZIP 路径：{name}')
            if info.flag_bits & 0x1:
                raise ValueError('拒绝加密 ZIP 条目')
            total += info.file_size
            if total > MAX_UNCOMPRESSED:
                raise ValueError('ZIP 解压总量超过限制')
            blob = z.read(info)
            if name.endswith(('.xml', '.rels')) and (b'<!DOCTYPE' in blob.upper() or b'<!ENTITY' in blob.upper()):
                raise ValueError(f'{name}: 拒绝 DTD/实体声明')
            data[name] = blob
    roots = {}
    for name, blob in data.items():
        # Preserve opaque application backup/embedded parts; they are not review XML.
        if name == '[Content_Types].xml' or (name.startswith('word/') and
                ((name.count('/') == 1 and name.endswith('.xml')) or
                 (name.startswith('word/_rels/') and name.endswith('.rels')))):
            try:
                roots[name] = ET.fromstring(blob)
            except ET.ParseError as exc:
                raise ValueError(f'{name}: {exc}') from exc
    document = roots.get('word/document.xml')
    if document is None or document.tag != Q('document'):
        raise ValueError('需要常规 WordprocessingML DOCX；未识别 document.xml 命名空间')
    comments_parts = [name for name, root in roots.items() if root.tag == Q('comments')]
    if len(comments_parts) > 1:
        raise ValueError('多个 comments 部件需要专用工具，本检查器不合并其 ID 空间')
    comments = {}
    duplicate_comments = []
    for part in comments_parts:
        for c in roots[part].iter(Q('comment')):
            cid = c.get(Q('id'))
            if cid in comments:
                duplicate_comments.append(cid)
            comments[cid] = {'id': cid, 'part': part, 'author': c.get(Q('author')),
                             'text': review_text(c).rstrip('\n'), 'has_link': review_link(c),
                             'signature': history_signature(c)}
    return data, roots, comments, duplicate_comments


def inventory(roots):
    ranges, references, events = defaultdict(list), defaultdict(list), defaultdict(list)
    revisions, paragraphs, errors = [], {}, []
    for part, root in roots.items():
        if not STORY.fullmatch(part):
            continue
        ps = list(root.iter(Q('p')))
        pids = {id(p): i for i, p in enumerate(ps)}
        paragraphs[part] = [plain(p, False) for p in ps]
        parents = {id(child): parent for parent in root.iter() for child in parent}
        active = {}
        event_index = 0

        def walk(node, para=None, hidden=False, _pids=pids, _part=part, _active=active, _parents=parents):
            nonlocal event_index
            event_index += 1
            if node.tag == Q('p'):
                para = _pids[id(node)]
            hidden = hidden or node.tag in {Q('del'), Q('moveFrom')}
            if node.tag in MARKERS:
                cid = node.get(Q('id'))
                name = node.tag.rsplit('}', 1)[-1]
                events[cid].append({'kind': name, 'part': _part, 'order': event_index})
                if name == 'commentRangeStart':
                    if cid in _active:
                        errors.append(f'{_part}: 批注 {cid} 重复开始')
                    _active[cid] = {'part': _part, 'start_order': event_index, 'end_order': None,
                                    'paragraphs': [], 'text': '', 'markup_text': '', 'has_drawing': False}
                elif name == 'commentRangeEnd':
                    span = _active.pop(cid, None)
                    if span is None:
                        errors.append(f'{_part}: 批注 {cid} 结束前未开始')
                    else:
                        span['end_order'] = event_index
                        ranges[cid].append(span)
                else:
                    references[cid].append({'part': _part, 'paragraph': para, 'order': event_index})
            if node.tag.startswith('{' + W + '}') and node.tag.rsplit('}', 1)[-1] in REV:
                parent = _parents.get(id(node))
                is_property = parent is not None and parent.tag in {Q('rPr'), Q('pPr'), Q('trPr'), Q('tcPr')}
                revisions.append({'part': _part, 'id': node.get(Q('id')),
                                  'kind': node.tag.rsplit('}', 1)[-1], 'author': node.get(Q('author')),
                                  'paragraph': para, 'property_or_mark': is_property,
                                  'text': review_text(node).rstrip('\n'), 'has_link': review_link(node),
                                  'signature': history_signature(node)})
            token = ''
            if node.tag in {Q('t'), Q('delText')}:
                token = node.text or ''
            elif node.tag == Q('tab'):
                token = '\t'
            elif node.tag in {Q('br'), Q('cr')}:
                token = '\n'
            for span in _active.values():
                if para is not None and para not in span['paragraphs']:
                    span['paragraphs'].append(para)
                if node.tag in {Q('drawing'), Q('pict')}:
                    span['has_drawing'] = True
                if token:
                    span['markup_text'] += token
                    if not hidden:
                        span['text'] += token
            for child in node:
                walk(child, para, hidden)

        walk(root)
        for cid in active:
            errors.append(f'{part}: 批注 {cid} 未闭合')
    return ranges, references, events, revisions, paragraphs, errors


def _non_whitespace_chars(text):
    """Count Unicode code points that are not whitespace."""
    return sum(1 for char in text if not char.isspace())


def _story_parts(roots):
    return {part for part in roots if STORY.fullmatch(part)}


def _visible_text_chars(roots):
    """Count visible text in stories, excluding deletion/move-from content."""
    total = 0

    def walk(node, hidden=False):
        nonlocal total
        hidden = hidden or node.tag in HIDDEN_NODES
        if not hidden and node.tag in TEXT_NODES:
            total += _non_whitespace_chars(node.text or '')
        for child in node:
            walk(child, hidden)

    for part, root in roots.items():
        if STORY.fullmatch(part):
            walk(root)
    return total


def _revision_text_counts(roots, old_revision_keys):
    """Count text once, assigning each leaf to its applicable revision owner."""
    counts = Counter()

    def walk(node, part, nearest=None, nearest_move=None):
        if node.tag in TEXT_REVISIONS:
            nearest = node
        if node.tag in {Q('moveFrom'), Q('moveTo')}:
            nearest_move = node
        if node.tag in TEXT_NODES and nearest is not None:
            owner = nearest_move if nearest_move is not None else nearest
            kind = owner.tag.rsplit('}', 1)[-1]
            revision_key = (part, owner.get(Q('id')))
            if kind in {'ins', 'del', 'moveFrom', 'moveTo'} and revision_key not in old_revision_keys:
                counts[kind] += _non_whitespace_chars(node.text or '')
        for child in node:
            walk(child, part, nearest, nearest_move)

    for part, root in roots.items():
        if STORY.fullmatch(part):
            walk(root, part)
    return counts


def _structural_revision_reasons(roots):
    """Find row/cell insert-delete markers whose text is outside the marker."""
    reasons = set()

    def walk(node, ancestors=()):
        kind = node.tag.rsplit('}', 1)[-1] if node.tag.startswith('{') else node.tag
        if kind in {'ins', 'del'} and ancestors and ancestors[-1] == Q('trPr'):
            reasons.add('row_insert_delete_structure_not_expandable')
        if kind in {'cellIns', 'cellDel'} and Q('tcPr') in ancestors:
            reasons.add('cell_insert_delete_structure_not_expandable')
        next_ancestors = ancestors + (node.tag,)
        for child in node:
            walk(child, next_ancestors)

    for part, root in roots.items():
        if STORY.fullmatch(part):
            walk(root)
    return sorted(reasons)


def _redline_stats(roots, old_roots=None, revisions=None, old_revisions=None,
                   package_diff=None):
    """Return conservative, read-only text redline statistics."""
    scope = {
        'stories': 'word/document.xml, word/header*.xml, word/footer*.xml, '
                   'word/footnotes.xml, word/endnotes.xml',
        'includes': ['正文（含表格）', '页眉', '页脚', '脚注', '尾注'],
        'excludes': ['批注', '格式修订'],
    }
    counting = {
        'unit': 'Unicode code point',
        'rule': '仅统计本轮新增 ins/del/moveFrom/moveTo 文本中的非空白字符；标点、数字、字母各计1',
        'nested_revisions': '移动修订优先；其他文本归最近文本修订，不重复计算嵌套修订或表格标记',
    }
    empty_values = {
        'inserted': {'chars': None, 'ratio': None},
        'deleted': {'chars': None, 'ratio': None},
        'move_from': {'chars': None},
        'move_to': {'chars': None},
    }
    result = {
        'scope': scope,
        'counting': counting,
        'baseline_view': {
            'visible_text_chars': None,
            'definition': '基线可见文本：正常文本、历史插入和 moveTo；排除历史删除和 moveFrom',
        },
        'status': 'no_baseline' if old_roots is None else 'ok',
        **empty_values,
    }
    if old_roots is None:
        return result

    revisions = revisions or []
    old_revisions = old_revisions or []
    old_revision_keys = {(r['part'], r['id']) for r in old_revisions}
    unreliable = []
    unreliable.extend(_structural_revision_reasons(roots))
    unreliable.extend(_structural_revision_reasons(old_roots))

    old_story_parts = _story_parts(old_roots)
    story_parts = _story_parts(roots)
    if old_story_parts != story_parts:
        unreliable.append('story_parts_changed')
    if package_diff and any(name in package_diff['removed'] for name in old_story_parts):
        unreliable.append('story_part_removed')

    old_counts = Counter((r['part'], r['id']) for r in old_revisions)
    current_counts = Counter((r['part'], r['id']) for r in revisions)
    if any(count > 1 for count in old_counts.values()) or any(count > 1 for count in current_counts.values()):
        unreliable.append('duplicate_revision_id')
    if any(r['id'] is None or not r['id'].isdigit() for r in old_revisions + revisions):
        unreliable.append('invalid_revision_id')

    old_signatures = Counter((r['part'], r['id'], r['kind'], r['signature'])
                             for r in old_revisions)
    current_signatures = Counter((r['part'], r['id'], r['kind'], r['signature'])
                                 for r in revisions)
    for key, count in old_signatures.items():
        if current_signatures[key] < count:
            unreliable.append('historical_revision_changed_or_lost')
            break

    if unreliable:
        result['status'] = 'unreliable'
        result['reasons'] = sorted(set(unreliable))
        return result

    baseline_chars = _visible_text_chars(old_roots)
    result['baseline_view']['visible_text_chars'] = baseline_chars
    counts = _revision_text_counts(roots, old_revision_keys)
    result['inserted']['chars'] = counts['ins']
    result['deleted']['chars'] = counts['del']
    result['move_from']['chars'] = counts['moveFrom']
    result['move_to']['chars'] = counts['moveTo']
    if baseline_chars:
        result['inserted']['ratio'] = counts['ins'] / baseline_chars
        result['deleted']['ratio'] = counts['del'] / baseline_chars
    else:
        result['status'] = 'baseline_empty'
        result['inserted']['ratio'] = None
        result['deleted']['ratio'] = None
    return result


def audit(final, before=None, author=None, comments_only=False, *, external=False):
    data, roots, comments, duplicates = read_package(final)
    ranges, refs, events, revisions, paragraphs, errors = inventory(roots)
    warnings = []
    old_comments, old_revisions, old_roots = {}, [], None
    package_diff = None
    if before:
        old_data, old_roots, old_comments, _ = read_package(before)
        _, _, _, old_revisions, old_paragraphs, _ = inventory(old_roots)
        package_diff = {
            'changed': sorted(n for n in data.keys() & old_data.keys() if data[n] != old_data[n]),
            'added': sorted(data.keys() - old_data.keys()),
            'removed': sorted(old_data.keys() - data.keys())}
        for cid, old in old_comments.items():
            if cid not in comments or old['signature'] != comments[cid]['signature']:
                errors.append(f'历史批注 {cid} 丢失或内容/署名/文字格式改变，需核实授权')
        current = Counter((r['part'], r['id'], r['kind'], r['signature']) for r in revisions)
        for r in old_revisions:
            key = (r['part'], r['id'], r['kind'], r['signature'])
            if not current[key]:
                errors.append(f"历史修订 {r['part']}:{r['id']} 丢失或改变，需核实授权")
            else:
                current[key] -= 1
        if comments_only and old_paragraphs != paragraphs:
            errors.append('仅批注模式：正文故事部件的段落文字发生变化（包含已有删除文字）')
        for n in package_diff['removed']:
            errors.append(f'原有包部件被移除：{n}')
    elif comments_only:
        errors.append('--comments-only 需要 --before，不能没有基线就证明正文未改')
    if duplicates:
        errors.append(f'重复批注 ID：{duplicates}')
    if external:
        if 'word/comments.xml' in roots and roots['word/comments.xml'].tag != Q('comments'):
            errors.append('常规批注部件的格式无法识别，须另行核对')
        for name, root in roots.items():
            if name.endswith('.rels'):
                for rel in root:
                    if rel.get('Type', '').endswith('/comments'):
                        target = posixpath.normpath(posixpath.join(
                            posixpath.dirname(posixpath.dirname(name)), rel.get('Target', ''))).lstrip('/')
                        if (rel.get('TargetMode') == 'External' or target not in roots
                                or roots[target].tag != Q('comments')):
                            errors.append(f'{name} 的批注部件无法完整回读，须另行核对')
        ct = roots.get('[Content_Types].xml')
        for entry in ct if ct is not None else ():
            if entry.get('ContentType', '').endswith('.comments+xml'):
                target = entry.get('PartName', '').lstrip('/')
                if target not in roots or roots[target].tag != Q('comments'):
                    errors.append('已登记的批注部件无法完整回读，须另行核对')
        if any(n.startswith('word/_rels/comments') and any(
                r.get('TargetMode') == 'External' for r in root) for n, root in roots.items()):
            errors.append('批注部件存在外部链接，须核对后再外发')
    if comments:
        comment_part = next(c['part'] for c in comments.values())
        ct = roots.get('[Content_Types].xml')
        if ct is None or not any(e.get('PartName') == '/' + comment_part and
                e.get('ContentType') == 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
                for e in ct):
            errors.append('comments Content Type 缺失或错误')
        for part in {event['part'] for values in events.values() for event in values}:
            relname = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
            relroot = roots.get(relname)
            valid = [] if relroot is None else [e for e in relroot
                if e.get('Type', '').endswith('/comments') and e.get('TargetMode') != 'External'
                and posixpath.normpath(posixpath.join(posixpath.dirname(part), e.get('Target', ''))).lstrip('/') == comment_part]
            if len(valid) != 1:
                errors.append(f'{part}: 缺少或重复 comments 关系')
    for cid in events:
        if cid not in comments:
            errors.append(f'批注锚点/引用 {cid} 无对应批注正文')
    new_comments = []
    for cid, comment in comments.items():
        new = cid not in old_comments
        comment['new'] = new if before else None
        comment['anchors'] = ranges[cid]
        comment['references'] = refs[cid]
        comment.pop('signature')
        if new:
            new_comments.append(comment)
            if cid is None or not cid.isdigit():
                errors.append(f'新增批注 ID 非非负整数：{cid}')
        counts = Counter(e['kind'] for e in events[cid])
        if new:
            expected = {'commentRangeStart': 1, 'commentRangeEnd': 1, 'commentReference': 1}
            if dict(counts) != expected:
                errors.append(f'批注 {cid} 需要唯一范围与引用；实得 {dict(counts)}')
            elif ranges[cid] and refs[cid]:
                a, ref = ranges[cid][0], refs[cid][0]
                if a['part'] != ref['part'] or ref['order'] <= a['end_order']:
                    errors.append(f'批注 {cid} 引用未置于同部件范围之后')
            if author and comment['author'] != author:
                errors.append(f'新增批注 {cid} 作者不符：{comment["author"]!r}')
            if not comment['text'].strip():
                errors.append(f'新增批注 {cid} 内容为空')
        elif not events[cid]:
            warnings.append(f'历史批注 {cid} 无直接锚点；可能是回复，需保留线程并用相应工具检查')
        for span in ranges[cid]:
            part_paragraphs = paragraphs[span['part']]
            indices = span['paragraphs']
            span['context'] = ([{'paragraph': i, 'text': part_paragraphs[i]}
                for i in range(max(0, min(indices) - 1), min(len(part_paragraphs), max(indices) + 2))]
                if indices else [])
            if not span['text'].strip():
                warnings.append(f'批注 {cid} 当前可见选区无文字：检查图片、空字段或删除范围')
            elif len(span['text']) <= 3 or len(span['text']) > 350 or len(span['paragraphs']) > 1:
                warnings.append(f'批注 {cid} 选区长度/跨段需语义复核：{len(span["text"])}字、{len(span["paragraphs"])}段')
    old_keys = {(r['part'], r['id']) for r in old_revisions}
    old_counts = Counter((r['part'], r['id']) for r in old_revisions)
    counts = Counter((r['part'], r['id']) for r in revisions)
    for key, count in counts.items():
        if count > max(1, old_counts[key]):
            errors.append(f'修订 ID 重复：{key[0]}:{key[1]}')
    redline_stats = _redline_stats(roots, old_roots, revisions, old_revisions, package_diff)
    new_revisions = []
    for r in revisions:
        is_new = (r['part'], r['id']) not in old_keys
        r['new'] = is_new if before else None
        r.pop('signature')
        if is_new:
            new_revisions.append(r)
            if r['id'] is None or not r['id'].isdigit():
                errors.append(f'{r["part"]}: 新增修订 ID 非非负整数：{r["id"]}')
            if author and r['author'] != author:
                errors.append(f'新增修订 {r["id"]} 作者不符：{r["author"]!r}')
    if comments_only and new_revisions:
        errors.append('仅批注模式新增了修订')
    privacy = []
    kinds = {'ins', 'moveTo', 'del', 'moveFrom'} if external else {'ins', 'moveTo'}
    for item in [*comments.values(), *(r for r in revisions if r['kind'] in kinds)]:
        codes = privacy_findings(item['text'])
        if item['has_link']:
            codes.append('review_hyperlink')
        if codes:
            scope = 'new' if item['new'] else 'historical' if before else 'unknown'
            privacy.append({'kind': item.get('kind', 'comment'), 'id': item['id'], 'scope': scope, 'codes': codes})
    for finding in privacy:
        message = f"{finding['kind']} {finding['id']} 含内部材料引用线索（Word审阅隐私铁律）"
        if external or finding['scope'] == 'new':
            errors.append(message)
        else:
            warnings.append(message + '；历史/无基线内容须人工核对，不自动删除')
    if any('commentsExtended' in n or 'commentsIds' in n or 'commentsExtensible' in n for n in data):
        warnings.append('存在扩展/线程式批注；本工具不验证回复、解决状态及扩展 ID 关联')
    text_revisions = [r for r in new_revisions if not r['property_or_mark'] and r['text']]
    result = {
        'file': str(Path(final).resolve()), 'sha256': hashlib.sha256(Path(final).read_bytes()).hexdigest(),
        'before': str(Path(before).resolve()) if before else None,
        'summary': {'comments': len(comments), 'revisions': len(revisions),
                    'new_comments': len(new_comments) if before else None,
                    'new_revisions': len(new_revisions) if before else None,
                    'short_text_revision_candidates': sum(len(r['text']) <= 3 for r in text_revisions),
                    'long_text_revision_candidates': sum(len(r['text']) > 180 for r in text_revisions),
                    'redline_stats': redline_stats},
        'errors': errors, 'warnings': warnings, 'package_diff': package_diff,
        'review_privacy': {'findings': privacy, 'has_baseline': bool(before), 'external': external,
                           'new_content_blocked': any(x['scope'] == 'new' for x in privacy)},
        'comments': list(comments.values()), 'revisions': revisions,
        'limits': ['仅基础结构和文本检查；不验证法律结论、语义粒度、Word界面或排版',
                   '未模拟接受/拒绝修订；未证明格式、域、嵌入内容及全部OOXML不变量',
                   '历史同ID改写会报告错误；无before时无法识别本次新增内容',
                   '短/长候选是审阅线索，不是质量评分或自动缺陷判定',
                   '隐私扫描只识别明显内部引用，仍须人工核对隐含泄露和历史残留']}
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('docx')
    parser.add_argument('--before')
    parser.add_argument('--author', help='Expected author for new review content only')
    parser.add_argument('--comments-only', action='store_true')
    parser.add_argument('--external', action='store_true', help='外发前检查所有批注、回复和插删移动，历史及无基线隐私线索同样报错')
    parser.add_argument('--out', type=Path, help='Local JSON audit (contains document text)')
    args = parser.parse_args()
    inputs = [Path(p) for p in (args.docx, args.before) if p]
    if args.out and any(args.out.resolve() == p.resolve() or
                        (args.out.exists() and p.exists() and args.out.samefile(p)) for p in inputs):
        parser.error('--out 不能覆盖输入文件')
    try:
        result = audit(args.docx, args.before, args.author, args.comments_only, external=args.external)
    except (OSError, ValueError, ET.ParseError, KeyError, BadZipFile) as exc:
        print(json.dumps({'errors': [str(exc)]}, ensure_ascii=False))
        return 1
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({k: result[k] for k in ('summary', 'errors', 'warnings')}, ensure_ascii=False, indent=2))
    return 1 if result['errors'] else 0


if __name__ == '__main__':
    sys.exit(main())
