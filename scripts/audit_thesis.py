"""Local DOCX inventory and numbered-reference checks. No network or source edits."""
import argparse
from collections import Counter
from datetime import datetime
from hashlib import sha256
from pathlib import Path
import json
import re
from docx import Document
from docx.oxml.ns import qn

HEAD = re.compile(r'^第[一二三四五六七八九十百零〇两\d]+章')
LABEL = re.compile(r'^(图|表)\s*(\d+(?:[.．-]\d+)+)(?![\d.．-])')
CITE = re.compile(r'\[([0-9]+(?:\s*[,，、–—-]\s*[0-9]+)*)\]')


def outline(p):
    nodes = [p._p]
    style = p.style
    while style is not None and style.element not in nodes:
        nodes.append(style.element)
        style = style.base_style
    for node in nodes:
        level = node.find("w:pPr/w:outlineLvl", node.nsmap)
        if level is not None:
            return int(level.get(qn("w:val"))) + 1
    return 0


def scan(doc):
    rows, issues, refs, citations = [], [], {}, {}
    headings, labels, mentions, dois = [], {}, set(), {}
    bibliography = False
    prior = 0
    for i, p in enumerate(doc.paragraphs, 1):
        text = p.text.strip()
        if not text:
            continue
        pos = f"P{i}"
        level = outline(p)
        rows.append(dict(position=pos, text=text, level=level, style=p.style.name))
        if p.style.name.lower().startswith(('toc ', 'table of figures')):
            continue
        if 1 <= level <= 9:
            headings.append(f"{pos} H{level} {text}")
            if prior and level > prior + 1:
                issues.append(f"{pos} 标题跳级 H{prior} → H{level}")
            prior = level
        elif HEAD.match(text) and len(text) < 45:
            issues.append(f"{pos} 疑似章标题缺少大纲级别")
        compact = re.sub(r'\s+', '', text)
        if compact in ('参考文献', 'References', 'REFERENCES'):
            bibliography = True
            continue
        if level == 1 or compact.startswith(('附录','致谢','攻读学位期间','作者简介')):
            bibliography = False
        if bibliography:
            m = re.match(r'^\[(\d+)\]', text)
            if m:
                number = int(m[1])
                if number in refs:
                    issues.append(f"{pos} 文献序号重复 [{number}]，另见 {refs[number]}")
                refs[number] = pos
            for doi in re.findall(r'10\.\d{4,9}/[^\s，。]+', text.lower()):
                doi = doi.rstrip('.,;')
                if doi in dois:
                    issues.append(f"{pos} DOI 可能重复，另见 {dois[doi]}")
                dois[doi] = pos
            continue
        for group in CITE.findall(text):
            for block in re.split('[,，、]', group):
                ends = list(map(int, re.split('[-–—]', block)))
                if not 0 <= ends[-1]-ends[0] <= 1000:
                    issues.append(f"{pos} 引文范围待查 [{group}]")
                    continue
                for number in range(ends[0], ends[-1]+1):
                    citations.setdefault(number, pos)
        label = LABEL.match(text)
        for m in re.finditer(LABEL.pattern[1:], text):
            key = m[1]+m[2].replace('．','.')
            if label and m.start() == 0 and not text[m.end():].startswith(('所示','显示','给出','中')):
                if key in labels:
                    issues.append(f"{pos} 疑似重复题注 {key}，另见 {labels[key]}")
                labels[key] = pos
            else:
                mentions.add(key)
    if refs:
        for n in sorted(citations.keys()-refs.keys()):
            issues.append(f"{citations[n]} 引用 [{n}] 未找到对应文献")
        for n in sorted(refs.keys()-citations.keys()):
            issues.append(f"{refs[n]} 文献 [{n}] 未检出正文引用")
    else:
        issues.append("未识别显式编号文献表，未进行引文配对")
    for key in sorted(labels.keys()-mentions):
        issues.append(f"{labels[key]} {key} 未检出正文提及")
    for key in sorted(mentions-labels.keys()):
        issues.append(f"{key} 未检出对应题注")
    return rows, headings, issues


def save(source, workspace):
    doc = Document(source)
    rows, headings, issues = scan(doc)
    digest = sha256(source.read_bytes()).hexdigest()
    snapshots = workspace / 'snapshots'
    previous = sorted(snapshots.glob('*/inventory.json'))
    folder = snapshots / (datetime.now().strftime('%Y%m%d-%H%M%S-%f')+'-'+digest[:10])
    folder.mkdir(parents=True)
    summary = [f"# {source.name}", f"SHA256 `{digest}`", "仅扫描 Word 主体顶层段落。P 为段号。所有疑点均需核实，不能据此认定合格或错误。"]
    if previous:
        old = json.loads(previous[-1].read_text(encoding='utf8'))
        a, b = [Counter(r['text'] for r in group) for group in (old['rows'], rows)]
        summary.append(f"与上次 {old['file']} ({previous[-1].parent.name}) 比较，新增或改写后 {sum((b-a).values())} 段，删除或改写前 {sum((a-b).values())} 段。仅比较文字及出现次数。")
    data = dict(file=source.name, sha256=digest, rows=rows, issues=issues)
    (folder/'inventory.json').write_text(json.dumps(data, ensure_ascii=False, indent=2),encoding='utf8')
    for title, items in [('大纲', headings), ('待核查', issues)]:
        summary.append('## '+title+'\n\n'+'\n'.join('- '+s for s in items or ['没有检出项目']))
    (folder/'audit.md').write_text('\n\n'.join(summary)+'\n',encoding='utf8')
    for name, columns in {'evidence':'主张编号|章节锚点|证据与版本|结论边界|关联章节',
                          'issues':'编号|严重度|依据|关闭条件|状态|复核版本',
                          'terms':'术语或符号|定义|单位|首次位置|冲突位置',
                          'progress':'版本|已读范围|未读范围|下一步|需同步位置'}.items():
        path = workspace / (name+'.md')
        if not path.exists():
            path.write_text(columns+'\n'+'|'.join(['---']*len(columns.split('|')))+'\n',encoding='utf8')
    return folder


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('source', type=Path)
    cli.add_argument('--workspace', type=Path)
    args = cli.parse_args()
    print(save(args.source, args.workspace or args.source.parent/'thesis-workspace'))
