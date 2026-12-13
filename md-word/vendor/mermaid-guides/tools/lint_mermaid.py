#!/usr/bin/env python3
"""Lint Mermaid diagrams against mermaid-standard-r2.5.1.md.

Usage:
  lint_mermaid.py [--json] [--standard PATH] FILE [FILE ...]

FILE is a Markdown file (every ```mermaid block is checked) or a .mmd file.
Each finding is printed as  path:line: RULE-ID LEVEL message.
Exit status: 1 if any MUST rule fails, 2 on a usage or internal error, else 0.
The linter also checks that every rule ID it reports is in the standard, read
from --standard (default: the standard one folder above this script). If that
file is missing, it warns on stderr and lints without that check.

Only rules whose check is "lint" are tested here; "render" and "review" rules
need the render-check page and a human or agent reading the diagram. The
checks are text heuristics for the syntax the templates use, not a Mermaid
parser: a clean result means the source follows the standard's written rules,
not that the diagram renders. Standard library only, so it runs anywhere
Python 3.9+ does.
"""
import argparse
import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
DEFAULT_STANDARD = HERE.parent / 'mermaid-standard-r2.5.1.md'

# Diagram types and their default layout engine (MMD-LAYOUT-01, 02); the other
# engine needs a reason in a comment (MMD-LAYOUT-03).
DEFAULT_LAYOUT = {'flowchart': 'elk', 'state': 'elk', 'class': 'elk', 'er': 'dagre'}
TYPE_OF = {'flowchart': 'flowchart', 'graph': 'flowchart', 'stateDiagram-v2': 'state', 'stateDiagram': 'state',
           'classDiagram': 'class', 'erDiagram': 'er', 'sequenceDiagram': 'sequence'}

# themeVariables each template sets (MMD-FM-04). tests/test_lint.py checks these
# against the templates, so the two cannot drift apart.
REQUIRED_VARS = {
    'flowchart': ['darkMode', 'background', 'primaryColor', 'primaryTextColor', 'primaryBorderColor', 'secondaryColor',
                  'tertiaryColor', 'mainBkg', 'nodeBorder', 'textColor', 'titleColor', 'lineColor', 'edgeLabelBackground',
                  'clusterBkg', 'clusterBorder', 'noteBkgColor', 'noteTextColor', 'noteBorderColor'],
    'state': ['darkMode', 'background', 'primaryColor', 'primaryTextColor', 'primaryBorderColor', 'secondaryColor',
              'tertiaryColor', 'mainBkg', 'nodeBorder', 'textColor', 'titleColor', 'lineColor', 'edgeLabelBackground',
              'clusterBkg', 'clusterBorder', 'noteBkgColor', 'noteTextColor', 'noteBorderColor'],
    'class': ['darkMode', 'background', 'primaryColor', 'primaryTextColor', 'primaryBorderColor', 'secondaryColor',
              'tertiaryColor', 'mainBkg', 'nodeBorder', 'textColor', 'titleColor', 'lineColor', 'edgeLabelBackground',
              'noteBkgColor', 'noteTextColor', 'noteBorderColor'],
    'er': ['darkMode', 'background', 'primaryColor', 'primaryTextColor', 'primaryBorderColor', 'mainBkg', 'nodeBorder',
           'textColor', 'lineColor', 'edgeLabelBackground', 'attributeBackgroundColorOdd', 'attributeBackgroundColorEven'],
    'sequence': ['darkMode', 'background', 'primaryTextColor', 'textColor', 'actorBkg', 'actorTextColor', 'actorBorder',
                 'actorLineColor', 'signalColor', 'signalTextColor', 'labelBoxBkgColor', 'labelBoxBorderColor',
                 'labelTextColor', 'loopTextColor', 'noteBkgColor', 'noteTextColor', 'noteBorderColor'],
}

NAMED = {'white': '#ffffff', 'black': '#000000', 'aliceblue': '#f0f8ff', 'midnightblue': '#191970',
         'steelblue': '#4682b4', 'navy': '#000080', 'lavender': '#e6e6fa', 'dimgray': '#696969', 'gray': '#808080',
         'grey': '#808080', 'darkgray': '#a9a9a9', 'lightgray': '#d3d3d3', 'silver': '#c0c0c0', 'red': '#ff0000',
         'green': '#008000', 'blue': '#0000ff', 'orange': '#ffa500', 'darkorange': '#ff8c00', 'yellow': '#ffff00',
         'gold': '#ffd700', 'teal': '#008080', 'darkgreen': '#006400', 'darkred': '#8b0000', 'firebrick': '#b22222',
         'seagreen': '#2e8b57', 'slategray': '#708090', 'darkslategray': '#2f4f4f', 'whitesmoke': '#f5f5f5',
         'honeydew': '#f0fff0', 'mintcream': '#f5fffa', 'ivory': '#fffff0', 'linen': '#faf0e6'}

ARROW_EMOJI = re.compile('[←-⇿➡⬅-⬇⤴⤵]')
FLOW_EDGE = re.compile(r'(<?(?:-{2,}|-\.+-|={2,}|~{3,})(?:>|o|x)?)')
FLOW_KEYWORDS = {'subgraph', 'end', 'direction', 'classDef', 'class', 'click', 'style', 'linkStyle', 'flowchart', 'graph'}


def strip_strings(line):
    """Replace the contents of every quoted string with nothing, keeping the quotes."""
    return re.sub(r'"[^"]*"', '""', line)


def luminance(hexc):
    h = hexc.lstrip('#')
    if len(h) == 3:
        h = ''.join(c * 2 for c in h)
    rgb = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast(a, b):
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def color(value):
    v = value.strip().lower()
    if re.fullmatch(r'#[0-9a-f]{3}|#[0-9a-f]{6}', v):
        return v
    return NAMED.get(v)


class Block:
    def __init__(self, path, start, text):
        self.path, self.start = path, start            # start: file line of the block's first line
        self.lines = text.split('\n')
        self.findings = []

    def add(self, rule, level, idx, msg):
        self.findings.append({'path': str(self.path), 'line': self.start + idx, 'rule': rule, 'level': level, 'message': msg})


def parse_front_matter(lines):
    """Return (end index of closing ---, {dotted.key: (value, line index)}, raw lines) for a YAML subset."""
    if not lines or lines[0].strip() != '---':
        return None, {}, []
    end = next((i for i in range(1, len(lines)) if lines[i].strip() == '---'), None)
    if end is None:
        return None, {}, []
    keys, stack = {}, []
    for i in range(1, end):
        raw = lines[i]
        if not raw.strip() or raw.lstrip().startswith('#'):
            continue
        indent = len(raw) - len(raw.lstrip(' '))
        m = re.match(r'\s*([\w-]+):\s*(.*)$', raw)
        if not m:
            continue
        while stack and stack[-1][0] >= indent:
            stack.pop()
        key = '.'.join([s[1] for s in stack] + [m.group(1)])
        keys[key] = (m.group(2).strip(), i)
        if m.group(2).strip() == '':
            stack.append((indent, m.group(1)))
    return end, keys, lines[1:end]


def lint_block(b):
    L = b.lines
    # --- Front matter -------------------------------------------------------
    fm_end, fm, fm_raw = parse_front_matter(L)
    offset = 0
    if fm_end is None:
        first = next((i for i, l in enumerate(L) if l.strip()), 0)
        later = next((i for i, l in enumerate(L) if l.strip() == '---'), None)
        if later is not None and all(not x.strip() or x.strip().startswith('%%') for x in L[:later]):
            b.add('MMD-FM-01', 'MUST', first, 'front matter must start on the block\'s first line, with nothing above it')
            offset = later
            fm_end, fm, fm_raw = parse_front_matter(L[later:])
            if fm_end is not None:
                fm_end += later
                fm = {k: (v, i + later) for k, (v, i) in fm.items()}
        else:
            b.add('MMD-FM-01', 'MUST', first, 'no YAML front matter: start the block with the template\'s --- config block')
        if fm_end is None:
            fm_end = -1
    body_start = fm_end + 1
    # Diagram type.
    decl_idx, dtype, decl_word = None, 'other', ''
    for i in range(body_start, len(L)):
        s = L[i].strip()
        if not s or s.startswith('%%'):
            continue
        decl_word = s.split()[0]
        dtype, decl_idx = TYPE_OF.get(decl_word, 'other'), i
        break
    if decl_idx is None:
        return
    body = list(range(decl_idx + 1, len(L)))

    def fmv(key):
        return fm.get('config.' + key, (None, 0))

    if fm_end > 0:
        for i in range(offset + 1, fm_end):
            if '\t' in L[i]:
                b.add('MMD-FM-05', 'MUST', i, 'tab in front matter; indent with two spaces')
            elif L[i].strip() and (len(L[i]) - len(L[i].lstrip(' '))) % 2:
                b.add('MMD-FM-05', 'MUST', i, 'front matter indentation is not a multiple of two spaces')
            m = re.match(r'\s*([\w-]+):\s*#', L[i])
            if m:
                b.add('MMD-FM-03', 'MUST', i, f'unquoted # in "{m.group(1)}": YAML reads it as a comment and drops the value; quote it')
        theme, ti = fmv('theme')
        if theme != 'base':
            b.add('MMD-FM-02', 'MUST', ti or 0, f'theme must be "base" (found {theme or "none"})')
        look, li = fmv('look')
        if look != 'classic':
            b.add('MMD-FM-02', 'MUST', li or 0, f'look must be "classic" (found {look or "none"})')
        layout, lyi = fmv('layout')
        if dtype in DEFAULT_LAYOUT:
            want = DEFAULT_LAYOUT[dtype]
            other = 'dagre' if want == 'elk' else 'elk'
            if layout is None:
                b.add('MMD-LAYOUT-01', 'MUST', 0, f'set layout: {want} for a {dtype} diagram')
            elif layout == other:
                prev = next((L[j].strip() for j in range(lyi - 1, 0, -1) if L[j].strip()), '')
                if not prev.startswith('#'):
                    b.add('MMD-LAYOUT-03', 'MUST', lyi, f'layout: {other} departs from the {dtype} default ({want}); put a # comment above it giving the reason')
            elif layout != want:
                b.add('MMD-LAYOUT-01', 'MUST', lyi, f'layout must be {want} (or {other} with a reason), found {layout}')
        elif layout is not None:
            b.add('MMD-LAYOUT-02', 'MUST', lyi, f'remove layout: {dtype} diagrams do not use the layout engines')
        # Theme variables.
        tv = {k.split('.', 2)[2]: v for k, v in fm.items() if k.startswith('config.themeVariables.')}
        for name, (val, i) in tv.items():
            if name == 'darkMode':
                if val == 'true':
                    b.add('MMD-STY-03', 'MUST', i, 'darkMode: true; use the light palette unless a dark canvas was requested')
                continue
            if val and not re.fullmatch(r'"#[0-9a-fA-F]{6}"', val):
                b.add('MMD-FM-03', 'MUST', i, f'{name}: write theme colors as quoted six-digit hex, "#RRGGBB" (found {val})')
        for name in REQUIRED_VARS.get(dtype, []):
            if name not in tv:
                b.add('MMD-FM-04', 'MUST', 0, f'themeVariables is missing {name}; copy the full set from the {dtype} template')
        css, ci = fmv('themeCSS')
        if css and '>' in css:
            b.add('MMD-STY-08', 'MUST', ci, 'themeCSS uses the > combinator, which can drop the whole rule; use a descendant selector')
        if dtype == 'er' and not (css and '.labelBkg' in css):
            b.add('MMD-TYPE-01', 'MUST', ci or 0, 'ER themeCSS must set ".labelBkg, .edgeLabel { background-color: white; }"')
        if dtype == 'class':
            if not (css and '.edgeTerminals' in css):
                b.add('MMD-TYPE-02', 'MUST', ci or 0, 'class themeCSS must give cardinality labels (.edgeTerminals .edgeLabel p) a white background')
            if not (css and '.cluster rect' in css and '.cluster-label' in css):
                b.add('MMD-STY-05', 'MUST', ci or 0, 'class themeCSS must fill the SG_CARD namespace white (.cluster rect) and hide its title (.cluster-label)')
    for i in range(0, len(L)):
        if '%%{' in L[i] and 'init' in L[i]:
            b.add('MMD-FM-06', 'MUST', i, 'init directive: use front matter only (an init directive is for hosts older than Mermaid 10.5)')

    # --- Body-wide checks ---------------------------------------------------
    for i in range(body_start, len(L)):
        line = L[i]
        if '\t' in line:
            b.add('MMD-SRC-02', 'MUST', i, 'tab character; indent with two spaces')
        if re.fullmatch(r'\s*%%\s*', line):
            b.add('MMD-SRC-03', 'MUST', i, 'bare %% line; use "%% ---" as a separator')
        if i in body and dtype != 'sequence' and re.search(r';\s*$', strip_strings(line)) and not line.strip().startswith('%%'):
            b.add('MMD-SRC-02', 'MUST', i, 'statement ends with a semicolon; omit it')
        if ':::' in strip_strings(line):
            b.add('MMD-STY-01', 'MUST', i, 'inline ::: class; assign classes with class statements at the bottom')
        if ARROW_EMOJI.search(line) and not line.strip().startswith('%%'):
            b.add('MMD-STY-09', 'SHOULD', i, 'arrow emoji in a label; Mermaid already draws direction')
        if '‍' in line:
            b.add('MMD-STY-09', 'SHOULD', i, 'multi-part emoji (zero-width joiner); use a single-symbol emoji')

    {'flowchart': lint_flowchart, 'state': lint_state, 'class': lint_class, 'er': lint_er,
     'sequence': lint_sequence}.get(dtype, lambda *a: None)(b, decl_idx, decl_word)

    # MMD-LAYOUT-14: ELK draws a state self-transition as a stub unless the block that holds it (a
    # composite, or the diagram's top level) has direction LR; in a parallel region nothing helped.
    if dtype == 'state' and fmv('layout')[0] != 'dagre':
        stack, loops = [{'name': 'the top level', 'lr': False, 'region': False}], []
        for i, l in stmt_lines(b, decl_idx):
            t = l.strip()
            m = re.match(r'state\s+(?:"[^"]*"\s+as\s+)?([\w.]+)\s*\{', t)
            if m:
                stack.append({'name': m.group(1), 'lr': False, 'region': False})
                continue
            if t.startswith('}'):
                if len(stack) > 1:
                    stack.pop()
                continue
            if re.fullmatch(r'direction\s+LR', t):
                stack[-1]['lr'] = True
            elif t == '--':
                stack[-1]['region'] = True
            m = re.match(r'(\w+)\s*-->\s*(\w+)\b', t)
            if m and m.group(1) == m.group(2):
                loops.append((i, m.group(1), stack[-1]))
        for i, x, blk in loops:
            if blk['region']:
                b.add('MMD-LAYOUT-14', 'MUST', i, f'{x} transitions to itself inside a parallel region of {blk["name"]}: '
                      'use layout: dagre, with the reason in a comment; ELK draws the loop as a stub there')
            elif not blk['lr']:
                b.add('MMD-LAYOUT-14', 'MUST', i, f'{x} transitions to itself: add direction LR to {blk["name"]}, '
                      'or use layout: dagre with the reason in a comment; top to bottom, ELK draws the loop as a stub')

    # MMD-LAYOUT-13: ELK draws a composition or aggregation self-relationship with its diamond
    # pointing away from the class (13 of 13 measured), so such a diagram uses dagre. A loop with no
    # diamond drew attached (13 of 13), but may collapse; the render check measures it.
    if dtype == 'class' and fmv('layout')[0] != 'dagre':
        for i, l in stmt_lines(b, decl_idx):
            m = CLASS_REL.match(l.strip())
            if m and m.group(1) == m.group(2):
                arrow = re.match(r'\s*(?:"[^"]*"\s*)?(\S+)', l.strip()[len(m.group(1)):]).group(1)
                if re.fullmatch(r'[*o](?:--|\.\.).*|.*(?:--|\.\.)[*o]', arrow):
                    kind = 'composition' if '*' in arrow else 'aggregation'
                    b.add('MMD-LAYOUT-13', 'MUST', i, f'{m.group(1)} has {"an" if kind[0] == "a" else "a"} {kind} with itself ({arrow}): use layout: dagre, '
                          'with the reason in a comment; ELK draws the diamond pointing away from the class')
                    break


def stmt_lines(b, decl_idx):
    """(index, line) for body statements, comments and blanks skipped."""
    return [(i, b.lines[i]) for i in range(decl_idx + 1, len(b.lines))
            if b.lines[i].strip() and not b.lines[i].strip().startswith('%%')]


def check_classes(b, stmts, known_ids, check_contrast=True):
    """MMD-ID-06, STY-01, STY-04, STY-07, SRC-01 for classDef and class statements."""
    defs, first_style = {}, None
    for i, l in stmts:
        s = l.strip()
        m = re.match(r'classDef\s+(\S+)\s+(.*)$', s)
        if m:
            first_style = first_style if first_style is not None else i
            name, props = m.group(1), m.group(2)
            defs[name] = i
            if not (re.fullmatch(r'(node|state|edge|group)[A-Z][A-Za-z0-9]*', name) or name == 'layoutOnly'):
                b.add('MMD-ID-06', 'MUST', i, f'class name "{name}": start with node, state, edge, or group, then camelCase')
            if re.search(r'\b(rgb|rgba|hsl|hsla)\(', props):
                b.add('MMD-STY-07', 'MUST', i, f'{name}: write classDef colors as named CSS colors or unquoted hex, not color functions')
            if check_contrast:
                p = dict(kv.split(':', 1) for kv in props.split(',') if ':' in kv)
                fill, text, stroke = (color(p[k]) if k in p else None for k in ('fill', 'color', 'stroke'))
                if fill and text and contrast(fill, text) < 4.5:
                    b.add('MMD-STY-04', 'MUST', i, f'{name}: text {p["color"]} on fill {p["fill"]} is {contrast(fill, text):.2f}:1; need 4.5:1')
                if stroke and name != 'layoutOnly':
                    for bg in ('#ffffff', '#0d1117'):
                        if contrast(stroke, bg) < 3:
                            b.add('MMD-STY-04', 'MUST', i, f'{name}: stroke {p["stroke"]} is {contrast(stroke, bg):.2f}:1 on {bg}; need 3:1 on #ffffff and #0d1117')
            continue
        m = re.match(r'class\s+(\S+)\s+(\S+)\s*$', s)
        if m and not s.startswith('class "') and '[' not in s and '{' not in s:
            first_style = first_style if first_style is not None else i
            ids, name = m.group(1).split(','), m.group(2)
            if ',' in name:
                b.add('MMD-STY-01', 'MUST', i, f'"{name}" is read as one class name; give each class its own class statement')
            elif name not in defs:
                b.add('MMD-STY-01', 'MUST', i, f'class {name} is not defined by a classDef above')
            for x in ids:
                if x not in known_ids:
                    b.add('MMD-STY-01', 'MUST', i, f'class assignment names {x}, which is not declared in this block')
    if first_style is not None:
        for i, l in stmts:
            s = l.strip()
            if i > first_style and not re.match(r'(classDef|class|style|linkStyle)\s', s):
                b.add('MMD-SRC-01', 'MUST', i, 'statement after the classDef and class section; keep styles at the bottom')
                break


def lint_flowchart(b, d, decl_word):
    L = b.lines
    direction = (L[d].split() + ['TB'])[1] if len(L[d].split()) > 1 else 'TB'
    if direction not in ('TB', 'TD'):
        b.add('MMD-LAYOUT-05', 'SHOULD', d, f'flowchart {direction}: use TB unless the diagram is a short linear chain')
    stmts = stmt_lines(b, d)
    nodes, labels_at, subgraphs, edge_ids, depth, card, layout_edges = set(), {}, set(), set(), 0, None, []
    edge_records = []
    for i, l in stmts:
        s = l.strip()
        ss = strip_strings(s)
        if s.startswith('subgraph'):
            depth += 1
            m = re.match(r'subgraph\s+([^\s\["]+)', s)
            sid = m.group(1) if m else ''
            subgraphs.add(sid)
            if not re.fullmatch(r'SG_[A-Z0-9_]+', sid):
                b.add('MMD-ID-02', 'MUST', i, f'subgraph ID "{sid}": use SG_ followed by uppercase words')
            if re.search(r'\[[^"]', ss[len('subgraph'):]):
                b.add('MMD-REL-01', 'MUST', i, 'quote the subgraph label: SG_X["Label"]')
            if sid == 'SG_CARD':
                card = i
                nxt = next(((j, x) for j, x in stmts if j > i), (None, ''))
                if not re.match(rf'\s*direction\s+{direction}\b', nxt[1]):
                    b.add('MMD-LAYOUT-06', 'MUST', i, f'SG_CARD must declare "direction {direction}" on its first line, matching the flowchart')
            continue
        if s == 'end':
            depth -= 1
            continue
        if s.startswith(('direction', 'classDef', 'class ', 'click', 'style')):
            continue
        if s.startswith('linkStyle'):
            if not re.match(r'linkStyle\s+default\b', s):
                b.add('MMD-ID-07', 'MUST', i, 'numeric linkStyle index; give the edge an edge_ ID and a class instead')
            continue
        # Node declarations with shapes.
        for m in re.finditer(r'(?<![\w@])([A-Za-z_][\w-]*)\s*(\(\[|\[\[|\[\(|\(\(|\[/|\[\\|\{\{|\[|\(|\{|>)', ss):
            nid, opener = m.group(1), m.group(2)
            if nid in FLOW_KEYWORDS:
                continue
            nodes.add(nid)
            rest = ss[m.end():].lstrip()
            if not rest.startswith('"'):
                b.add('MMD-REL-01', 'MUST', i, f'quote the label of {nid}: {nid}{opener}"Label"...')
            if nid in labels_at:
                b.add('MMD-ID-05', 'MUST', i, f'{nid} is given a label again (first at line {b.start + labels_at[nid]}); define each label once')
            labels_at.setdefault(nid, i)
        # Edges.
        if FLOW_EDGE.search(ss):
            for m in re.finditer(r'(?<![\w])([A-Za-z_]\w*)@(?=[-<=~.ox])', ss):
                eid = m.group(1)
                edge_ids.add(eid)
                if not re.fullmatch(r'(edge|layout)_[a-z0-9_]+', eid):
                    b.add('MMD-ID-03', 'MUST', i, f'edge ID "{eid}": use edge_ (or layout_ for an invisible link) and lowercase words')
            if any(not g.startswith('"') for g in re.findall(r'\|([^|]*)\|', ss)):
                b.add('MMD-REL-01', 'MUST', i, 'quote the edge label: |"Label"|')
            bare = re.sub(r'(\(\[|\[\[|\[\(|\(\(|\[|\(|\{\{|\{|>)""[\]\)\}]+', '', ss)
            parts = [p for p in re.split(r'\s*(?:(?:[A-Za-z_]\w*)@)?(?:<?(?:-{2,}|-\.+-|={2,}|~{3,})(?:>|o|x)?)(?:\|""\|)?\s*', bare) if p]
            ids_in = [re.sub(r'[^\w&].*$', '', p.strip()) for p in parts]
            for x in ids_in:
                for y in x.split('&'):
                    if y.strip() and y.strip() not in FLOW_KEYWORDS:
                        nodes.add(y.strip())
            labels = re.findall(r'\|"([^"]*)"\|', s)
            if '~~~' in s:
                named = re.findall(r'(\w+)@~~~', s)
                ends = [x for x in ids_in if x]
                if not named and not all(e.startswith('SG_') for e in ends):
                    b.add('MMD-LAYOUT-10', 'MUST', i, 'invisible link between nodes needs a layout_ ID and the layoutOnly class')
                layout_edges += named
            elif len(ids_in) == 2 and ids_in[0] and ids_in[1]:
                edge_records.append((i, ids_in[0], ids_in[1], labels[0] if labels else None))
    if card is None:
        b.add('MMD-STY-05', 'MUST', d, 'no white card: wrap every node and edge in subgraph SG_CARD[" "] with class SG_CARD groupCard')
    for x in nodes:
        if x in subgraphs:
            continue
        if x == 'end' or not re.fullmatch(r'[A-Z][A-Z0-9_]*', x):
            b.add('MMD-ID-01', 'MUST', labels_at.get(x, d), f'node ID "{x}": use uppercase letters, digits, and underscores, starting with a letter')
    check_rel07(b, edge_records)
    known = nodes | subgraphs | edge_ids
    stmts_all = stmt_lines(b, d)
    check_classes(b, stmts_all, known)
    assigned = {}
    for i, l in stmts_all:
        m = re.match(r'\s*class\s+(\S+)\s+(\S+)\s*$', l)
        if m:
            for x in m.group(1).split(','):
                assigned.setdefault(x, set()).add(m.group(2))
    for e in layout_edges:
        if 'layoutOnly' not in assigned.get(e, set()):
            b.add('MMD-LAYOUT-10', 'MUST', d, f'{e} needs class layoutOnly')
    if card is not None and 'groupCard' not in assigned.get('SG_CARD', set()):
        b.add('MMD-STY-05', 'MUST', card, 'assign the card its class: class SG_CARD groupCard')


# Relationship lines: ER (identifying -- and non-identifying ..) and class
# (associations, inheritance, composition, aggregation, dependency, with
# optional quoted cardinalities). Group 3 is the label, if any.
ER_REL = re.compile(r'([A-Za-z_][\w-]*)\s+\S*(?:--|\.\.)\S*\s+([A-Za-z_][\w-]*)\s*:\s*(.*)$')
CLASS_REL = re.compile(r'([A-Za-z_]\w*)\s*(?:"[^"]*"\s*)?[<>*o|]*(?:--|\.\.)[<>*o|]*\s*(?:"[^"]*"\s*)?([A-Za-z_]\w*)\s*(?::\s*(.*))?$')


def label_text(raw):
    raw = (raw or '').strip()
    return raw[1:-1].strip() if len(raw) > 1 and raw[0] == raw[-1] == '"' else raw or None


def check_rel07(b, edges):
    by_end = {}
    for i, a, c, label in edges:
        if not label:
            continue
        # A self-relationship has one end, not two (outside review 02).
        for end in {a, c}:
            by_end.setdefault((end, label), []).append(i)
    reported = set()
    for (end, label), idxs in by_end.items():
        if len(idxs) > 1 and (label, tuple(idxs)) not in reported:
            reported.add((label, tuple(idxs)))
            b.add('MMD-REL-07', 'MUST', idxs[1], f'label "{label}" repeats on another edge at {end}; make each label say what differs')


def lint_state(b, d, decl_word):
    stmts = stmt_lines(b, d)
    declared, composites, used, card, edges, braces = set(), set(), {}, None, [], 0
    for i, l in stmts:
        s = l.strip()
        braces += s.count('{') - s.count('}')
        m = re.match(r'state\s+"([^"]*)"\s+as\s+([^\s{]+)\s*(\{)?', s)
        if m:
            sid = m.group(2)
            declared.add(sid)
            if m.group(3):
                composites.add(sid)
                if not re.fullmatch(r'SG_[A-Z0-9_]+', sid):
                    b.add('MMD-ID-02', 'MUST', i, f'composite state "{sid}": use an SG_ ID')
                if sid == 'SG_CARD':
                    card = i
            elif not re.fullmatch(r'[A-Z][A-Z0-9_]*', sid):
                b.add('MMD-ID-01', 'MUST', i, f'state ID "{sid}": use uppercase letters, digits, and underscores')
            continue
        if re.match(r'state\s+[^"]', s) and not s.startswith('state "'):
            b.add('MMD-TYPE-04', 'MUST', i, 'declare states as state "Label" as STATE_ID')
            continue
        m = re.match(r'(\[\*\]|[\w]+)\s*-->\s*(\[\*\]|[\w]+)\s*(?::\s*(.*))?$', s)
        if m:
            for x in (m.group(1), m.group(2)):
                if x != '[*]':
                    used.setdefault(x, i)
            edges.append((i, m.group(1), m.group(2), (m.group(3) or '').strip() or None))
    for x, i in used.items():
        if x not in declared:
            b.add('MMD-TYPE-04', 'MUST', i, f'state {x} is used without a declaration; add state "Label" as {x}')
    if braces != 0:
        b.add('MMD-SRC-06', 'MUST', d, 'unbalanced { } in composite states')
    if card is None:
        b.add('MMD-STY-05', 'MUST', d, 'no white card: wrap every state in state " " as SG_CARD { ... } with class SG_CARD groupCard')
    check_rel07(b, edges)
    check_classes(b, stmts, declared | composites)


def lint_class(b, d, decl_word):
    stmts = stmt_lines(b, d)
    declared, card, braces, edges = set(), None, 0, []
    for i, l in stmts:
        s = l.strip()
        braces += s.count('{') - s.count('}')
        m = CLASS_REL.match(s)
        if m:
            edges.append((i, m.group(1), m.group(2), label_text(m.group(3))))
            continue
        m = re.match(r'namespace\s+(\S+)', s)
        if m:
            if m.group(1) == 'SG_CARD':
                card = i
            continue
        m = re.match(r'class\s+([^\s\[{]+)\s*(\[)?', s)
        if m:
            cid = m.group(1)
            declared.add(cid)
            if not re.fullmatch(r'[A-Z][A-Z0-9_]*', cid):
                b.add('MMD-ID-01', 'MUST', i, f'class ID "{cid}": use uppercase letters, digits, and underscores')
            if m.group(2) and not re.search(r'\["', s):
                b.add('MMD-REL-01', 'MUST', i, f'quote the display name: class {cid}["Name"]')
    if braces != 0:
        b.add('MMD-SRC-06', 'MUST', d, 'unbalanced { } in class or namespace blocks')
    if card is None:
        b.add('MMD-STY-05', 'MUST', d, 'no white card: declare every class inside namespace SG_CARD { ... }')
    check_rel07(b, edges)


def lint_er(b, d, decl_word):
    stmts = stmt_lines(b, d)
    entities, card, depth, edges = set(), None, 0, []
    top = next((re.match(r'direction\s+(\w+)', l.strip()) for _, l in stmts if l.strip().startswith('direction')), None)
    direction = top.group(1) if top else 'TB'
    for i, l in stmts:
        s = l.strip()
        if s.startswith('subgraph'):
            depth += 1
            if re.match(r'subgraph\s+SG_CARD\b', s):
                card = i
                nxt = next((x for j, x in stmts if j > i), '')
                if not re.match(rf'\s*direction\s+{direction}\b', nxt):
                    b.add('MMD-LAYOUT-06', 'MUST', i, f'SG_CARD must declare "direction {direction}" on its first line; without it dagre draws the ER diagram left to right')
            continue
        if s == 'end':
            depth -= 1
            continue
        m = ER_REL.match(s)
        if m:
            edges.append((i, m.group(1), m.group(2), label_text(m.group(3))))
            entities.update({(m.group(1), i), (m.group(2), i)})
            continue
        m = re.match(r'([A-Za-z_][\w-]*)\s*\{\s*$', s)
        if m:
            entities.add((m.group(1), i))
    for x, i in entities:
        if not re.fullmatch(r'[A-Z][A-Z0-9_]*', x):
            b.add('MMD-ID-01', 'MUST', i, f'entity "{x}": use uppercase letters, digits, and underscores')
    if depth != 0:
        b.add('MMD-SRC-06', 'MUST', d, 'subgraph and end lines do not balance')
    if card is None:
        b.add('MMD-STY-05', 'MUST', d, 'no white card: wrap everything in subgraph SG_CARD[" "] with class SG_CARD groupCard')
    check_rel07(b, edges)
    check_classes(b, stmts, {x for x, _ in entities} | {'SG_CARD'})


def lint_sequence(b, d, decl_word):
    stmts = stmt_lines(b, d)
    depth, white_box, white_rect, participants = 0, False, False, []
    for i, l in stmts:
        s = l.strip()
        word = s.split()[0]
        if word in ('box', 'rect', 'alt', 'opt', 'loop', 'par', 'critical', 'break'):
            depth += 1
            if word == 'box' and re.match(r'box\s+(rgb\(\s*255\s*,\s*255\s*,\s*255\s*\)|white)', s):
                white_box = True
            if word == 'rect' and re.match(r'rect\s+rgb\(\s*255\s*,\s*255\s*,\s*255\s*\)', s):
                white_rect = True
            continue
        if s == 'end':
            depth -= 1
            continue
        m = re.match(r'(participant|actor)\s+(\S+)', s)
        if m:
            participants.append(m.group(2))
            if not re.fullmatch(r'[A-Z][A-Z0-9_]*', m.group(2)):
                b.add('MMD-ID-01', 'MUST', i, f'participant ID "{m.group(2)}": use uppercase letters, digits, and underscores')
            continue
        m = re.match(r'[\w]+\s*(?:->>|-->>|->|-->|-x|--x|-\)|--\))\s*[+-]?[\w]+\s*:(.*)$', s)
        if m and ';' in m.group(1):
            b.add('MMD-SRC-05', 'MUST', i, 'semicolon in message text ends the statement; use a comma or "then"')
    if depth != 0:
        b.add('MMD-SRC-06', 'MUST', d, 'box, rect, alt, opt, loop, par, critical, and break blocks do not balance with end')
    if not white_box:
        b.add('MMD-STY-05', 'MUST', d, 'no white card: put all participants in box rgb(255,255,255) ... end')
    if not white_rect:
        b.add('MMD-TYPE-03', 'MUST', d, 'put the messages in a white region: rect rgb(255,255,255) ... end')


def blocks_of(path):
    text = Path(path).read_text(encoding='utf-8')
    if path.suffix == '.mmd':
        return [Block(path, 1, text.rstrip('\n'))]
    out, lines, i = [], text.split('\n'), 0
    while i < len(lines):
        if re.match(r'^\s*```mermaid\s*$', lines[i]):
            j = i + 1
            while j < len(lines) and not re.match(r'^\s*```\s*$', lines[j]):
                j += 1
            out.append(Block(path, i + 2, '\n'.join(lines[i + 1:j])))
            i = j
        i += 1
    return out


def standard_rules(path):
    text = Path(path).read_text(encoding='utf-8')
    return set(re.findall(r'^### (MMD-[A-Z]+-\d{2}):', text, re.M))


def variant_breaks(blk, path):
    """A variant in eval/tests/variants/ may break a rule on purpose, to show what
    the rule prevents: a "%% variant-breaks: RULE-ID" line drops that rule's
    findings from the block. The rule must still fire, or the marker is stale and
    reported. Anywhere else the marker is ignored."""
    rules = set(re.findall(r'^\s*%%\s*variant-breaks:\s*([\w-]+)', '\n'.join(blk.lines), re.M))
    if not rules or '/eval/tests/variants/' not in str(Path(path).resolve()).replace('\\', '/'):
        return
    fired = {x['rule'] for x in blk.findings}
    blk.findings = [x for x in blk.findings if x['rule'] not in rules]
    for r in sorted(rules - fired):
        blk.add(r, 'MUST', 0, f'variant-breaks: {r}, but {r} no longer fires here; remove the marker or restore the variant')


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split('\n\n')[0])
    ap.add_argument('files', nargs='+', type=Path)
    ap.add_argument('--json', action='store_true', help='print findings as JSON')
    ap.add_argument('--standard', type=Path, default=DEFAULT_STANDARD, help='the standard whose rule IDs are checked')
    a = ap.parse_args(argv)
    known = standard_rules(a.standard) if a.standard.exists() else None
    if known is None:
        # The rule-ID check needs the standard; keep linting without it, but say so.
        print(f'warning: standard not found at {a.standard}; skipping the check that every rule ID '
              'is in the standard (keep the standard one folder above this script, or pass --standard)',
              file=sys.stderr)
    findings, nblocks = [], 0
    for f in a.files:
        if not f.exists():
            print(f'{f}: no such file', file=sys.stderr)
            return 2
        for blk in blocks_of(f):
            nblocks += 1
            lint_block(blk)
            variant_breaks(blk, f)
            findings += blk.findings
    if known is not None:
        unknown = sorted({x['rule'] for x in findings} - known)
        if unknown:
            print(f'internal error: rule IDs not in {a.standard.name}: {", ".join(unknown)}', file=sys.stderr)
            return 2
    findings.sort(key=lambda x: (x['path'], x['line'], x['rule']))
    if a.json:
        print(json.dumps({'blocks': nblocks, 'findings': findings}, indent=1))
    else:
        for x in findings:
            print(f"{x['path']}:{x['line']}: {x['rule']} {x['level']} {x['message']}")
        must = sum(x['level'] == 'MUST' for x in findings)
        print(f'{nblocks} block(s), {len(findings)} finding(s), {must} MUST', file=sys.stderr)
    return 1 if any(x['level'] == 'MUST' for x in findings) else 0


if __name__ == '__main__':
    sys.exit(main())
